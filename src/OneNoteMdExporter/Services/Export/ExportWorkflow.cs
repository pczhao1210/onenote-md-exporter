using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    public abstract partial class ExportServiceBase
    {
        private OneNoteLinkTranslatorService links;

        public NotebookExportResult ExportNotebook(Notebook notebook, string sectionNameFilter = "", string pageNameFilter = "")
            => ExportSession(notebook, sectionNameFilter, pageNameFilter, null);

        internal NotebookExportResult ExportSession(Notebook notebook, string sectionFilter, string pageFilter, RetrySession retry)
        {
            var result = new NotebookExportResult
            {
                NotebookId = notebook.OneNoteId, NotebookTitle = notebook.Title, Format = ExportFormatCode
            };
            var session = retry?.Staging ?? Path.GetFullPath(Path.Combine(Localizer.GetString("ExportFolder"), ExportFormatCode,
                $"{notebook.GetNotebookPath()}-{DateTime.Now:yyyyMMdd-HHmmss-fff}-{Guid.NewGuid():N}"));
            notebook.ExportFolder = Directory.CreateDirectory(Path.Combine(session, "output")).FullName;
            notebook.TempFolder = Directory.CreateTempSubdirectory("OneNoteMdExporter-").FullName;
            try
            {
                notebook.Childs.Clear();
                notebook.ResourceIds.Clear();
                OneNoteApp.Instance.FillNodebookTree(notebook);
                EnsureSectionPathUniqueness(notebook);
                ExportSelected(notebook, sectionFilter, pageFilter, result, retry);
            }
            catch (Exception ex) when (ex is COMException or IOException or UnauthorizedAccessException or XmlException or InvalidOperationException)
            {
                result.NoteBookExportErrorCode = "NotebookFailed";
                result.NoteBookExportErrorMessage = $"{notebook.Title}: {ex.Message}";
                Log.Error(ex, "Notebook export failed: {Notebook}", notebook.Title);
            }
            finally
            {
                try
                {
                    Directory.Delete(notebook.TempFolder, true);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    result.Issues.Add($"Could not clean temporary files: {ex.Message}");
                }
                var report = Path.Combine(session, "export-summary.json");
                File.WriteAllText(report, JsonSerializer.Serialize(result, new JsonSerializerOptions { WriteIndented = true }));
                Log.Information("Migration report: {Report}", report);
            }
            return result;
        }

        private void ExportSelected(Notebook notebook, string sectionFilter, string pageFilter, NotebookExportResult result, RetrySession retry)
        {
            Log.Information(Localizer.GetString("NotebookProcessingStartingPhase1"));
            var sections = notebook.GetSections().Where(s => string.IsNullOrEmpty(sectionFilter) || s.Title == sectionFilter).ToList();
            var selected = new List<Page>();
            foreach (var section in sections)
            {
                if (section.IsLocked)
                {
                    result.Issues.Add($"Locked section: {section.Title}");
                    continue;
                }
                try
                {
                    selected.AddRange(OneNoteApp.Instance.FillSectionPages(section)
                        .Where(p => string.IsNullOrEmpty(pageFilter) || p.Title == pageFilter));
                }
                catch (Exception ex) when (ex is COMException or XmlException or InvalidOperationException)
                {
                    result.Issues.Add($"Cannot read section {section.Title}: {ex.Message}");
                }
            }
            var targets = selected;
            if (retry != null)
            {
                targets = retry.Bind(selected, notebook.ExportFolder);
                selected = targets.Where(p => retry.Selected.Contains(p.OneNoteId)).ToList();
                foreach (var missing in retry.Selected.Except(selected.Select(p => p.OneNoteId)))
                    result.Issues.Add($"Cannot locate original OneNote page: {missing}");
            }
            result.PagesExpected = retry?.Selected.Count ?? selected.Count;
            if (selected.Count == 0)
            {
                result.Issues.Add("No matching sections or pages. Check the supplied filters.");
                return;
            }

            if (retry == null) PrepareStructure(notebook, sections, selected);
            links = new OneNoteLinkTranslatorService();
            links.Index(targets);
            Log.Information(Localizer.GetString("NotebookProcessingStartingPhase2"));
            for (var i = 0; i < selected.Count; i++)
            {
                if (OneNoteApp.Instance == null || !RenewOneNoteConnectionIfNeeded(i))
                {
                    result.Issues.Add("OneNote connection unavailable. Export stopped.");
                    break;
                }
                var page = selected[i];
                Log.Information("{Page} {Index}/{Total}: {Section} / {Title}", Localizer.GetString("Page"),
                    i + 1, selected.Count, page.Parent.Title, page.TitleWithPageLevelTabulation);
                retry?.IndexResources(page, Path.GetRelativePath(notebook.ExportFolder, GetResourceFolderPath(page)));
                if (!ExportPage(page) && page.Issues.Count == 0) page.Warn("Page export failed.");
            }

            foreach (var page in selected)
            {
                var path = GetPageMdFilePath(page);
                string sha256 = null;
                if (!File.Exists(path)) page.Warn("Missing exported note.");
                else
                {
                    retry?.CheckMediaCounts(page);
                    result.PagesWritten++;
                    sha256 = FileHash(path);
                    var body = File.ReadAllText(path);
                    var images = this is MdExportService ? InspectImages(body, page.Warn) : null;
                    foreach (var attachment in page.Attachements)
                    {
                        var link = GetAttachmentMdReference(attachment);
                        var referenced = images != null && attachment.PanDocFilePath != null && attachment.Type == AttachementType.Image
                            ? images.Contains(link) : body.Contains(link);
                        if (!File.Exists(GetAttachmentFilePath(attachment)) || !referenced)
                            page.Warn($"Missing or unreferenced resource: {attachment.FriendlyFileName}");
                    }
                    foreach (var target in page.LinkedPages)
                        if (!File.Exists(retry?.OriginalPath(target.OneNoteId) ?? GetPageMdFilePath(target)))
                            page.Warn($"Broken link to {target.Title}");
                    if (HasUnresolvedAttachment(body, page.FileAttachements.Select(a => a.FriendlyFileName)))
                        page.Warn("Unresolved attachment placeholder.");
                }
                result.Pages.Add(new ExportedPage(page.Id, page.OneNoteId, page.Title, page.Author,
                    Path.GetRelativePath(notebook.ExportFolder, path), page.CreationDate, page.LastModificationDate,
                    page.Tags, page.Issues)
                {
                    Sha256 = sha256,
                    Notices = page.Notices,
                    Metrics = new PageMetrics(page.ExpectedImages, page.ImageReferences, page.RecoveredImages,
                        page.ImageRecoveryFailures, page.Attachements.Count(a => a.Type == AttachementType.Preview),
                        page.ExpectedFiles, page.FileAttachements.Count, page.LinkedPages.Count, page.Resumed ? 1 : 0,
                        page.Attachements.Count(a => a.Shared || a.Reused)),
                    Resources = page.Attachements.Select(a => new ExportedResource(a.Id, a.Type.ToString(),
                        a.FriendlyFileName, Path.GetRelativePath(notebook.ExportFolder, GetAttachmentFilePath(a)), a.Sha256)).ToList()
                });
                if (page.Issues.Count == 0) continue;
                result.PagesOnError++;
                result.Issues.AddRange(page.Issues.Select(issue => $"{page.OneNoteId} ({page.Title}): {issue}"));
            }
            result.RefreshResourceTotals();
            FinalizeNotebook(notebook, result);
        }

        internal static HashSet<string> InspectImages(string markdown, Action<string> warn)
        {
            var images = new HashSet<string>();
            try
            {
                RewriteImageSources(markdown, link =>
                {
                    if (IsExternalImageReference(link)) return link;
                    var decoded = Uri.UnescapeDataString(link).Replace('\\', '/');
                    if (Regex.IsMatch(decoded, @"\A(?:\./)*media/image\d+\.[^/]+\z", RegexOptions.IgnoreCase))
                        warn($"Unresolved Pandoc image: {link}");
                    else images.Add(link);
                    return link;
                });
            }
            catch (InvalidDataException ex)
            {
                warn(ex.Message);
            }
            return images;
        }

        internal static string FileHash(string path)
        {
            using var stream = File.OpenRead(path);
            return Convert.ToHexString(SHA256.HashData(stream));
        }

        internal virtual void FinalizeNotebook(Notebook notebook, NotebookExportResult result) { }
        internal abstract void PrepareStructure(Notebook notebook, List<Section> sections, List<Page> pages);
    }
}
