using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Xml;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    public abstract partial class ExportServiceBase
    {
        private OneNoteLinkTranslatorService links;

        public NotebookExportResult ExportNotebook(Notebook notebook, string sectionNameFilter = "", string pageNameFilter = "")
        {
            var result = new NotebookExportResult();
            var session = Path.GetFullPath(Path.Combine(Localizer.GetString("ExportFolder"), ExportFormatCode,
                $"{notebook.GetNotebookPath()}-{DateTime.Now:yyyyMMdd-HHmmss-fff}-{Guid.NewGuid():N}"));
            notebook.ExportFolder = Directory.CreateDirectory(Path.Combine(session, "output")).FullName;
            notebook.TempFolder = Directory.CreateTempSubdirectory("OneNoteMdExporter-").FullName;
            try
            {
                notebook.Childs.Clear();
                notebook.ResourceIds.Clear();
                OneNoteApp.Instance.FillNodebookTree(notebook);
                EnsureSectionPathUniqueness(notebook);
                ExportSelected(notebook, sectionNameFilter, pageNameFilter, result);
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

        private void ExportSelected(Notebook notebook, string sectionFilter, string pageFilter, NotebookExportResult result)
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
            result.PagesExpected = selected.Count;
            if (selected.Count == 0)
            {
                result.Issues.Add("No matching sections or pages. Check the supplied filters.");
                return;
            }

            PrepareStructure(notebook, sections, selected);
            links = new OneNoteLinkTranslatorService();
            links.Index(selected);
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
                if (!ExportPage(page) && page.Issues.Count == 0) page.Warn("Page export failed.");
            }

            foreach (var page in selected)
            {
                var path = GetPageMdFilePath(page);
                if (!File.Exists(path)) page.Warn("Missing exported note.");
                else
                {
                    result.PagesWritten++;
                    var body = File.ReadAllText(path);
                    foreach (var attachment in page.Attachements)
                    {
                        if (!File.Exists(GetAttachmentFilePath(attachment)) || !body.Contains(GetAttachmentMdReference(attachment)))
                            page.Warn($"Missing or unreferenced resource: {attachment.FriendlyFileName}");
                    }
                    foreach (var target in page.LinkedPages)
                        if (!File.Exists(GetPageMdFilePath(target))) page.Warn($"Broken link to {target.Title}");
                    ConverterService.OutsideCode(body, text =>
                    {
                        if (text.Contains(@"\<\<") && text.Contains(@"\>\>")) page.Warn("Unresolved attachment placeholder.");
                        return text;
                    });
                }
                result.ImagesExpected += page.ExpectedImages;
                result.ImagesReferenced += page.ImageReferences;
                result.OriginalsRecovered += page.RecoveredImages;
                result.PdfFallbacks += page.Attachements.Count(a => a.Type == AttachementType.Preview);
                result.Pages.Add(new ExportedPage(page.Id, page.OneNoteId, page.Title, page.Author,
                    Path.GetRelativePath(notebook.ExportFolder, path), page.CreationDate, page.LastModificationDate,
                    page.Tags, page.Issues));
                result.FilesExpected += page.ExpectedFiles;
                result.FilesCopied += page.FileAttachements.Count;
                result.InternalLinks += page.LinkedPages.Count;
                if (page.Resumed) result.ResumedPages++;
                result.ReusedResources += page.Attachements.Count(a => a.Shared);
                if (page.Issues.Count == 0) continue;
                result.PagesOnError++;
                result.Issues.AddRange(page.Issues.Select(issue => $"{page.OneNoteId} ({page.Title}): {issue}"));
            }
            FinalizeNotebook(notebook, result);
        }

        internal virtual void FinalizeNotebook(Notebook notebook, NotebookExportResult result) { }
        internal abstract void PrepareStructure(Notebook notebook, List<Section> sections, List<Page> pages);
    }
}
