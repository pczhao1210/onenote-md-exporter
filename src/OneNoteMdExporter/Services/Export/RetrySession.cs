using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    internal sealed partial class RetrySession
    {
        private readonly string session;
        private readonly string output;
        private readonly string reportPath;
        private readonly string reportHash;
        private readonly NotebookExportResult report;
        private readonly Dictionary<string, ExportedPage> previous = new();
        private readonly string notebookFolder;
        internal string Staging { get; }
        internal HashSet<string> Selected { get; } = new();

        internal enum Mode { Online, Offline, Inspect }

        internal RetrySession(string path, string pageNumbers = null, Mode mode = Mode.Online)
        {
            path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
            session = File.Exists(path) ? Path.GetDirectoryName(path) : path;
            reportPath = Path.Combine(session, "export-summary.json");
            output = Path.Combine(session, "output");
            if ((File.Exists(path) && path != reportPath) || !File.Exists(reportPath) || !Directory.Exists(output))
                throw new InvalidDataException("Retry requires an export session containing export-summary.json and output/.");
            CheckDirectory(session);
            CheckDirectory(output);
            CheckFile(reportPath);
            reportHash = ExportServiceBase.FileHash(reportPath);
            try
            {
                report = JsonSerializer.Deserialize<NotebookExportResult>(File.ReadAllText(reportPath));
            }
            catch (JsonException ex)
            {
                throw new InvalidDataException($"Cannot read export-summary.json: {ex.Message}", ex);
            }
            if (report?.Pages == null || report.Issues == null || report.Pages.Count == 0 ||
                report.Pages.Count != report.PagesExpected || report.NoteBookExportErrorCode != null)
                throw new InvalidDataException("Retry requires a finished notebook report with a page list.");

            // Legacy reports identify the format only by the parent directory.
            report.Format ??= Directory.GetParent(session)?.Name;
            report.OriginalReportUtc ??= File.GetLastWriteTimeUtc(reportPath);
            if (report.Format is not ("md" or "markdown"))
                throw new InvalidDataException("Retry supports Obsidian and portable Markdown only. Keep legacy sessions under md/ or markdown/.");

            var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var page in report.Pages)
            {
                if (page?.Issues == null || page.Issues.Any(string.IsNullOrWhiteSpace) || string.IsNullOrWhiteSpace(page.OneNoteId) ||
                    !Guid.TryParseExact(page.Id, "N", out _) || !ids.Add(page.Id) ||
                    !previous.TryAdd(page.OneNoteId, page) || string.IsNullOrWhiteSpace(page.Path))
                    throw new InvalidDataException("Missing or duplicate page identity in export-summary.json.");
                var relative = Relative(page.Path);
                var parts = relative.Split(Path.DirectorySeparatorChar);
                notebookFolder ??= parts[0];
                if (parts.Length < 2 || parts[0] != notebookFolder || !relative.EndsWith(".md", StringComparison.OrdinalIgnoreCase)
                    || !paths.Add(relative))
                    throw new InvalidDataException($"Invalid or duplicate Markdown path: {page.Path}");
                CheckDestination(relative);
                if (page.Issues.Count > 0) Selected.Add(page.OneNoteId);
            }
            if (pageNumbers != null)
            {
                Selected.Clear();
                foreach (var token in pageNumbers.Split(','))
                {
                    if (!int.TryParse(token, out int index) || index < 1 || index > report.Pages.Count)
                        throw new InvalidDataException($"Not a flagged page number in this report: {token}");
                    var page = report.Pages[index - 1];
                    if (page.Issues.Count == 0 && !(mode == Mode.Offline && HasAppendedOriginals(page)))
                        throw new InvalidDataException($"Not a flagged page number in this report: {token}");
                    Selected.Add(page.OneNoteId);
                }
            }
            if (mode != Mode.Inspect && Selected.Count == 0)
                throw new InvalidDataException("This report has no flagged pages to retry.");
            Staging = Path.Combine(session, $"retry-{Guid.NewGuid():N}");
        }

        internal void Preview()
        {
            Console.WriteLine($"Retry selection: {Selected.Count}/{report.PagesExpected} ({report.Format})");
            for (var i = 0; i < report.Pages.Count; i++)
                if (Selected.Contains(report.Pages[i].OneNoteId))
                    Console.WriteLine($"{i + 1}: {report.Pages[i].Title}");
        }

        private static string Relative(string path)
        {
            var relative = path.Replace('\\', Path.DirectorySeparatorChar).Replace('/', Path.DirectorySeparatorChar);
            if (Path.IsPathRooted(relative) || relative.Contains(':') ||
                relative.Split(Path.DirectorySeparatorChar).Any(part => string.IsNullOrWhiteSpace(part) ||
                    part.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 ||
                    part.EndsWith('.') || part.EndsWith(' ')))
                throw new InvalidDataException($"Unsafe relative export path: {path}");
            return relative;
        }

        private static void CheckDirectory(string path)
        {
            if (new DirectoryInfo(path).LinkTarget != null)
                throw new InvalidDataException($"Retry cannot follow a directory link: {path}");
        }

        private static void CheckFile(string path)
        {
            if (new FileInfo(path).LinkTarget != null)
                throw new InvalidDataException($"Retry cannot follow a file link: {path}");
        }

        private void CheckDestination(string relative)
        {
            var path = Path.Combine(output, Relative(relative));
            CheckFile(path);
            for (var dir = Path.GetDirectoryName(path); dir != output; dir = Path.GetDirectoryName(dir))
                CheckDirectory(dir);
        }

        internal string OriginalPath(string id) => Path.Combine(output, Relative(previous[id].Path));

        internal void CheckMediaCounts(Page page)
        {
            var old = previous[page.OneNoteId];
            var images = old.Metrics?.ImagesExpected ?? 0;
            var files = old.Metrics?.FilesExpected ?? 0;
            if (old.Metrics == null)
            {
                foreach (var issue in old.Issues)
                {
                    var counts = Regex.Match(issue, @"^Image mismatch or invalid media: OneNote=(\d+),");
                    if (counts.Success && int.TryParse(counts.Groups[1].Value, out var expected)) images = expected;
                    if (issue.StartsWith("Attachment appended instead of placed inline:", StringComparison.Ordinal) ||
                        issue.StartsWith("Missing cache path for ", StringComparison.Ordinal)) files++;
                }
            }
            if (page.ExpectedImages < images || page.FileAttachements.Count < files)
                page.Warn($"Retry has fewer media than the original report: images {page.ExpectedImages}/{images}, files {page.FileAttachements.Count}/{files}. Check OneNote sync.");

            // The original XML counts can both be zero even when Word showed a workbook and previews.
            if (!old.Issues.Contains(ExportServiceBase.UnresolvedAttachment)) return;
            var path = OriginalPath(page.OneNoteId);
            if (!File.Exists(path))
            {
                page.Warn("Cannot verify attachment placeholders without the original note.");
                return;
            }
            var original = File.ReadAllText(path);
            if (ExportServiceBase.MissingPlaceholderFiles(original, page.FileAttachements.Select(a => a.FriendlyFileName)))
                page.Warn("Retry did not recover all filenames from the original attachment placeholders.");
            var references = old.Metrics?.ImagesReferenced ?? ExportServiceBase.InspectImages(original, page.Warn).Count;
            if (page.ImageReferences < references)
                page.Warn($"Retry has fewer image references than the original note: {page.ImageReferences}/{references}.");
        }

        internal void IndexResources(Page page, string directory)
        {
            var path = OriginalPath(page.OneNoteId);
            if (!File.Exists(path)) return;

            // Older reports have no resource manifest. Only reuse referenced GUID files, never names alone.
            var names = Regex.Matches(File.ReadAllText(path), @"(?<=/)[a-f0-9]{32}\.[a-zA-Z0-9]+(?=[)""'>])");
            foreach (var name in names.Select(m => m.Value).Distinct())
            {
                var relative = Path.Combine(directory, name);
                CheckDestination(relative);
                var file = Path.Combine(output, relative);
                if (File.Exists(file))
                    page.PriorResources.TryAdd((ExportServiceBase.FileHash(file), Path.GetExtension(file)),
                        Path.GetFileNameWithoutExtension(file));
            }
        }

        internal List<Page> Bind(IEnumerable<Page> pages, string stagingOutput)
        {
            var targets = new List<Page>();
            var seen = new HashSet<string>();
            foreach (var page in pages)
            {
                if (!previous.TryGetValue(page.OneNoteId, out var old)) continue;
                if (!seen.Add(page.OneNoteId))
                    throw new InvalidDataException($"Ambiguous OneNote page: {page.OneNoteId}");
                page.Id = old.Id;
                page.OverridePageFilePath = Path.Combine(stagingOutput, Relative(old.Path));
                targets.Add(page);
            }
            return targets;
        }

        internal NotebookExportResult Run(IEnumerable<Notebook> notebooks)
        {
            var matches = notebooks.Where(n => report.NotebookId != null
                ? n.OneNoteId == report.NotebookId : n.GetNotebookPath() == notebookFolder).ToList();
            if (matches.Count != 1)
                throw new InvalidDataException("Cannot uniquely identify the original notebook. Open it in desktop OneNote.");
            using var sessionLock = LockSession();
            CheckUnflaggedNotes();
            Log.Information("Retrying {Count} flagged pages. Candidates and backups: {Staging}", Selected.Count, Staging);
            var service = new MdExportService(portable: report.Format == "markdown");
            var attempt = service.ExportSession(matches[0], "", "", this);
            if (attempt.NoteBookExportErrorCode != null) return attempt;
            foreach (var id in Selected.Except(attempt.Pages.Select(p => p.OneNoteId)))
                Log.Warning("Could not locate OneNote page; keeping original: {Title}", previous[id].Title);
            if (attempt.Pages.Count == 0)
                throw new InvalidDataException($"No matching OneNote IDs. Original export preserved. See {Staging}");
            return Merge(attempt);
        }

        private FileStream LockSession() => new(Path.Combine(session, ".retry.lock"), FileMode.CreateNew,
            FileAccess.Write, FileShare.None, 1, FileOptions.DeleteOnClose);

        private void CheckUnflaggedNotes()
        {
            if (report.Pages.Any(p => p.Issues.Count == 0 && !File.Exists(OriginalPath(p.OneNoteId))))
                throw new InvalidDataException("Unflagged notes are missing. Restore the original output folder before retry.");
        }

        private bool Modified(ExportedPage page, string path) => page.Sha256 != null
            ? ExportServiceBase.FileHash(path) != page.Sha256
            : File.GetLastWriteTimeUtc(path) > report.OriginalReportUtc;

        private NotebookExportResult Merge(NotebookExportResult attempt, Dictionary<string, string> verifiedNotes = null)
        {
            var backup = Path.Combine(Staging, "backup");
            Directory.CreateDirectory(backup);
            var shared = attempt.Pages.SelectMany(p => p.Resources).GroupBy(r => r.Path)
                .Where(g => g.Count() > 1).Select(g => g.Key).ToHashSet();
            var changes = new List<(string Target, string Backup)>();
            var stale = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var committed = false;
            try
            {
                foreach (var candidate in attempt.Pages)
                {
                    var old = previous[candidate.OneNoteId];
                    if (candidate.Issues.Count != 0)
                    {
                        Log.Warning("Keeping the original page: {Title}. See {Staging}", old.Title, Staging);
                        continue;
                    }
                    var destination = OriginalPath(old.OneNoteId);
                    CheckDestination(old.Path);
                    if (verifiedNotes != null && (!File.Exists(destination) ||
                        ExportServiceBase.FileHash(destination) != verifiedNotes[old.OneNoteId]))
                        throw new InvalidDataException($"Note changed during offline verification: {destination}");
                    if (File.Exists(destination) && Modified(old, destination))
                    {
                        Log.Warning("Keeping locally modified page: {Path}", destination);
                        continue;
                    }
                    var staged = Path.Combine(Staging, "output", Relative(candidate.Path));
                    if (ExportServiceBase.FileHash(staged) != candidate.Sha256)
                        throw new InvalidDataException($"Staged note changed: {staged}");
                    foreach (var resource in candidate.Resources.DistinctBy(r => r.Path))
                    {
                        CheckDestination(resource.Path);
                        var target = Path.Combine(output, resource.Path);
                        var source = Path.Combine(Staging, "output", resource.Path);
                        Directory.CreateDirectory(Path.GetDirectoryName(target));
                        var existing = File.Exists(target);
                        if (!existing)
                        {
                            if (shared.Contains(resource.Path)) File.Copy(source, target);
                            else File.Move(source, target);
                            changes.Add((target, null));
                        }
                        if (ExportServiceBase.FileHash(target) != resource.Sha256)
                            throw new InvalidDataException($"Resource verification failed: {target}");
                        if (existing && !shared.Contains(resource.Path)) File.Delete(source);
                    }
                    var saved = Path.Combine(backup, "output", Relative(candidate.Path));
                    Directory.CreateDirectory(Path.GetDirectoryName(saved));
                    Directory.CreateDirectory(Path.GetDirectoryName(destination));
                    if (File.Exists(destination))
                    {
                        stale.UnionWith(LinkedResources(destination, Path.GetDirectoryName(destination)));
                        File.Replace(staged, destination, saved);
                        changes.Add((destination, saved));
                    }
                    else
                    {
                        File.Move(staged, destination);
                        changes.Add((destination, null));
                    }
                    foreach (var issue in old.Issues)
                        report.Issues.Remove($"{old.OneNoteId} ({old.Title}): {issue}");
                    report.Pages[report.Pages.IndexOf(old)] = candidate;
                }
                if (changes.Count == 0)
                {
                    Log.Warning("No pages replaced. Original session unchanged. Inspect {Staging}", Staging);
                    return report;
                }
                var moved = MoveUnusedResources(stale, backup, changes);
                if (moved > 0)
                    Log.Information("Moved {Count} resources no longer referenced by any note to {Backup}", moved, backup);
                report.NotebookId = attempt.NotebookId;
                report.NotebookTitle = attempt.NotebookTitle;
                report.PagesWritten = report.Pages.Count(p => File.Exists(OriginalPath(p.OneNoteId)));
                report.PagesOnError = report.Pages.Count(p => p.Issues.Count > 0);
                report.RefreshResourceTotals();
                var updated = Path.Combine(Staging, "updated.json");
                File.WriteAllText(updated, JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true }));
                if (ExportServiceBase.FileHash(reportPath) != reportHash)
                    throw new InvalidDataException("The original summary changed during retry.");
                File.Replace(updated, reportPath, Path.Combine(backup, "export-summary.json"));
                committed = true;
            }
            finally
            {
                // Undo only files installed by this attempt. Leave the backup and diagnostics for inspection.
                if (!committed)
                {
                    foreach (var (target, saved) in changes.AsEnumerable().Reverse())
                    {
                        if (saved == null) File.Delete(target);
                        else File.Copy(saved, target, true);
                    }
                }
            }
            Log.Information("Updated {Report}. Remaining flagged pages: {Count}", reportPath, report.PagesOnError);
            return report;
        }

        private static readonly Regex ResourceLink = new(@"(?<=[(<""'])[^()<>""'\s]*[a-f0-9]{32}(?:\.[A-Za-z0-9]+)?(?=[)>""'])");

        private IEnumerable<string> LinkedResources(string note, string directory)
        {
            foreach (Match link in ResourceLink.Matches(File.ReadAllText(note)))
            {
                string path;
                try
                {
                    path = Path.GetFullPath(Path.Combine(directory, Uri.UnescapeDataString(link.Value)));
                }
                catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
                {
                    continue;
                }
                if (path.StartsWith(output + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                    yield return path;
            }
        }

        private static IEnumerable<string> NotesUnder(string directory)
        {
            CheckDirectory(directory);
            foreach (var file in Directory.EnumerateFiles(directory, "*.md"))
            {
                CheckFile(file);
                yield return file;
            }
            foreach (var child in Directory.EnumerateDirectories(directory))
                foreach (var file in NotesUnder(child))
                    yield return file;
        }

        // Earlier versions of replaced notes may reference duplicates or old PDFs. Back up only files no note uses.
        private int MoveUnusedResources(HashSet<string> stale, string backup, List<(string Target, string Backup)> changes)
        {
            foreach (var retry in Directory.EnumerateDirectories(session, "retry-*"))
            {
                if (retry == Staging) continue;
                CheckDirectory(retry);
                CheckDirectory(Path.Combine(retry, "backup"));
                var saved = Path.Combine(retry, "backup", "output");
                if (!Directory.Exists(saved)) continue;
                foreach (var note in NotesUnder(saved))
                    stale.UnionWith(LinkedResources(note, Path.GetDirectoryName(Path.Combine(output, Path.GetRelativePath(saved, note)))));
            }
            // Keep literal mentions as well as IDs encoded in Markdown, wiki or HTML links.
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            void MarkUsed(string text) => used.UnionWith(Regex.Matches(text, "[a-fA-F0-9]{32}").Select(m => m.Value));
            foreach (var note in NotesUnder(output))
            {
                var text = File.ReadAllText(note);
                MarkUsed(text);
                var decoded = Uri.UnescapeDataString(WebUtility.HtmlDecode(text));
                if (decoded != text) MarkUsed(decoded);
            }
            used.UnionWith(report.Pages.SelectMany(p => p.Resources ?? [])
                .Select(r => Path.GetFileNameWithoutExtension(r.Path.Replace('\\', '/'))));
            var moved = 0;
            foreach (var file in stale.Where(f => File.Exists(f) &&
                Regex.IsMatch(Path.GetFileName(f), @"^[a-f0-9]{32}\.[A-Za-z0-9]+$") &&
                !used.Contains(Path.GetFileNameWithoutExtension(f))))
            {
                var relative = Path.GetRelativePath(output, file);
                CheckDestination(relative);
                var target = Path.Combine(backup, "output", relative);
                Directory.CreateDirectory(Path.GetDirectoryName(target));
                File.Move(file, target);
                changes.Add((file, target));
                moved++;
            }
            return moved;
        }
    }
}
