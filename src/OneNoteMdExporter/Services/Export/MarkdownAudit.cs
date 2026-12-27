using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Text.RegularExpressions;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    internal sealed partial class RetrySession
    {
        private static HashSet<string> ResourceReferences(string body, HashSet<string> issues)
        {
            var links = ExportServiceBase.InspectImages(body, message => issues.Add(message));
            // Legacy notes have no manifest. Include generated file and PDF links as well as images.
            ConverterService.OutsideCode(body, text =>
            {
                foreach (Match match in ResourceLink.Matches(text))
                {
                    var prefix = text.AsSpan(0, match.Index);
                    if (!prefix.EndsWith("](") && !prefix.EndsWith("](<") &&
                        !prefix.EndsWith("href=\"", StringComparison.OrdinalIgnoreCase) &&
                        !prefix.EndsWith("href='", StringComparison.OrdinalIgnoreCase)) continue;
                    var link = WebUtility.HtmlDecode(match.Value);
                    if (!ExportServiceBase.IsExternalImageReference(link)) links.Add(link);
                }
                return text;
            });
            return links;
        }

        internal int Audit()
        {
            var resources = new HashSet<string>();
            var hashes = new Dictionary<string, string>();
            int written = 0, flagged = 0;
            for (var i = 0; i < report.Pages.Count; i++)
            {
                var page = report.Pages[i];
                var issues = new HashSet<string>(page.Issues);
                try
                {
                    var path = OriginalPath(page.OneNoteId);
                    var body = File.ReadAllText(path);
                    written++;
                    if (page.Sha256 != null && ExportServiceBase.FileHash(path) != page.Sha256)
                        issues.Add("Note differs from its recorded checksum.");
                    var referenced = new HashSet<string>();
                    foreach (var link in ResourceReferences(body, issues))
                    {
                        var target = Uri.UnescapeDataString(link).Replace('\\', '/');
                        if (string.IsNullOrWhiteSpace(target) || target.Contains(':') ||
                            target.Contains('\0') || Path.IsPathRooted(target))
                        {
                            issues.Add($"Invalid local resource link: {link}");
                            continue;
                        }
                        var file = Path.GetFullPath(target, Path.GetDirectoryName(path));
                        var relative = Relative(Path.GetRelativePath(output, file));
                        referenced.Add(relative);
                        if (resources.Contains(relative)) continue;
                        CheckDestination(relative);
                        if (!File.Exists(file) || new FileInfo(file).Length == 0)
                            issues.Add($"Missing or empty local resource: {link}");
                        else resources.Add(relative);
                    }
                    foreach (var resource in page.Resources ?? [])
                    {
                        if (resource == null || string.IsNullOrWhiteSpace(resource.Path))
                            throw new InvalidDataException("Invalid resource record.");
                        var relative = Relative(resource.Path);
                        if (!referenced.Contains(relative))
                            issues.Add($"No active reference to recorded resource: {relative}");
                        else if (resources.Contains(relative))
                        {
                            if (!hashes.TryGetValue(relative, out var hash))
                                hashes[relative] = hash = ExportServiceBase.FileHash(Path.Combine(output, relative));
                            if (hash != resource.Sha256) issues.Add($"Resource checksum mismatch: {relative}");
                        }
                    }
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException)
                {
                    issues.Add(ex.Message);
                }
                if (issues.Count == 0) continue;
                flagged++;
                foreach (var issue in issues) Console.WriteLine($"{i + 1}: {page.Title} - {issue}");
            }
            if (ExportServiceBase.FileHash(reportPath) != reportHash)
                throw new InvalidDataException("The summary changed during audit.");
            Console.WriteLine($"Markdown audit: {written}/{report.PagesExpected} notes, {resources.Count} local resources, " +
                $"{hashes.Count} resource checksums, {flagged} flagged pages.");
            if (flagged > 0) return 3;
            if (report.Complete) return 0;
            foreach (var issue in report.Issues) Console.WriteLine(issue);
            Console.WriteLine("The original report is incomplete.");
            return 4;
        }
    }
}
