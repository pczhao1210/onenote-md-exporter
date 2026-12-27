using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    internal sealed partial class RetrySession
    {
        private static readonly Regex WordImage = new(@"\Aimage[1-9]\d*\.(?:png|jpe?g|gif|bmp)\z");
        private static readonly Regex GifWarning = new(
            @"\AImage '\./media/(?<name>image[1-9]\d*\.gif)': The extracted image is (?:blank or entirely white|fully transparent)\.\z");
        private static readonly Regex Appendix = new(
            @"(?:\n\n(?<embed>!?)\[OneNote original\]\((?<image>[^()\s]+)\)\n)+" +
            @"(?<preview>\n\n\[OneNote page \(PDF\)\]\((?<pdf>[^()\s]+)\)\n)\z");

        internal NotebookExportResult Offline(string folder, bool preview)
        {
            if (string.IsNullOrWhiteSpace(folder)) throw new InvalidDataException("Specify a previous retry folder.");
            var path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(folder, session));
            if (Path.GetDirectoryName(path) != session || !Regex.IsMatch(Path.GetFileName(path), @"\Aretry-[a-f0-9]{32}\z"))
                throw new InvalidDataException("Offline input must be a retry-<id> folder directly inside this session.");
            var source = new RetrySession(path, mode: Mode.Inspect);
            if (source.session != path || string.IsNullOrWhiteSpace(report.NotebookId) ||
                source.report.NotebookId != report.NotebookId || source.report.Format != report.Format ||
                source.report.PagesWritten != source.report.PagesExpected ||
                source.report.Pages.Any(p => !previous.TryGetValue(p.OneNoteId, out var old) ||
                    old.Id != p.Id || Relative(old.Path) != Relative(p.Path)))
                throw new InvalidDataException("Retry report does not belong to this Markdown export.");

            using var sessionLock = preview ? null : LockSession();
            CheckUnflaggedNotes();
            var attempt = new NotebookExportResult
            {
                Format = report.Format, NotebookId = report.NotebookId, NotebookTitle = report.NotebookTitle,
                PagesExpected = Selected.Count
            };
            var verified = new Dictionary<string, string>();
            Console.WriteLine($"Offline {(preview ? "preview" : "retry")}: {Selected.Count}/{report.PagesExpected}");
            for (var i = 0; i < report.Pages.Count; i++)
            {
                var page = report.Pages[i];
                if (!Selected.Contains(page.OneNoteId)) continue;
                ExportedPage candidate;
                string text;
                try
                {
                    (candidate, text, var hash) = VerifyOfflinePage(page, source);
                    verified.Add(page.OneNoteId, hash);
                }
                catch (Exception ex) when (ex is InvalidDataException or IOException or UnauthorizedAccessException)
                {
                    Console.WriteLine($"{i + 1}: keep original - {ex.Message}");
                    attempt.PagesOnError++;
                    attempt.Issues.Add($"{page.OneNoteId} ({page.Title}): {ex.Message}");
                    attempt.Pages.Add(page with { Issues = [ex.Message], Resources = [], Sha256 = null, Metrics = null });
                    continue;
                }
                if (!preview)
                {
                    var staged = Path.Combine(Staging, "output", Relative(page.Path));
                    Directory.CreateDirectory(Path.GetDirectoryName(staged));
                    File.WriteAllText(staged, text);
                    foreach (var resource in candidate.Resources)
                    {
                        var copy = Path.Combine(Staging, "output", resource.Path);
                        Directory.CreateDirectory(Path.GetDirectoryName(copy));
                        var from = page.Issues.Count == 0 ? output : source.output;
                        if (!File.Exists(copy)) File.Copy(Path.Combine(from, resource.Path), copy);
                        if (ExportServiceBase.FileHash(copy) != resource.Sha256)
                            throw new InvalidDataException("Resource changed while staging offline retry.");
                    }
                }
                attempt.PagesWritten++;
                attempt.Pages.Add(candidate);
                Console.WriteLine($"{i + 1}: {candidate.Notices.Last()}");
            }
            if (ExportServiceBase.FileHash(source.reportPath) != source.reportHash ||
                ExportServiceBase.FileHash(reportPath) != reportHash)
                throw new InvalidDataException("Summary changed during offline verification.");
            attempt.RefreshResourceTotals();
            Console.WriteLine($"Verified {attempt.PagesWritten}/{Selected.Count}; blocked {attempt.PagesOnError}.");
            if (preview) return attempt;
            if (attempt.PagesWritten == 0) return attempt;
            File.WriteAllText(Path.Combine(Staging, "export-summary.json"),
                JsonSerializer.Serialize(attempt, new JsonSerializerOptions { WriteIndented = true }));
            var updated = Merge(attempt, verified);
            Console.WriteLine($"Backup: {Path.Combine(Staging, "backup")}. Remaining flagged pages: {updated.PagesOnError}.");
            return updated.Complete && !attempt.Complete ? attempt : updated;
        }

        private static bool HasAppendedOriginals(ExportedPage page) =>
            page.Metrics is { OriginalsRecovered: > 0, ImagesReferenced: > 0 } metrics &&
            metrics.ImagesExpected - metrics.ImagesReferenced == metrics.OriginalsRecovered &&
            page.Notices is [var notice] && notice == ExportServiceBase.AppendedOriginalsNotice(metrics.OriginalsRecovered);

        private string BackupPath(string retry, string relative)
        {
            var path = Path.Combine(Path.GetFileName(retry), "backup", "output", Relative(relative));
            var file = Path.Combine(session, path);
            CheckFile(file);
            for (var dir = Path.GetDirectoryName(file); dir != session; dir = Path.GetDirectoryName(dir))
                CheckDirectory(dir);
            return file;
        }

        // A later merge may have moved an earlier note's last reference into its own backup.
        private string FindOriginal(string relative)
        {
            CheckDestination(relative);
            var current = Path.Combine(output, relative);
            if (File.Exists(current)) return current;
            foreach (var retry in Directory.EnumerateDirectories(session, "retry-*"))
            {
                if (!Regex.IsMatch(Path.GetFileName(retry), @"\Aretry-[a-f0-9]{32}\z")) continue;
                var saved = BackupPath(retry, relative);
                if (File.Exists(saved)) return saved;
            }
            throw new InvalidDataException("Original resource missing from output and retry backups.");
        }

        private static string ResourceLinkFor(string note, string resource)
            => MdExportService.EncodePath(Path.GetRelativePath(Path.GetDirectoryName(note), resource));

        private Dictionary<string, ExportedResource> VerifyResources(ExportedPage page, RetrySession source,
            string path, out HashSet<string> reused)
        {
            var links = new Dictionary<string, ExportedResource>();
            var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            reused = [];
            string directory = null;
            foreach (var item in page.Resources)
            {
                if (item == null || string.IsNullOrEmpty(item.Path) || string.IsNullOrEmpty(item.Name) ||
                    !Guid.TryParseExact(item.Id, "N", out _) || !ids.Add(item.Id))
                    throw new InvalidDataException("Invalid retry resource.");
                var relative = Relative(item.Path);
                var current = Path.Combine(output, relative);
                directory ??= Path.GetDirectoryName(relative);
                if (directory.Length == 0 || Path.GetDirectoryName(relative) != directory ||
                    Path.GetFileName(relative) != item.Id + Path.GetExtension(item.Name) ||
                    !(item.Type == "Preview" && item.Name.EndsWith(".pdf", StringComparison.Ordinal) ||
                      item.Type == "Image" && (WordImage.IsMatch(item.Name) ||
                        Regex.IsMatch(item.Name, @"\Aoriginal\.(?:png|jpe?g|gif|bmp)\z"))) ||
                    !links.TryAdd(ResourceLinkFor(path, current), item with { Path = relative }))
                    throw new InvalidDataException("Unexpected or duplicate resource in retry manifest.");
                source.CheckDestination(relative);
                CheckDestination(relative);
                var saved = Path.Combine(source.output, relative);
                if (ExportServiceBase.FileHash(saved) != item.Sha256 ||
                    saved != current && (item.Type == "Image" || File.Exists(current)) && ExportServiceBase.FileHash(current) != item.Sha256)
                    throw new InvalidDataException($"Resource checksum mismatch: {item.Id}");
                if (File.Exists(current)) reused.Add(item.Id);
                if (item.Type == "Preview") ExportServiceBase.VerifyPdf(saved);
            }
            foreach (var warning in page.Issues.Select(issue => GifWarning.Match(issue)).Where(m => m.Success))
            {
                var gifs = links.Values.Where(r => r.Name == warning.Groups["name"].Value).ToList();
                if (!OperatingSystem.IsWindows() || gifs.Count != 1 ||
                    !ImageValidationHelper.TryValidate(Path.Combine(source.output, gifs[0].Path), out _))
                    throw new InvalidDataException("GIF frames could not be verified on this system.");
            }
            return links;
        }

        private static bool EndsOutsideCode(string text, string suffix)
        {
            var outsideCode = false;
            ConverterService.OutsideCode(text, part =>
            {
                outsideCode = part.EndsWith(suffix, StringComparison.Ordinal);
                return part;
            });
            return outsideCode;
        }

        private static Match RecoveryTail(string text)
        {
            var tail = Appendix.Match(text);
            if (!tail.Success || !EndsOutsideCode(text, tail.Value))
                throw new InvalidDataException("Missing unambiguous recovery appendix.");
            return tail;
        }

        private (ExportedPage Page, string Text, string Hash) VerifyOfflinePage(ExportedPage old, RetrySession source)
        {
            if (!source.previous.TryGetValue(old.OneNoteId, out var page) || page.Metrics is not { } metrics ||
                old.Created != page.Created || old.Updated != page.Updated || !old.Issues.SequenceEqual(page.Issues) ||
                page.Resources == null || metrics.ImageRecoveryFailures != 0 || metrics.FilesExpected != 0 ||
                metrics.FilesCopied != 0 || metrics.InternalLinks != 0 ||
                old.Metrics != null && (old.Metrics.ImagesExpected != metrics.ImagesExpected ||
                    old.Metrics.FilesExpected != 0 || old.Metrics.InternalLinks != 0 || old.Metrics.PdfFallbacks > metrics.PdfFallbacks))
                throw new InvalidDataException("No matching unchanged retry page with image-only evidence.");
            var merged = old.Issues.Count == 0;
            if (merged && (!HasAppendedOriginals(old) || !HasAppendedOriginals(page) || old.Sha256 != page.Sha256 ||
                old.Metrics != metrics || old.Resources == null || !old.Resources.SequenceEqual(page.Resources)))
                throw new InvalidDataException("Current page does not match the previously merged retry.");
            var placeholder = page.Issues is [ExportServiceBase.UnresolvedAttachment];
            var styling = page.Issues is ["XML preprocessing failed, publishing the original page: 0x80042001"] &&
                page.Notices is ["OneNote rejected XML (0x80042001) through styling."];
            var mismatch = $"Image mismatch or invalid media: OneNote={metrics.ImagesExpected}, exported references={metrics.ImagesReferenced}.";
            if (!merged && !placeholder && !styling && (!page.Issues.Contains(mismatch) ||
                page.Issues.Any(issue => issue != mismatch && !GifWarning.IsMatch(issue))))
                throw new InvalidDataException("Needs online OneNote retry.");

            var path = OriginalPath(page.OneNoteId);
            var file = merged ? path : source.OriginalPath(page.OneNoteId);
            var hash = ExportServiceBase.FileHash(path);
            if (Modified(old, path) || ExportServiceBase.FileHash(file) != page.Sha256)
                throw new InvalidDataException("Locally edited note or changed retry candidate.");
            var text = File.ReadAllText(merged ? BackupPath(source.session, page.Path) : path);
            var retry = File.ReadAllText(file);
            if (ExportServiceBase.FileHash(path) != hash || ExportServiceBase.FileHash(file) != page.Sha256 ||
                ExportServiceBase.HasUnresolvedAttachment(retry, []))
                throw new InvalidDataException("Changed note or unresolved attachment.");

            var links = VerifyResources(page, merged ? this : source, path, out var reused);
            var used = new HashSet<string>();
            int restored = 0, upgraded = 0, count = 0;
            if (styling)
            {
                var previews = links.Where(l => l.Value.Type == "Preview").Select(l => l.Key).ToArray();
                if (previews is not [var preview] || metrics.PdfFallbacks != 1 || metrics.OriginalsRecovered != 0 ||
                    metrics.ImagesExpected != metrics.ImagesReferenced || string.IsNullOrWhiteSpace(text) ||
                    links.Values.Any(r => r.Type == "Image" && !WordImage.IsMatch(r.Name)))
                    throw new InvalidDataException("Styling fallback needs an unchanged body, complete images and a verified PDF.");
                var suffix = $"\n\n[OneNote page (PDF)]({preview})\n";
                if (retry != text + suffix || !EndsOutsideCode(retry, suffix))
                    throw new InvalidDataException("Different body or inactive PDF link.");
                text = retry;
                used.Add(preview);
            }
            else if (placeholder)
            {
                if (text != retry || metrics.OriginalsRecovered != 0 || metrics.PdfFallbacks != 0 ||
                    metrics.ImagesExpected != metrics.ImagesReferenced)
                    throw new InvalidDataException("Attachment warning lacks an identical complete candidate.");
            }
            else
            {
                var tail = RecoveryTail(text);
                var candidateTail = RecoveryTail(retry);
                if (text[..tail.Index] != retry[..candidateTail.Index] ||
                    tail.Groups["embed"].Captures.Any(c => c.Value != "!") ||
                    tail.Groups["image"].Captures.Count != metrics.ImagesExpected ||
                    merged && candidateTail.Groups["embed"].Captures.Any(c => c.Value != "!") ||
                    candidateTail.Groups["image"].Captures.Count != metrics.OriginalsRecovered ||
                    metrics.PdfFallbacks != 1 || !links.TryGetValue(candidateTail.Groups["pdf"].Value, out var pdf) ||
                    pdf.Type != "Preview")
                    throw new InvalidDataException("Different body or incomplete recovery appendix.");

                string LegacyFile(string link, bool preview)
                {
                    var name = link.Split('/').Last();
                    if (!Regex.IsMatch(name, preview ? @"\A[a-f0-9]{32}\.pdf\z" : @"\A[a-f0-9]{32}\.(?:png|jpe?g|gif|bmp)\z"))
                        throw new InvalidDataException("Invalid legacy resource name.");
                    var relative = Path.Combine(Path.GetDirectoryName(pdf.Path), name);
                    if (ResourceLinkFor(path, Path.Combine(output, relative)) != link)
                        throw new InvalidDataException("Unexpected legacy resource location.");
                    if (merged) return FindOriginal(relative);
                    CheckDestination(relative);
                    return Path.Combine(output, relative);
                }
                ExportServiceBase.VerifyPdf(LegacyFile(tail.Groups["pdf"].Value, true));
                var ordered = tail.Groups["image"].Captures.Select(c => ExportServiceBase.FileHash(LegacyFile(c.Value, false))).ToArray();
                var originals = links.Where(l => l.Value.Name.StartsWith("original.", StringComparison.Ordinal)).ToList();
                var byHash = originals.DistinctBy(l => l.Value.Sha256).ToDictionary(l => l.Value.Sha256, l => l.Key);
                if (originals.Count != byHash.Count ||
                    !candidateTail.Groups["image"].Captures.Select(c => c.Value).SequenceEqual(originals.Select(l => l.Key)) ||
                    !ordered.Where(byHash.ContainsKey).Distinct().SequenceEqual(originals.Select(l => l.Value.Sha256)))
                    throw new InvalidDataException("Original image order differs from retry evidence.");

                text = RepairImageSlots(text[..tail.Index], links, byHash, ordered, metrics, merged, out restored, out upgraded)
                    + candidateTail.Groups["preview"].Value;
                used.Add(candidateTail.Groups["pdf"].Value);
            }
            ExportServiceBase.RewriteImageSources(text, link =>
            {
                if (!links.TryGetValue(link, out var image) || image.Type != "Image")
                    throw new InvalidDataException("Unverified final image link.");
                used.Add(link);
                count++;
                return link;
            });
            if (count != metrics.ImagesExpected || (placeholder || styling) && used.Count != links.Count)
                throw new InvalidDataException("Final image or resource count mismatch.");
            var resources = used.Select(link => links[link]).ToList();
            var notice = styling ? ExportServiceBase.StylingFallbackNotice : placeholder ? "Verified non-file placeholder." :
                $"Verified {count} image positions; restored {restored} broken references, upgraded {upgraded} resized images.";
            return (page with
            {
                Issues = [], Notices = merged ? [notice] : [.. page.Notices ?? [], notice], Resources = resources,
                Metrics = metrics with { ImagesReferenced = count, OriginalsRecovered = restored,
                    ReusedResources = resources.Count(r => reused.Contains(r.Id)), ResumedPages = 0 },
                Sha256 = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)))
            }, text, hash);
        }

        private string RepairImageSlots(string body, Dictionary<string, ExportedResource> links,
            Dictionary<string, string> originals, string[] order, PageMetrics metrics, bool merged, out int restored, out int upgraded)
        {
            var slots = new List<(ExportedResource Image, string Hash)>();
            var numbers = new Dictionary<string, string>();
            var seen = new HashSet<string>();
            ExportServiceBase.RewriteImageSources(body, link =>
            {
                if (slots.Count >= order.Length) throw new InvalidDataException("Too many image slots.");
                var hash = order[slots.Count];
                string name;
                if (links.TryGetValue(link, out var image) && WordImage.IsMatch(image.Name))
                {
                    name = image.Name;
                    seen.Add(link);
                }
                else if (image == null && link.StartsWith("./media/", StringComparison.Ordinal) &&
                    WordImage.IsMatch(link[8..]) && originals.ContainsKey(hash))
                    name = link[8..];
                else throw new InvalidDataException("No verified original for an image slot.");
                if (numbers.TryGetValue(name, out var prior) ? prior != hash : !name.StartsWith($"image{numbers.Count + 1}.", StringComparison.Ordinal))
                    throw new InvalidDataException("Word numbering or repeated image order disagrees.");
                numbers[name] = hash;
                slots.Add((image, hash));
                return link;
            });
            restored = slots.Count(s => s.Image == null);
            if (slots.Count != order.Length || slots.Count - restored != metrics.ImagesReferenced ||
                seen.Count + originals.Count + 1 != links.Count || !slots.Any(s => s.Image?.Sha256 == s.Hash))
                throw new InvalidDataException("Incomplete image slots or missing anchors.");

            var different = slots.Where(s => s.Image != null && s.Hash != s.Image.Sha256).ToList();
            if (merged && (different.Count != 0 || restored != originals.Count ||
                !slots.Where(s => s.Image == null).Select(s => s.Hash).SequenceEqual(originals.Keys)))
                throw new InvalidDataException("Appended originals do not exactly match the missing positions.");
            var targets = different.GroupBy(s => s.Image.Sha256).Select(g =>
                new ImageValidationHelper.FileImage(g.Key, Path.Combine(output, g.First().Image.Path), g.Count())).ToList();
            var sources = originals.Select(o =>
                new ImageValidationHelper.FileImage(o.Key, Path.Combine(output, links[o.Value].Path), order.Count(h => h == o.Key))).ToList();
            var pairs = ImageValidationHelper.Match(targets, sources);
            if (different.Any(s => pairs.GetValueOrDefault(s.Image.Sha256)?.Original != s.Hash))
                throw new InvalidDataException("Image pairing is ambiguous or inconsistent with source order.");

            var index = 0;
            upgraded = different.Count(s => pairs[s.Image.Sha256].Upgrade);
            return ExportServiceBase.RewriteImageSources(body, link =>
            {
                var slot = slots[index++];
                return slot.Image == null || slot.Hash != slot.Image.Sha256 && pairs[slot.Image.Sha256].Upgrade
                    ? originals[slot.Hash] : link;
            }, repairPandocTags: true);
        }
    }
}
