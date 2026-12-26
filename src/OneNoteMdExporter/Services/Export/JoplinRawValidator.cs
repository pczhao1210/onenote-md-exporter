using alxnbl.OneNoteMdExporter.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    internal static class JoplinRawValidator
    {
        internal static void Validate(string root, NotebookExportResult result)
        {
            var items = new Dictionary<string, string>();
            var parents = new Dictionary<string, string>();
            var links = new HashSet<string>();
            var resources = new HashSet<string>();
            var noteTags = new List<(string Note, string Tag)>();
            foreach (var path in Directory.EnumerateFiles(root, "*.md"))
            {
                var id = Path.GetFileNameWithoutExtension(path);
                var text = File.ReadAllText(path).ReplaceLineEndings("\n");
                var boundary = text.LastIndexOf("\n\n", StringComparison.Ordinal);
                var fields = new Dictionary<string, string>();
                var footer = boundary < 0 ? text : text[(boundary + 2)..];
                foreach (var line in footer.Split('\n'))
                {
                    var colon = line.IndexOf(':');
                    if (colon <= 0 || !fields.TryAdd(line[..colon], line[(colon + 1)..].Trim()))
                        result.Issues.Add($"Malformed RAW field in {id}.");
                }
                if (!Regex.IsMatch(id, "^[a-f0-9]{32}$") || fields.GetValueOrDefault("id") != id
                    || !fields.TryGetValue("type_", out var type) || type is not ("1" or "2" or "4" or "5" or "6")
                    || (boundary < 0 && type != "6"))
                {
                    result.Issues.Add($"Invalid Joplin RAW item: {Path.GetFileName(path)}");
                    continue;
                }
                items.Add(id, type);
                if (type == "5") continue;
                if (type == "6")
                {
                    noteTags.Add((fields.GetValueOrDefault("note_id", ""), fields.GetValueOrDefault("tag_id", "")));
                    continue;
                }
                if (type == "4")
                {
                    var ext = fields.GetValueOrDefault("file_extension");
                    if (string.IsNullOrEmpty(ext) || ext.IndexOfAny(['/', '\\']) >= 0 || ext.Contains(".."))
                    {
                        result.Issues.Add($"Invalid resource extension: {id}");
                        continue;
                    }
                    var name = id + "." + ext;
                    resources.Add(name);
                    var binary = new FileInfo(Path.Combine(root, "resources", name));
                    if (!binary.Exists || !long.TryParse(fields.GetValueOrDefault("size"), out var size) || binary.Length != size)
                        result.Issues.Add($"Missing or truncated Joplin resource: {name}");
                    continue;
                }
                parents.Add(id, fields.GetValueOrDefault("parent_id", ""));
                if (type != "1") continue;
                foreach (Match match in Regex.Matches(text[..boundary], @"(?:\]\(|(?:src|href)=[""']):/([a-f0-9]{32})"))
                    links.Add(match.Groups[1].Value);
            }
            if (parents.Count(p => p.Value == "" && items[p.Key] == "2") != 1)
                result.Issues.Add("Expected exactly one root notebook in the RAW directory.");
            foreach (var (id, parent) in parents)
                if ((parent != "" || items[id] == "1") && items.GetValueOrDefault(parent) != "2")
                    result.Issues.Add($"Invalid RAW parent {parent} for {id}.");
            foreach (var id in links)
                if (items.GetValueOrDefault(id) is not ("1" or "4")) result.Issues.Add($"Unresolved RAW link: {id}");
            foreach (var (note, tag) in noteTags)
                if (items.GetValueOrDefault(note) != "1" || items.GetValueOrDefault(tag) != "5")
                    result.Issues.Add($"Invalid RAW tag association: {note} / {tag}");
            foreach (var (id, type) in items)
                if (type == "4" && !links.Contains(id)) result.Issues.Add($"Unreferenced RAW resource: {id}");
            foreach (var file in Directory.EnumerateFiles(Path.Combine(root, "resources")))
                if (!resources.Contains(Path.GetFileName(file))) result.Issues.Add($"Missing RAW metadata: {Path.GetFileName(file)}");
        }
    }
}
