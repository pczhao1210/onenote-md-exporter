using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Microsoft.Office.Interop.OneNote;
using System;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    public abstract partial class ExportServiceBase
    {
        internal static string[] ReadTags(XElement content)
        {
            var ns = content.Name.Namespace;
            var used = content.Descendants(ns + "Tag").Select(t => t.Attribute("index")?.Value).ToHashSet();
            return content.Descendants(ns + "TagDef")
                .Where(t => used.Contains(t.Attribute("index")?.Value))
                .Select(t => t.Attribute("name")?.Value.Trim())
                .Where(name => !string.IsNullOrEmpty(name))
                .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }

        private static string PlainTextFallback(XElement content)
        {
            var ns = content.Name.Namespace;
            var lines = content.Descendants(ns + "T")
                .Select(t => WebUtility.HtmlDecode(Regex.Replace(t.Value, "<[^>]*>", "")));
            return string.Join("\n\n", lines.Select(WebUtility.HtmlEncode));
        }

        private static string SourcePath(Page page, string extension)
            => Path.Combine(page.GetNotebook().SessionFolder, "sources", page.Id + extension);

        private static void PreserveSources(Page page, string xml)
        {
            void Save(string extension, PublishFormat? format)
            {
                var path = SourcePath(page, extension);
                try
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    if (format == null) File.WriteAllText(path, xml);
                    else
                    {
                        var temp = Path.Combine(GetTmpFolder(page), Guid.NewGuid().ToString("N") + extension);
                        OneNoteApp.Instance.Publish(page.OneNoteId, temp, format.Value);
                        if (new FileInfo(temp).Length == 0) throw new InvalidDataException("Empty published file.");
                        File.Move(temp, path, true);
                    }
                }
                catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or COMException)
                {
                    page.Warn($"Failed to preserve {extension} source: {ex.Message}");
                }
            }

            if (AppSettings.PreserveSourceXml) Save(".xml", null);
            if (AppSettings.PreserveSourceDocx) Save(".docx", PublishFormat.pfWord);
            if (AppSettings.PreserveSourcePdf) Save(".pdf", PublishFormat.pfPDF);
        }

        internal static void VerifyPdf(string path)
        {
            using var input = File.OpenRead(path);
            Span<byte> header = stackalloc byte[5];
            input.ReadExactly(header);
            if (!header.SequenceEqual("%PDF-"u8)) throw new InvalidDataException("Invalid PDF header.");
        }

        private void AttachVisualCopy(Page page, ref string markdown)
        {
            if (!AppSettings.AttachPdfFallback)
            {
                page.Warn("Ink or incomplete conversion detected; PDF fallback is disabled.");
                return;
            }
            try
            {
                var pdf = SourcePath(page, ".pdf");
                if (!File.Exists(pdf))
                {
                    pdf = Path.Combine(GetTmpFolder(page), Guid.NewGuid().ToString("N") + ".pdf");
                    OneNoteApp.Instance.Publish(page.OneNoteId, pdf, PublishFormat.pfPDF);
                }
                VerifyPdf(pdf);
                var preview = new Attachement(page)
                {
                    Type = AttachementType.Preview,
                    OneNotePreferredFileName = page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength) + ".pdf",
                    ActualSourceFilePath = pdf
                };
                CopyVerified(preview);
                page.Attachements.Add(preview);
                markdown += $"\n\n[OneNote page (PDF)]({GetAttachmentMdReference(preview)})\n";
            }
            catch (Exception ex) when (ex is COMException or IOException or UnauthorizedAccessException or InvalidDataException)
            {
                page.Warn($"Unable to attach the original page PDF: {ex.Message}");
            }
        }

        private static byte[] ReadBinary(Page page, XElement element)
        {
            var ns = element.Name.Namespace;
            var data = element.Element(ns + "Data")?.Value;
            if (string.IsNullOrWhiteSpace(data))
            {
                var callback = element.Element(ns + "CallbackID");
                var id = callback?.Attribute("callbackID")?.Value ?? callback?.Value;
                if (string.IsNullOrWhiteSpace(id)) throw new InvalidDataException("No original data. Sync OneNote and retry.");
                OneNoteApp.Instance.GetBinaryPageContent(page.OneNoteId, id, out data);
                if (string.IsNullOrWhiteSpace(data)) throw new InvalidDataException("Empty binary object.");
            }
            var bytes = Convert.FromBase64String(data);
            if (bytes.Length == 0) throw new InvalidDataException("Empty binary object.");
            return bytes;
        }
    }
}
