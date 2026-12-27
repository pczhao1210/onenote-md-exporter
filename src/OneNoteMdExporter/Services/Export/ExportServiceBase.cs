using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Microsoft.Office.Interop.OneNote;
using Serilog;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml.Linq;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    /// <summary>
    /// Base class for Export Service. 
    /// Contains all shared logic between exporter of different formats.
    /// Abstract methods needs to be implemented by each exporter
    /// </summary>
    public abstract partial class ExportServiceBase : IExportService
    {
        private static readonly Regex ImageAttribute = new(
            @"(?<=\s)(?<name>[\w:-]+)\s*=\s*(?:""(?<double>[^""]*)""|'(?<single>[^']*)'|(?<unquoted>[^\s>]+))",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static Match FindImageAttribute(string tag, string name) => ImageAttribute.Matches(tag)
            .FirstOrDefault(m => m.Groups["name"].Value.Equals(name, StringComparison.OrdinalIgnoreCase)) ?? Match.Empty;

        private static readonly Regex ImageMarkup = new(ConverterService.ImageMarkup, RegexOptions.Compiled);

        private static bool EscapedImage(string text, int index)
        {
            var start = index;
            while (start > 0 && text[start - 1] == '\\') start--;
            return (index - start) % 2 != 0;
        }

        internal static string RewriteImageSources(string markdown, Func<string, string> replace, bool repairPandocTags = false)
            => ConverterService.OutsideCode(markdown, text => ImageMarkup.Replace(text, match =>
            {
                if (EscapedImage(text, match.Index)) return match.Value;
                var html = match.Value.StartsWith('<');
                var tag = html ? FindImageAttribute(match.Value, "src") : match;
                if (!tag.Success) throw new InvalidDataException("The image tag has no readable src attribute.");
                var group = html ? GetFirstSuccessfulGroup(tag, "double", "single", "unquoted")
                                 : GetFirstSuccessfulGroup(tag, "angle", "plain");
                var source = html ? WebUtility.HtmlDecode(group.Value) : group.Value;
                var replacement = replace(source);
                if (source == replacement) return match.Value;
                if (repairPandocTags && source.StartsWith("./media/", StringComparison.Ordinal))
                {
                    if (!html || IsInsideHtmlElement(text, match.Index, "table"))
                        throw new InvalidDataException("Expected a standalone Pandoc HTML image tag.");
                    return MarkdownFromImageTag(match.Value, source, replacement);
                }
                var index = html ? group.Index : group.Index - match.Index;
                return match.Value.Remove(index, group.Length).Insert(index,
                    html ? WebUtility.HtmlEncode(replacement) : replacement);
            }));

        protected abstract string ExportFormatCode { get; }
        protected virtual bool UseHtmlStyling => AppSettings.UseHtmlStyling;

        /// <summary>
        /// Return location in the export folder of an attachment file
        /// </summary>
        /// <param name="page"></param>
        /// <param name="attachId">Id of the attachment</param>
        /// <param name="oneNoteFilePath">Original file path of the file in OneNote</param>
        /// <returns></returns>
        protected abstract string GetAttachmentFilePath(Attachement attachment);

        /// <summary>
        /// Get the md reference to the attachment
        /// </summary>
        /// <param name="attachment"></param>
        /// <returns></returns>
        protected abstract string GetAttachmentMdReference(Attachement attachment);

        protected abstract string GetResourceFolderPath(Page node);

        protected abstract string GetPageMdFilePath(Page page);


        protected abstract void PrepareFolders(Page page);

        protected static string GetTmpFolder(Node node)
            => node.GetNotebook().TempFolder;

        /// <summary>
        /// Export a Page and its attachments
        /// </summary>
        /// <param name="page"></param>
        /// <param name="retry">True if the execution is caused by a retry after an error on the page</param>
        /// <returns>True if the export finished with success</returns>
        protected bool ExportPage(Page page, bool retry = false)
        {
            try
            {
                // A retry reuses the Page model, so discard resources collected by the failed attempt.
                page.Attachements.Clear();
                page.Issues.Clear();
                page.Notices.Clear();
                page.LinkedPages.Clear();
                page.ImageReferences = 0;
                page.RecoveredImages = 0;
                page.ImageRecoveryFailures = 0;
                page.XmlFallback = false;
                page.OverrideOneNoteId = null;

                OneNoteApp.Instance.GetPageContent(page.OneNoteId, out var xmlPageContentStr, PageInfo.piBinaryDataFileType);

                var xmlPageContent = XDocument.Parse(xmlPageContentStr).Root;
                var ns = xmlPageContent.Name.Namespace;
                PreserveSources(page, xmlPageContentStr);

                PrepareFolders(page);
                var checkpoint = string.IsNullOrWhiteSpace(AppSettings.CheckpointDirectory) || AppSettings.Debug || AppSettings.KeepOneNoteTempFiles
                    ? null : new PageCheckpoint(page, xmlPageContentStr, UseHtmlStyling);
                page.Resumed = checkpoint?.TryRestore() == true;
                string pageMd;
                var conversionFailed = false;
                var stylingOnly = false;
                try
                {
                    pageMd = page.Resumed
                        ? File.ReadAllText(Path.Combine(GetTmpFolder(page), "pandoc", "page.md"))
                        : PublishAndConvert(page, xmlPageContent, out stylingOnly);
                }
                catch (Exception ex) when (ex is IOException or InvalidDataException or TimeoutException ||
                    ex is COMException && ex.HResult != unchecked((int)0x800706BA) && ex.HResult != unchecked((int)0x800706BE))
                {
                    page.Warn($"Using text fallback after conversion failed: {ex.Message}");
                    pageMd = PlainTextFallback(XElement.Parse(xmlPageContentStr));
                    conversionFailed = true;
                }

                if (!conversionFailed) ConverterService.PageMdPostConversion(ref pageMd, page.Title, UseHtmlStyling);
                // Word can expose a workbook and its previews before the first XML read lists any files.
                if (!conversionFailed && Placeholder.IsMatch(pageMd) && !AttachmentElements(xmlPageContent).Any() &&
                    HasUnresolvedAttachment(pageMd, []))
                {
                    checkpoint = null;
                    xmlPageContent = RefreshAttachmentContent(page, xmlPageContent);
                }
                page.Author = xmlPageContent.Element(ns + "Title")?.Element(ns + "OE")?.Attribute("author")?.Value ?? "unknown";
                page.Tags = ReadTags(xmlPageContent);
                var ink = xmlPageContent.Descendants().Any(e => e.Name.LocalName.StartsWith("Ink", StringComparison.Ordinal));
                ProcessPageAttachments(ns, page, xmlPageContent);
                var images = xmlPageContent.Descendants(ns + "Image").ToList();
                page.ExpectedImages = images.Count;
                var mediaFailed = !conversionFailed && !ExtractImagesToResourceFolder(page, ref pageMd, markMissing: true);
                mediaFailed |= page.ImageReferences < images.Count;
                var uniqueImages = page.Attachements.Count(a => a.Type == AttachementType.Image);
                if (uniqueImages < images.Count)
                    mediaFailed |= images.Select(image => image.Element(ns + "Data")?.Value)
                        .Where(value => !string.IsNullOrEmpty(value)).Distinct().Count() > uniqueImages;
                if (!mediaFailed && page.Attachements.Any(a => a.SuspectImage != null))
                    mediaFailed = !ConfirmPlaceholders(page, images);
                var checkThumbnails = page.ImageReferences == images.Count && page.ImageAttachements.Any(a => a.ThumbnailSize)
                    && images.All(i => i.Element(ns + "Data") != null || i.Element(ns + "CallbackID") != null);
                if (mediaFailed || checkThumbnails)
                {
                    RecoverOriginalImages(page, images, ref pageMd);
                    mediaFailed |= page.RecoveredImages > 0 || page.ImageRecoveryFailures > 0;
                }

                if (string.IsNullOrWhiteSpace(pageMd) && xmlPageContent.Descendants(ns + "Outline").Any())
                {
                    page.Warn("Page with OneNote content produced an empty body.");
                    pageMd = PlainTextFallback(XElement.Parse(xmlPageContentStr));
                    conversionFailed = true;
                }
                var textVerified = stylingOnly && !conversionFailed && ContainsSourceText(xmlPageContent, pageMd);
                if (ink || mediaFailed || conversionFailed || page.XmlFallback)
                    AttachVisualCopy(page, ref pageMd);

                ExportPageAttachments(page, ref pageMd);
                pageMd = ConverterService.OutsideCode(pageMd, text => links.Convert(page, text, GetPageWikilink, GetPageLinkTarget));
                if (stylingOnly)
                {
                    if (textVerified && !mediaFailed && page.Issues.Count == 0 &&
                        page.ExpectedImages == page.ImageReferences && page.ExpectedFiles == page.FileAttachements.Count &&
                        page.Attachements.Any(a => a.Type == AttachementType.Preview))
                        page.Notice(StylingFallbackNotice);
                    else
                        page.Warn("Could not verify text, media and PDF after OneNote rejected styling XML (0x80042001).");
                }

                WritePageMdFile(page, FinalizePageMdPostProcessing(page, pageMd));
                if (page.Issues.Count == 0)
                {
                    if (!page.Resumed && !page.XmlFallback) checkpoint?.Save(page);
                    foreach (var attachment in page.Attachements.Where(a => a.ContentKey != null && !a.Shared))
                        page.GetNotebook().ResourceIds.TryAdd(attachment.ContentKey, attachment.Id);
                }
                return page.Issues.Count == 0;
            }
            catch (Exception ex)
            {
                CleanupFailedPageArtifacts(page);

                if (ex.Message.Contains("0x800706BE"))
                {
                    LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessingIsOneNoteRunning"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                }
                else if (ex.Message.Contains("0x800706BA")) // Server RPC not available, occurs after a crash of OneNote
                {
                    if (!retry)
                    {
                        // 1st attempt, reinit OneNote connector and make a 2nd try

                        var delayBeforeRetrySeconds = 10;
                        LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessingRetryInProgress"), page.TitleWithPageLevelTabulation, page.Id, ex.Message, delayBeforeRetrySeconds));

                        // Recreate OneNote COM component to avoid "Server RPC not available" errors
                        try
                        {
                            OneNoteApp.CleanUp();
                            Thread.Sleep(delayBeforeRetrySeconds * 1000);
                            OneNoteApp.RenewInstance();
                        }
                        catch (Exception renewalException)
                        {
                            LogError(
                                page,
                                renewalException,
                                $"Unable to renew the OneNote connection: {renewalException.Message}");
                            page.Warn(renewalException.Message);
                            return false;
                        }

                        var retrySuccess = ExportPage(page, true);
                        if (retrySuccess)
                        {
                            Log.Information($"Page '{page.GetPageFileRelativePath(AppSettings.MdMaxFileLength)}': {Localizer.GetString("SuccessPageExportAfterRetry")}");
                            return true;
                        }
                        else
                            LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                    }
                    else
                    {
                        LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                    }
                }
                else
                {
                    LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                }

                page.Warn(ex.Message);
                return false;
            }
        }

        internal const string StylingFallbackNotice =
            "OneNote rejected styling XML (0x80042001); verified original page exported with PDF. Colours or highlighting may differ.";

        private string PublishAndConvert(Page page, XElement content, out bool stylingOnly)
        {
            stylingOnly = false;
            if (!AppSettings.DisablePageXmlPreProcessing)
            {
                try
                {
                    page.OverrideOneNoteId = PageXmlPreProcessing(page, content, out stylingOnly);
                }
                catch (Exception ex) when (ex is COMException or InvalidOperationException or ArgumentException)
                {
                    page.XmlFallback = true;
                    page.Warn($"XML preprocessing failed, publishing the original page: {ex.Message}");
                }
            }
            var docx = Path.Combine(GetTmpFolder(page), page.Id + ".docx");
            File.Delete(docx);
            var original = SourcePath(page, ".docx");
            if (AppSettings.PreserveSourceDocx && page.OverrideOneNoteId == null && File.Exists(original))
                File.Copy(original, docx);
            else OneNoteApp.Instance.Publish(page.OverrideOneNoteId ?? page.OneNoteId, docx, PublishFormat.pfWord);
            if (AppSettings.Debug || AppSettings.KeepOneNoteTempFiles)
                File.Copy(docx, GetDiagnosticPath(page, ".docx"), true);
            var markdown = ConverterService.ConvertDocxToMd(page, docx, GetTmpFolder(page));
            if (AppSettings.Debug) File.WriteAllText(GetDiagnosticPath(page, ".pandoc.md"), markdown);
            return markdown;
        }

        protected virtual string GetPageWikilink(Page source, Page target, string linkText)
            => $"[{linkText}]({GetPageLinkTarget(source, target)})";
        protected abstract string GetPageLinkTarget(Page source, Page target);

        private static string GetDiagnosticPath(Page page, string extension)
        {
            var directory = Directory.CreateDirectory(Path.Combine(page.GetNotebook().SessionFolder, "diagnostics"));
            return Path.Combine(directory.FullName, page.Id + extension);
        }

        protected static bool RenewOneNoteConnectionIfNeeded(int completedPageCount)
        {
            var interval = AppSettings.OneNoteConnectionRenewalPageInterval;
            if (interval <= 0 || completedPageCount == 0 || completedPageCount % interval != 0)
                return true;

            try
            {
                Log.Information("Renewing the OneNote connection after {PageCount} exported pages.", completedPageCount);
                OneNoteApp.RenewInstance();
                return true;
            }
            catch (Exception ex)
            {
                Log.Error(ex, "Unable to renew the OneNote connection after {PageCount} exported pages.", completedPageCount);
                return false;
            }
        }

        internal static void EnsureSectionPathUniqueness(Node parent)
        {
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var section in parent.Childs.OfType<Section>())
            {
                var baseName = section.Title.SafeName(AppSettings.MdMaxFileLength, "section");

                var candidate = baseName;
                var suffixNumber = 1;
                while (!usedNames.Add(candidate))
                {
                    var suffix = $"-{suffixNumber++}";
                    var prefixLength = Math.Max(0, AppSettings.MdMaxFileLength - suffix.Length);
                    candidate = baseName.Left(prefixLength).TrimEnd(' ', '.') + suffix;
                }

                section.OverridePathName = candidate;
                EnsureSectionPathUniqueness(section);
            }
        }

        /// <summary>
        /// Pre-process OneNote XML page for: Sections unfold, Convert OneNote tags to #hash-tags, Keep checkboxes, etc.
        //  To avoid any modification on OneNote original page, if page XML content was changed due pre-processing 
        //  the modified page is stored in a temporary notebook that will be used to export page in replacement to the original page
        // /!\ Copy a page in the temporary notebook is resource intensive and should be avoided when possible /!\
        /// </summary>
        private string PageXmlPreProcessing(Page page, XElement content, out bool stylingOnly)
        {
            stylingOnly = false;
            var ns = content.Name.Namespace;
            var steps = new (string Name, Action<XElement> Apply)[]
            {
                ("unfold", xml => xml.Descendants(ns + "OE").Attributes("collapsed").Remove()),
                ("tags", xml => ConvertOnenoteTags(xml, ns)),
                ("indentation", xml =>
                {
                    if (AppSettings.IndentingStyle != IndentingStyleEnum.LeaveAsIs)
                        ConvertIndentation(xml, ns, AppSettings.IndentingStyle);
                }),
                ("separators", xml => AddHorizontalBarBeforeTextblocks(xml, ns)),
                ("styling", xml => { if (UseHtmlStyling) EscapeStylingSpan(xml, ns); })
            };
            // ClonePage changes IDs. Always rebuild from the unmodified source, dropping only
            // the last effective transformation after OneNote explicitly rejects the XML.
            var limit = steps.Length;
            while (true)
            {
                var xml = new XElement(content);
                int first = limit, last = -1, current = 0;
                void Changed(object sender, XObjectChangeEventArgs args)
                {
                    first = Math.Min(first, current);
                    last = current;
                }
                xml.Changed += Changed;
                for (; current < limit; current++) steps[current].Apply(xml);
                xml.Changed -= Changed;
                if (last < 0) return null;
                try
                {
                    return TemporaryNotebook.ClonePage(xml);
                }
                catch (COMException ex) when (ex.HResult == unchecked((int)0x80042001))
                {
                    page.XmlFallback = true;
                    page.Notice($"OneNote rejected XML (0x80042001) through {steps[last].Name}.");
                    if (first == last && steps[last].Name == "styling")
                    {
                        stylingOnly = true;
                        return null;
                    }
                    if (last == first) throw;
                    limit = last;
                    page.Notice($"Retrying XML without {steps[last].Name}.");
                }
            }
        }

        /// <summary>
        /// Escape html tag not translated in markdown by PanDoc and that should be 
        /// included in markdown output
        /// </summary>
        /// <param name="xmlPageContent"></param>
        /// <param name="ns"></param>
        private static void EscapeStylingSpan(XElement xmlPageContent, XNamespace ns)
        {
            var styleRegexSearchStr = @"\s*[a-zA-Z0-9\s\.\#;:-]*((?:color|background)[^']*)";
            var styleRegexReplaceStr = @"\s*([^']*)";

            var htmlRegex = new Regex(@"<span\s+style='" + styleRegexSearchStr + @"'>(.*?)<\/span>");
            var styleRegex = new Regex(styleRegexSearchStr);

            foreach (var xmlText in xmlPageContent.Descendants(ns + "T"))
            {
                if (xmlText.FirstNode is not XCData cdataNode)
                {
                    // Only log if the tag is one we expect to handle
                    Log.Warning($"Found T-element but no CDATA-element, with Value: '{xmlText?.Value}'");
                    continue;
                }
                XCData innerNode = xmlText.FirstNode as XCData;
                var styleAttribute = xmlText.Attribute("style") ?? xmlText.Parent?.Attribute("style");

                // Case 1 - Style attribute is defined in a span html tag => Escape span tag
                if (htmlRegex.IsMatch(innerNode.Value))
                {

                    var htmlRegexReplace = new Regex(@"<span\s+style='" + styleRegexReplaceStr + @"'>(.*?)<\/span>");

                    innerNode.Value = htmlRegexReplace.Replace(innerNode.Value, match =>
                    {
                        // Remove \n in style tag to prevent PanDoc to replace them by <BR /> tags
                        return $"«span style='{match.Groups[1].ToString().Replace('\n', ' ')}'»{match.Groups[2]}«/span»";
                    });
                }
                // Case 2 - Style attribute is defined in the parent html tag => Add span tag 
                else if (styleRegex.IsMatch(styleAttribute?.Value ?? ""))
                {
                    var match = styleRegex.Match(styleAttribute?.Value ?? "");
                    if (match.Success)
                    {
                        // Remove \n in style tag to prevent PanDoc to replace them by <BR /> tags
                        var newValue = $"«span style='{match.Groups[1].ToString().Replace('\n', ' ') }'»{innerNode.Value}«/span»";
                        innerNode.Value = newValue;
                    };
                }
            }
        }


        private static readonly string HorizontalBar = "---" + Environment.NewLine + Environment.NewLine;
        private void AddHorizontalBarBeforeTextblocks(XElement xmlPageContent, XNamespace ns)
        {
            // Skip the first outline element
            foreach (var outline in xmlPageContent.Descendants(ns + "Outline").Skip(1))
            {
                // Find the first <T> element with a CDATA node (to be sure)
                var textElement = outline
                    .Descendants(ns + "T")
                    .FirstOrDefault(e => e.LastNode != null && e.LastNode.NodeType.ToString() == "CDATA");

                if (textElement == null)
                    continue;

                // Add a new line with the horizontal bar before the text element
                var emptyLineXml = new XElement(ns + "OE", new XAttribute("alignment", "left"),
                    new XElement(ns + "T", 
                    new XCData($"{HorizontalBar}")));
                if (textElement.Parent?.Name == ns + "OE" && textElement.Parent.Parent?.Name == ns + "OEChildren")
                    textElement.Parent.Parent.AddFirst(emptyLineXml);
            }
        }

        const int EmSpacesPerIndent = 2;
        private void ConvertIndentation(XElement xmlPageContent, XNamespace ns, IndentingStyleEnum indentStyle)
        {
            string defaultFontSize = getQuickStyleFontsize(xmlPageContent, ns);
            foreach (var textElement in xmlPageContent.Descendants(ns + "T"))
            {
                // Determine indentation level and skip if not indented
                int indentLevel = textElement.Ancestors(ns + "OEChildren").Count() - 1;
                if (indentLevel <= 0)
                    continue;

                // If already a list, we can skip it
                if (textElement.Parent?.Name != ns + "OE" || textElement.Parent.Element(ns + "List") != null)
                    continue;

                // If inside a table, we skip it
                if (textElement.Ancestors(ns + "Table").Count() > 0)
                    continue;

                switch (indentStyle)
                {
                    case IndentingStyleEnum.ConvertToEmSpaces:
                        if (textElement.FirstNode is XText text)
                            text.Value = Repeat("&emsp;", indentLevel * EmSpacesPerIndent) + text.Value;
                        break;
                    case IndentingStyleEnum.ConvertToBullets:
                        var bulletList = CreateListElement(ns, indentLevel, defaultFontSize);
                        textElement.AddBeforeSelf(bulletList);
                        break;
                }
            }
        }

        // Create list element with bullet:
        //      <one:List>
        //          <one:Bullet bullet = "13" fontSize = "11.0"/>
        //      </one:List>
        private XElement CreateListElement(XNamespace ns, int indentLevel, string fontSize)
        {
            return new XElement(ns + "List",
                new XElement(ns + "Bullet",
                    new XAttribute("bullet", indentLevel.ToString()),
                    new XAttribute("fontSize", fontSize)));
        }

        public string Repeat(string text, int n)
        {
            var textAsSpan = text.AsSpan();
            var span = new Span<char>(new char[textAsSpan.Length * n]);
            for (var i = 0; i < n; i++)
            {
                textAsSpan.CopyTo(span.Slice((int)i * textAsSpan.Length, textAsSpan.Length));
            }

            return span.ToString();
        }

        private Dictionary<string, string[]> GetTagDefDict(XElement xmlPageContent, XNamespace ns) {
            // Get all tag definitions from the page content
            Dictionary<string, string[]> tags = [];

            foreach (var tagDef in xmlPageContent.Descendants(ns + "TagDef"))
            {
                if (!string.IsNullOrEmpty(tagDef.Attribute("symbol")?.Value) && !string.IsNullOrEmpty(tagDef.Attribute("index")?.Value))
                {
                    if(TagsDefMap.Map.TryGetValue(tagDef.Attribute("symbol")?.Value, out var value))
                    {
                        tags[tagDef.Attribute("index")?.Value] = value;
                    }
                    else
                    {
                        Log.Debug("GetTagDefDict: tag symbol " + tagDef.Attribute("symbol")?.Value + " ("+ tagDef.Attribute("name")?.Value + ") not found");
                    }

                }
            }
            return tags;
        }



        /// <summary>
        /// Convert Onenote tags to custom tags/emoticons in the text content so the tag information is conveyed to end result.
        /// In theory you could try and replace the custom tags with markdown compatible elements (e.g. for tasks), but this has too many edge cases (e.g. task in table).
        /// If you want to do this, you could use the "FinalizePageMdPostProcessing" method for this.
        /// </summary>
        /// <param name="xmlPageContent"></param>
        /// <param name="ns"></param>
        private void ConvertOnenoteTags(XElement xmlPageContent, XNamespace ns)
        {
            var tagsDef = GetTagDefDict(xmlPageContent, ns);

            // Find occurances and replace
            foreach (var tagElement in xmlPageContent.Descendants(ns + "Tag"))
            {
                // Get the corresponding text element
                XElement textElement = tagElement.Parent.Element(ns + "T");
                if (textElement?.FirstNode is not XCData)
                {
                    Log.Warning($"Found tag, but couldn't add custom tag. No CDATA-field found for element with content: '{textElement?.Value}'");
                    continue;
                }

                var tagIndex = tagElement.Attribute("index")?.Value;
                if (tagIndex == null || !tagsDef.ContainsKey(tagIndex))
                    continue;

                // Determine which custom tag to use
                var customTagSymbols = tagsDef[tagElement.Attribute("index")?.Value];
                string customTag = customTagSymbols.Length > 1 && tagElement.Attribute("completed")?.Value == "true" ? customTagSymbols[1] : customTagSymbols[0];

                // Add custom tag right before the tasks inner content
                XCData innerNode = textElement.FirstNode as XCData;
                var endtag = customTag == "==" ? "==" : "";
                var spacer = customTag == "==" ? "" : " ";

                innerNode.Value = $"{customTag}{spacer}{innerNode.Value}{endtag}";
                if (!innerNode.Value.EndsWith("\n&nbsp;\n")) innerNode.Value += "\n&nbsp;\n";
            }
        }

        private static string getQuickStyleFontsize(XElement xmlPageContent, XNamespace ns)
        {
            return getElementAttributeValue(xmlPageContent, ns, "QuickStyleDef", "p", "fontSize", "11.0");
        }
        private static string getElementAttributeValue(XElement xmlPageContent, XNamespace ns, string elementLabel, string elementName, string attributeLabel, string defaultValue)
        {
            return xmlPageContent
                .Descendants(ns + elementLabel)
                .FirstOrDefault(e => e.Attribute("name")?.Value == elementName)
                ?.Attribute(attributeLabel)?.Value ?? defaultValue;
        }

        protected abstract string FinalizePageMdPostProcessing(Page page, string md);

        private static void LogError(Page p, Exception ex, string message)
        {
            Log.Warning($"Page '{p.GetPageFileRelativePath(AppSettings.MdMaxFileLength)}': {message}");
            Log.Debug(ex, ex.Message);
        }

        /// <summary>
        /// Final class needs to implement logic to write the md file of the page in the export folder
        /// </summary>
        /// <param name="page">The page</param>
        /// <param name="pageMd">Markdown content of the page</param>
        protected abstract void WritePageMdFile(Page page, string pageMd);


        /// <summary>
        /// Create attachment files in export folder, and update page's markdown to insert md reference that link to the attachment files
        /// </summary>
        /// <param name="page"></param>
        /// <param name="pageMdFileContent">Markdown content of the page</param>
        internal void ExportPageAttachments(Page page, ref string pageMdFileContent)
        {
            foreach (var attach in page.Attachements.ToArray())
            {
                try
                {
                    if (attach.Type == AttachementType.File)
                        CopyVerified(attach);
                    if (!attach.Shared) FinalizeExportPageAttachments(page, attach);
                    if (attach.Type == AttachementType.File &&
                        !InsertPageMdAttachmentReference(ref pageMdFileContent, attach, GetAttachmentMdReference))
                        page.Warn($"Attachment appended instead of placed inline: {attach.FriendlyFileName}");
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or InvalidDataException)
                {
                    page.Warn($"Resource failed: {attach.FriendlyFileName}: {ex.Message}");
                    if (attach.Type == AttachementType.File)
                    {
                        page.Attachements.Remove(attach);
                        pageMdFileContent += $"\n\n[Missing attachment: {EscapeLabel(attach.FriendlyFileName)}]\n";
                    }
                }
            }
        }

        private void CopyVerified(Attachement attachment)
        {
            var destination = GetAttachmentFilePath(attachment);
            Directory.CreateDirectory(Path.GetDirectoryName(destination));
            using var input = File.OpenRead(attachment.ActualSourceFilePath);
            if (input.Length == 0) throw new IOException("Empty resource.");
            var hash = SHA256.HashData(input);
            attachment.Sha256 = Convert.ToHexString(hash);
            if (AppSettings.DeduplicateResources)
            {
                var name = attachment.Type == AttachementType.File ? attachment.FriendlyFileName : Path.GetExtension(destination);
                attachment.ContentKey = $"{Path.GetDirectoryName(destination)}|{attachment.Type}|{name}|{attachment.Sha256}";
                if (attachment.ParentPage.GetNotebook().ResourceIds.TryGetValue(attachment.ContentKey, out var id))
                {
                    attachment.Id = id;
                    attachment.Shared = true;
                    return;
                }
            }
            if (attachment.ParentPage.PriorResources.TryGetValue((attachment.Sha256, Path.GetExtension(destination)), out var priorId))
            {
                // Retry stages a copy under the previous name; the merge keeps the identical existing file.
                attachment.Id = priorId;
                attachment.Reused = true;
                destination = GetAttachmentFilePath(attachment);
                if (File.Exists(destination) && FileHash(destination) == attachment.Sha256)
                {
                    attachment.Shared = true;
                    return;
                }
            }
            input.Position = 0;
            using var output = new FileStream(destination, FileMode.CreateNew, FileAccess.ReadWrite);
            input.CopyTo(output);
            output.Position = 0;
            if (input.Length != output.Length || !hash.SequenceEqual(SHA256.HashData(output)))
                throw new IOException($"Copy verification failed: {destination}");
        }

        private static string EscapeLabel(string value)
            => (value ?? "attachment").Replace("\\", "\\\\").Replace("[", "\\[").Replace("]", "\\]")
                .Replace('\r', ' ').Replace('\n', ' ');

        /// <summary>
        /// Final class needs to implement logic to write the md file of the attachment file in the export folder (if needed)
        /// </summary>
        /// <param name="page">The page</param>
        /// <param name="attachment">The attachment</param>
        protected abstract void FinalizeExportPageAttachments(Page page, Attachement attachment);


        private static readonly Regex Placeholder = new(@"(?:\\<\\<|&lt;&lt;|<<)(?<fileName>[^\r\n]*?)(?:\\>\\>|&gt;&gt;|>>)");
        private static string NormalizeName(string name) => Regex.Replace(name, @"\s+", " ").Trim();
        private static string PlaceholderName(Match match)
            => NormalizeName(WebUtility.HtmlDecode(Regex.Replace(match.Groups["fileName"].Value, @"\\([!-/:-@\[-`{-~])", "$1")));

        internal const string UnresolvedAttachment = "Unresolved attachment placeholder.";

        internal static bool HasUnresolvedAttachment(string markdown, IEnumerable<string> files)
            => AttachmentPlaceholders(markdown, files).Count != 0;

        internal static bool MissingPlaceholderFiles(string original, IEnumerable<string> copied)
        {
            var available = copied.Select(NormalizeName).ToList();
            foreach (var name in AttachmentPlaceholders(original, []))
            {
                var index = available.FindIndex(file => name.Equals(file, StringComparison.OrdinalIgnoreCase));
                if (index < 0) return true;
                available.RemoveAt(index);
            }
            return false;
        }

        private static List<string> AttachmentPlaceholders(string markdown, IEnumerable<string> files)
        {
            var names = files.Select(NormalizeName).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var found = new List<string>();
            ConverterService.OutsideCode(markdown, text =>
            {
                foreach (Match match in Placeholder.Matches(text))
                {
                    var name = PlaceholderName(match);
                    if (names.Contains(name) || Regex.IsMatch(name, @"^[^<>:""/\\|?*]+\.[\p{L}\p{N}_+-]{1,16}$"))
                        found.Add(name);
                }
                return text;
            });
            return found;
        }

        internal static bool InsertPageMdAttachmentReference(ref string pageMdFileContent, Attachement attach, Func<Attachement, string> getAttachMdReferenceMethod)
        {
            var name = attach.FriendlyFileName;
            var normalized = NormalizeName(name);
            // Collapsing spaces must not confuse two distinct files on the same page.
            var ambiguous = attach.ParentPage.Attachements.Any(a => a.Type == AttachementType.File
                && !string.Equals(a.FriendlyFileName, name, StringComparison.OrdinalIgnoreCase)
                && string.Equals(NormalizeName(a.FriendlyFileName), normalized, StringComparison.OrdinalIgnoreCase));
            var replaced = false;
            var link = $"[{EscapeLabel(attach.FriendlyFileName)}]({getAttachMdReferenceMethod(attach)})";
            var pageMdFileContentModified = ConverterService.OutsideCode(pageMdFileContent, text =>
                Placeholder.Replace(text, delegate (Match match)
            {
                if (!replaced && !ambiguous && PlaceholderName(match).Equals(normalized, StringComparison.OrdinalIgnoreCase))
                {
                    replaced = true;
                    if (IsInsideHtmlElement(text, match.Index, "table"))
                        return $"<a href=\"{WebUtility.HtmlEncode(getAttachMdReferenceMethod(attach))}\">{WebUtility.HtmlEncode(attach.FriendlyFileName)}</a>";
                    return link;
                }
                else
                {
                    // not the current attachment, ignore
                    return match.Value;
                }
            }));

            pageMdFileContent = replaced ? pageMdFileContentModified : pageMdFileContentModified + $"\n\n{link}\n";
            return replaced;
        }

        internal static bool ConfirmPlaceholders(Page page, List<XElement> images)
        {
            var suspects = page.ImageAttachements.Where(a => a.SuspectImage != null).ToList();
            foreach (var image in images)
            {
                try
                {
                    var hash = Convert.ToHexString(SHA256.HashData(ReadBinary(page, image)));
                    var copy = suspects.FirstOrDefault(a => a.Sha256 == hash);
                    if (copy == null) continue;
                    page.Notice($"Original image is byte-identical: {copy.SuspectImage}");
                    copy.SuspectImage = null;
                    suspects.Remove(copy);
                    if (suspects.Count == 0) return true;
                }
                catch (Exception ex) when (ex is COMException or FormatException or InvalidDataException)
                {
                    Log.Debug(ex, "Cannot confirm original image; checking the complete page.");
                    return false;
                }
            }
            return false;
        }

        internal void RecoverOriginalImages(Page page, List<XElement> images, ref string markdown)
        {
            var exported = page.ImageAttachements.Where(a => a.Sha256 != null).ToLookup(a => a.Sha256);
            var remaining = exported.ToDictionary(g => g.Key, g => g.Sum(a => a.InlineReferences));
            var occurrences = new Dictionary<string, int>();
            var order = new List<string>();
            var unmatched = new List<(string Hash, string Format, string Path)>();
            var gap = images.Count - page.ImageReferences;
            var matched = 0;
            try
            {
                foreach (var image in images)
                {
                    try
                    {
                        var bytes = ReadBinary(page, image);
                        var hash = Convert.ToHexString(SHA256.HashData(bytes));
                        order.Add(hash);
                        if (exported.Contains(hash))
                        {
                            if (remaining[hash] > 0)
                            {
                                remaining[hash]--;
                                matched++;
                                var suspect = exported[hash].FirstOrDefault(a => a.SuspectImage != null);
                                if (suspect != null)
                                {
                                    page.Notice($"Original image is byte-identical: {suspect.SuspectImage}");
                                    suspect.SuspectImage = null;
                                }
                            }
                            continue;
                        }
                        occurrences[hash] = occurrences.GetValueOrDefault(hash) + 1;
                        if (occurrences[hash] > 1) continue;
                        var format = image.Attribute("format")?.Value.ToLowerInvariant();
                        if (bytes is [137, 80, 78, 71, ..]) format = "png";
                        else if (bytes is [255, 216, 255, ..]) format = "jpg";
                        else if (bytes.AsSpan().StartsWith("GIF8"u8)) format = "gif";
                        else if (format is not ("png" or "jpg" or "jpeg" or "gif" or "bmp" or "tiff" or "emf" or "wmf"))
                            format = "bin";
                        Directory.CreateDirectory(GetTmpFolder(page));
                        var path = Path.Combine(GetTmpFolder(page), Guid.NewGuid().ToString("N") + ".bin");
                        unmatched.Add((hash, format, path));
                        File.WriteAllBytes(path, bytes);
                    }
                    catch (Exception ex) when (ex is COMException or FormatException or IOException or UnauthorizedAccessException or InvalidDataException)
                    {
                        page.ImageRecoveryFailures++;
                        page.Warn($"Could not recover original image: {ex.Message}");
                    }
                }

                foreach (var suspect in page.ImageAttachements.Where(a => a.SuspectImage != null))
                    page.Warn(suspect.SuspectImage);

                // Use appearance only when it accounts for every reference and leaves exactly the missing originals.
                var targets = remaining.Where(r => r.Value > 0).Select(r =>
                    new ImageValidationHelper.FileImage(r.Key, GetAttachmentFilePath(exported[r.Key].First()), r.Value)).ToList();
                var sources = unmatched.Select(o => new ImageValidationHelper.FileImage(o.Hash, o.Path, occurrences[o.Hash])).ToList();
                var pairs = ImageValidationHelper.Match(targets, sources);
                var paired = pairs.Values.Select(pair => pair.Original).ToHashSet();
                var accounted = pairs.Keys.Sum(hash => remaining[hash]);
                if (pairs.Count > 0 && matched + accounted == page.ImageReferences && unmatched.Count - pairs.Count == gap &&
                    page.ImageRecoveryFailures == 0 && page.Issues.Count == 0 &&
                    unmatched.All(o => o.Format is "png" or "jpg" or "jpeg" or "bmp" or "gif") &&
                    (!pairs.Any(p => p.Value.Upgrade || exported[p.Key].First().FriendlyFileName.EndsWith(".gif", StringComparison.OrdinalIgnoreCase))
                        || VerifyImageOrder(page, markdown, order, pairs, occurrences)))
                {
                    matched += accounted;
                    page.Notice($"Matched {accounted} re-encoded image(s) by appearance.");
                    foreach (var (hash, pair) in pairs.Where(p => p.Value.Upgrade))
                    {
                        var source = unmatched.Single(o => o.Hash == pair.Original);
                        UpgradeImage(page, exported[hash].ToList(), source.Path, source.Format, ref markdown);
                    }
                }
                else paired.Clear();

                foreach (var (hash, format, path) in unmatched.Where(o => !paired.Contains(o.Hash)))
                {
                    try
                    {
                        var original = new Attachement(page)
                        {
                            Type = AttachementType.Image, OneNotePreferredFileName = $"original.{format}", ActualSourceFilePath = path
                        };
                        CopyVerified(original);
                        page.Attachements.Add(original);
                        page.RecoveredImages++;
                        if (format is "bin" or "emf" or "wmf" or "tiff")
                            page.Warn($"Recovered original may not render in Markdown: {format}.");
                        else if (OperatingSystem.IsWindows() && AppSettings.ValidateExportedImages &&
                            !ImageValidationHelper.TryValidate(GetAttachmentFilePath(original), out var reason, out var placeholder)
                            && !placeholder)
                            page.Warn($"Recovered original: {reason}");
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                    {
                        page.ImageRecoveryFailures++;
                        page.Warn($"Could not recover original image: {ex.Message}");
                    }
                }
            }
            finally
            {
                foreach (var (_, _, path) in unmatched)
                    TryDeleteExportArtifact(path, page);
            }

            // Never infer position or discard a different binary without a unique visual match.
            var explained = gap > 0 && gap == page.RecoveredImages && matched == page.ImageReferences &&
                page.ImageRecoveryFailures == 0 && page.Issues.Count == 0;
            foreach (var original in page.ImageAttachements.Where(a => a.PanDocFilePath == null))
            {
                var embed = !original.FriendlyFileName.EndsWith(".bin") && (explained || page.ImageReferences == 0);
                markdown += $"\n\n{(embed ? "!" : "")}[OneNote original]({GetAttachmentMdReference(original)})\n";
            }
            if (explained)
                page.Notice(AppendedOriginalsNotice(page.RecoveredImages));
            else if (gap > 0 || page.RecoveredImages > 0 || page.ImageRecoveryFailures > 0 ||
                page.ImageAttachements.Any(a => a.SuspectImage != null))
                page.Warn($"Image mismatch or invalid media: OneNote={images.Count}, exported references={page.ImageReferences}.");
        }

        internal static string AppendedOriginalsNotice(int count) =>
            $"Appended {count} unmatched original image(s); check placement against the PDF.";

        private bool VerifyImageOrder(Page page, string markdown, List<string> order,
            Dictionary<string, ImageValidationHelper.Pair> pairs, Dictionary<string, int> unmatched)
        {
            var byLink = page.ImageAttachements.DistinctBy(a => a.Id).ToDictionary(GetAttachmentMdReference, a => a.Sha256);
            var seen = new List<string>();
            RewriteImageSources(markdown, link =>
            {
                if (byLink.TryGetValue(link, out var hash)) seen.Add(pairs.GetValueOrDefault(hash)?.Original ?? hash);
                return link;
            });
            var paired = pairs.Values.Select(p => p.Original).ToHashSet();
            return seen.Count == page.ImageReferences && seen.SequenceEqual(order.Where(h => !unmatched.ContainsKey(h) || paired.Contains(h)));
        }

        private void UpgradeImage(Page page, List<Attachement> copies, string path, string format, ref string markdown)
        {
            var original = new Attachement(page)
            {
                Type = AttachementType.Image, OneNotePreferredFileName = Path.ChangeExtension(copies[0].FriendlyFileName, format),
                ActualSourceFilePath = path, PanDocFilePath = copies[0].PanDocFilePath,
                InlineReferences = copies.Sum(c => c.InlineReferences)
            };
            try
            {
                CopyVerified(original);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                page.ImageRecoveryFailures++;
                page.Warn($"Could not upgrade thumbnail: {ex.Message}");
                return;
            }
            var links = copies.Select(GetAttachmentMdReference).ToHashSet();
            markdown = RewriteImageSources(markdown, link => links.Contains(link) ? GetAttachmentMdReference(original) : link);
            page.Attachements.Add(original);
            foreach (var copy in copies)
            {
                page.Attachements.Remove(copy);
                if (!copy.Shared) TryDeleteExportArtifact(GetAttachmentFilePath(copy), page);
            }
            page.Notice($"Restored original resolution: {original.FriendlyFileName}");
        }

        /// <summary>
        /// Replace PanDoc IMG HTML tag by markdown reference and copy image file into notebook export directory
        /// </summary>
        /// <param name="page">Section page</param>
        /// <param name="mdFileContent">Content of the MD file</param>
        /// <param name="resourceFolderPath">The path to the notebook folder where store attachments</param>
        public bool ExtractImagesToResourceFolder(Page page, ref string mdFileContent, bool markMissing = false)
        {
            var allImagesExported = true;
            var copied = new Dictionary<string, Attachement>(StringComparer.OrdinalIgnoreCase);

            Attachement exportImage(string sourceReference)
            {
                if (IsExternalImageReference(sourceReference))
                    return null;

                string sourcePath;
                try
                {
                    sourcePath = ResolvePandocImagePath(page, sourceReference);
                }
                catch (ArgumentException ex)
                {
                    LogImageExportWarning(page, sourceReference, ex.Message);
                    allImagesExported = false;
                    return null;
                }
                catch (NotSupportedException ex)
                {
                    LogImageExportWarning(page, sourceReference, ex.Message);
                    allImagesExported = false;
                    return null;
                }
                catch (UriFormatException ex)
                {
                    LogImageExportWarning(page, sourceReference, ex.Message);
                    allImagesExported = false;
                    return null;
                }
                catch (InvalidDataException ex)
                {
                    LogImageExportWarning(page, sourceReference, ex.Message);
                    allImagesExported = false;
                    return null;
                }

                if (copied.TryGetValue(sourcePath, out var previous))
                {
                    previous.InlineReferences++;
                    page.ImageReferences++;
                    return previous;
                }

                if (!File.Exists(sourcePath))
                {
                    LogImageExportWarning(page, sourceReference, "Pandoc did not create the referenced media file.");
                    allImagesExported = false;
                    return null;
                }

                if (new FileInfo(sourcePath).Length == 0)
                {
                    LogImageExportWarning(page, sourceReference, "Pandoc created an empty media file.");
                    allImagesExported = false;
                    return null;
                }

                string suspect = null;
                var thumbnailSize = false;
                if (AppSettings.ValidateExportedImages
                    && !ImageValidationHelper.TryValidate(sourcePath, out var validationError, out var possiblePlaceholder, out thumbnailSize))
                {
                    if (possiblePlaceholder && markMissing)
                        suspect = $"Image '{sourceReference}': {validationError}";
                    else
                    {
                        LogImageExportWarning(page, sourceReference, validationError);
                        allImagesExported = false;
                    }
                }
                if (Path.GetExtension(sourcePath).ToLowerInvariant() is ".emf" or ".wmf" or ".tif" or ".tiff")
                {
                    page.Warn($"Image format may not render in Markdown: {Path.GetFileName(sourcePath)}");
                    allImagesExported = false;
                }

                var imgAttach = new Attachement(page)
                {
                    Type = AttachementType.Image,
                    ActualSourceFilePath = sourcePath,
                    OriginalUserFilePath = sourcePath,
                    InlineReferences = 1,
                    SuspectImage = suspect,
                    ThumbnailSize = thumbnailSize,
                    PanDocFilePath = sourceReference
                };
                try
                {
                    CopyVerified(imgAttach);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    LogImageExportWarning(page, sourceReference, ex.Message);
                    allImagesExported = false;
                    return null;
                }
                copied.Add(sourcePath, imgAttach);
                page.Attachements.Add(imgAttach);
                page.ImageReferences++;
                return imgAttach;
            }

            mdFileContent = ConverterService.OutsideCode(mdFileContent, htmlContent => ImageMarkup.Replace(htmlContent, match =>
            {
                if (EscapedImage(htmlContent, match.Index)) return match.Value;
                if (match.Value.StartsWith('!'))
                {
                    var source = GetFirstSuccessfulGroup(match, "angle", "plain").Value;
                    var attachment = exportImage(source);
                    if (attachment == null)
                        return markMissing && !IsExternalImageReference(source) ? "[Missing image]" : match.Value;
                    return $"![{match.Groups["alt"].Value}]({FormatMarkdownImageDestination(GetAttachmentMdReference(attachment))})";
                }
                var sourceMatch = FindImageAttribute(match.Value, "src");
                if (!sourceMatch.Success)
                {
                    LogImageExportWarning(page, match.Value, "The HTML image tag has no readable src attribute.");
                    allImagesExported = false;
                    return match.Value;
                }

                var sourceGroup = GetFirstSuccessfulGroup(sourceMatch, "double", "single", "unquoted");
                var imageAttachment = exportImage(sourceGroup.Value);
                if (imageAttachment == null)
                    return markMissing && !IsExternalImageReference(sourceGroup.Value) ? "[Missing image]" : match.Value;

                var keepHtml = !AppSettings.PostProcessingMdImgRef
                    || IsInsideHtmlElement(htmlContent, match.Index, "table")
                    || IsInsideHtmlElement(htmlContent, match.Index, "td")
                    || IsInsideHtmlElement(htmlContent, match.Index, "th");
                var attachmentReference = GetAttachmentMdReference(imageAttachment);

                if (keepHtml)
                {
                    return match.Value.Remove(sourceMatch.Index, sourceMatch.Length)
                        .Insert(sourceMatch.Index, $"src=\"{WebUtility.HtmlEncode(attachmentReference)}\"");
                }

                return MarkdownFromImageTag(match.Value, imageAttachment.FriendlyFileName, attachmentReference);
            }));
            return allImagesExported;
        }

        private static string MarkdownFromImageTag(string tag, string name, string reference)
        {
            var altMatch = FindImageAttribute(tag, "alt");
            var alt = altMatch.Success
                ? WebUtility.HtmlDecode(GetFirstSuccessfulGroup(altMatch, "double", "single", "unquoted").Value)
                : Path.GetFileNameWithoutExtension(name);
            return $"![{EscapeLabel(alt).Replace("`", "&#96;")}]({FormatMarkdownImageDestination(reference)})";
        }

        private static Group GetFirstSuccessfulGroup(Match match, params string[] groupNames)
        {
            foreach (var groupName in groupNames)
            {
                if (match.Groups[groupName].Success)
                    return match.Groups[groupName];
            }

            throw new InvalidDataException("No matching image source group was found.");
        }

        internal static bool IsExternalImageReference(string sourceReference)
        {
            var source = WebUtility.HtmlDecode(sourceReference).Trim();
            return source.StartsWith("data:", StringComparison.OrdinalIgnoreCase)
                || source.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                || source.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                || source.StartsWith(":/", StringComparison.Ordinal);
        }

        private static string ResolvePandocImagePath(Page page, string sourceReference)
        {
            var source = Uri.UnescapeDataString(WebUtility.HtmlDecode(sourceReference).Trim());
            var pandocRoot = Path.GetFullPath(Path.Combine(GetTmpFolder(page), "pandoc"));

            if (!Path.IsPathRooted(source)
                && Uri.TryCreate(source, UriKind.Absolute, out var sourceUri)
                && sourceUri.IsFile)
            {
                source = sourceUri.LocalPath;
            }

            var candidatePath = Path.IsPathRooted(source)
                ? source
                : Path.Combine(pandocRoot, source);
            var resolvedPath = Path.GetFullPath(candidatePath);
            var relativePath = Path.GetRelativePath(pandocRoot, resolvedPath);

            if (Path.IsPathRooted(relativePath)
                || relativePath.Equals("..", StringComparison.Ordinal)
                || relativePath.StartsWith($"..{Path.DirectorySeparatorChar}", StringComparison.Ordinal))
            {
                throw new InvalidDataException("The image path is outside the Pandoc extraction directory.");
            }

            return resolvedPath;
        }

        internal void CleanupFailedPageArtifacts(Page page)
        {
            TryDeleteExportArtifact(GetPageMdFilePath(page), page);

            foreach (var attachment in page.Attachements)
            {
                if (attachment.Shared) continue;
                TryDeleteExportArtifact(GetAttachmentFilePath(attachment), page);
                CleanupExportPageAttachmentArtifacts(page, attachment);
            }
        }

        protected virtual void CleanupExportPageAttachmentArtifacts(Page page, Attachement attachment)
        {
        }

        protected static void TryDeleteExportArtifact(string filePath, Page page)
        {
            try
            {
                if (File.Exists(filePath))
                    File.Delete(filePath);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Log.Warning(
                    ex,
                    "Page '{PagePath}': unable to clean up failed export artifact '{ArtifactPath}'.",
                    page.GetPageFileRelativePath(AppSettings.MdMaxFileLength),
                    filePath);
            }
        }

        private static bool IsInsideHtmlElement(string content, int index, string elementName)
        {
            var openTagIndex = content.LastIndexOf($"<{elementName}", index, StringComparison.OrdinalIgnoreCase);
            var closeTagIndex = content.LastIndexOf($"</{elementName}", index, StringComparison.OrdinalIgnoreCase);
            return openTagIndex > closeTagIndex;
        }

        private static string FormatMarkdownImageDestination(string attachmentReference)
        {
            return attachmentReference.IndexOfAny([' ', '(', ')']) >= 0
                ? $"<{attachmentReference}>"
                : attachmentReference;
        }

        private static void LogImageExportWarning(Page page, string sourceReference, string reason)
        {
            page.Warn($"Image '{sourceReference}': {reason}");
        }

        private static IEnumerable<XElement> AttachmentElements(XElement content)
        {
            var ns = content.Name.Namespace;
            return content.Descendants().Where(e => e.Name == ns + "InsertedFile" || e.Name == ns + "MediaFile");
        }

        private static XElement RefreshAttachmentContent(Page page, XElement original)
        {
            try
            {
                OneNoteApp.Instance.GetPageContent(page.OneNoteId, out var xml, PageInfo.piBinaryDataFileType);
                var current = XElement.Parse(xml);
                var modified = (string)original.Attribute("lastModifiedTime");
                if (current.Name != original.Name || (string)original.Attribute("ID") != page.OneNoteId ||
                    (string)current.Attribute("ID") != page.OneNoteId || string.IsNullOrWhiteSpace(modified) ||
                    (string)current.Attribute("lastModifiedTime") != modified)
                    throw new InvalidDataException("Cannot verify the same OneNote page revision.");

                if (!AttachmentElements(current).Any()) return original;
                var image = original.Name.Namespace + "Image";
                if (current.Descendants(image).Count() < original.Descendants(image).Count())
                    throw new InvalidDataException("OneNote returned fewer images on the second read.");
                PreserveSources(page, xml, xmlOnly: true);
                page.Notice("OneNote returned attachment metadata on the second read after Word conversion.");
                return current;
            }
            catch (Exception ex) when (ex is COMException or System.Xml.XmlException or InvalidDataException)
            {
                page.Warn($"Could not refresh OneNote attachments: {ex.Message}");
                return original;
            }
        }

        internal static void ProcessPageAttachments(XNamespace ns, Page page, XElement xmlPageContent)
        {
            page.ExpectedFiles = 0;
            foreach (var xmlAttachment in AttachmentElements(xmlPageContent))
            {
                page.ExpectedFiles++;
                var fileAttachment = new Attachement(page)
                {
                    ActualSourceFilePath = xmlAttachment.Attribute("pathCache")?.Value,
                    OriginalUserFilePath = xmlAttachment.Attribute("pathSource")?.Value,
                    OneNotePreferredFileName = xmlAttachment.Attribute("preferredName")?.Value,
                    Type = AttachementType.File
                };

                if (string.IsNullOrWhiteSpace(fileAttachment.FriendlyFileName))
                    fileAttachment.OneNotePreferredFileName = xmlAttachment.Attribute("fileName")?.Value ?? "attachment.bin";
                if (!File.Exists(fileAttachment.ActualSourceFilePath) &&
                    (xmlAttachment.Element(ns + "Data") != null || xmlAttachment.Element(ns + "CallbackID") != null))
                {
                    try
                    {
                        fileAttachment.ActualSourceFilePath = Path.Combine(GetTmpFolder(page), fileAttachment.Id + ".bin");
                        File.WriteAllBytes(fileAttachment.ActualSourceFilePath, ReadBinary(page, xmlAttachment));
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or COMException or FormatException or InvalidDataException)
                    {
                        page.Warn($"Cannot recover {fileAttachment.FriendlyFileName}: {ex.Message}");
                        continue;
                    }
                }
                if (string.IsNullOrWhiteSpace(fileAttachment.ActualSourceFilePath))
                    page.Warn($"Missing cache path for {fileAttachment.FriendlyFileName}");
                else page.Attachements.Add(fileAttachment);
            }
        }
    }
}
