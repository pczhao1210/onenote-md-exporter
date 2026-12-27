using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using YamlDotNet.Serialization;
using YamlDotNet.Serialization.Converters;
using YamlDotNet.Serialization.NamingConventions;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    /// <summary>
    /// Markdown exporter Service
    /// </summary>
    public class MdExportService(bool portable = false) : ExportServiceBase
    {
        protected override string ExportFormatCode => portable ? "markdown" : "md";
        protected override bool UseHtmlStyling => !portable && base.UseHtmlStyling;
        private readonly ISerializer serializer = new SerializerBuilder()
            .WithNamingConvention(CamelCaseNamingConvention.Instance)
            .WithTypeConverter(new DateTimeConverter(formats: AppSettings.FrontMatterDateFormat, kind: DateTimeKind.Local))
            .Build();

        protected override string GetResourceFolderPath(Page page)
        {
            if (AppSettings.ResourceFolderLocation == ResourceFolderLocationEnum.RootFolder)
                return Path.Combine(page.GetNotebook().ExportFolder, AppSettings.ResourceFolderName);
            else
                return Path.Combine(Path.GetDirectoryName(GetPageMdFilePath(page)), AppSettings.ResourceFolderName);
        }

        protected override string GetPageMdFilePath(Page page)
        {
            if (page.OverridePageFilePath == null)
            {
                var defaultPath = Path.Combine(page.GetNotebook().ExportFolder, page.GetPageFileRelativePath(AppSettings.MdMaxFileLength) + ".md");

                if (AppSettings.ProcessingOfPageHierarchy == PageHierarchyEnum.HierarchyAsFolderTree)
                {
                    if (page.ParentPage != null)
                        return Path.Combine(Path.ChangeExtension(GetPageMdFilePath(page.ParentPage), null), page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength) + ".md");
                    else
                        return defaultPath;
                }
                else if (AppSettings.ProcessingOfPageHierarchy == PageHierarchyEnum.HierarchyAsPageTitlePrefix)
                {
                    if (page.ParentPage != null)
                        return String.Concat(Path.ChangeExtension(GetPageMdFilePath(page.ParentPage), null), AppSettings.PageHierarchyFileNamePrefixSeparator, page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength) + ".md");
                    else
                        return defaultPath;
                }
                else
                    return defaultPath;
            }
            else
            {
                return page.OverridePageFilePath;
            }
        }

        protected override string GetAttachmentFilePath(Attachement attachment)
        {
            if (attachment.OverrideExportFilePath == null)
                return Path.Combine(GetResourceFolderPath(attachment.ParentPage), attachment.Id + Path.GetExtension(attachment.FriendlyFileName));
            else
                return attachment.OverrideExportFilePath;
        }

        /// <summary>
        /// Get relative path from Image's folder to attachment folder
        /// </summary>
        /// <param name="attachment"></param>
        /// <returns></returns>
        protected override string GetAttachmentMdReference(Attachement attachment)
            => EncodePath(Path.GetRelativePath(Path.GetDirectoryName(GetPageMdFilePath(attachment.ParentPage)), GetAttachmentFilePath(attachment)));

        internal override void PrepareStructure(Notebook notebook, List<Section> sections, List<Page> pages)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var nextSuffix = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var page in sections.SelectMany(section => section.Childs.OfType<Page>()))
            {
                var path = GetPageMdFilePath(page);
                var unique = path;
                var suffix = nextSuffix.GetValueOrDefault(path, 1);
                while (!used.Add(unique))
                    unique = $"{Path.ChangeExtension(path, null)}-{suffix++}.md";
                nextSuffix[path] = suffix;
                page.OverridePageFilePath = unique;
            }
        }

        protected override void WritePageMdFile(Page page, string pageMd)
        {
            File.WriteAllText(GetPageMdFilePath(page), pageMd);
        }

        protected override void FinalizeExportPageAttachments(Page page, Attachement attachment)
        {
            return; // No markdown file generated for attachments
        }

        protected override void PrepareFolders(Page page)
        {
            var pageDirectory = Path.GetDirectoryName(GetPageMdFilePath(page));

            if (!Directory.Exists(pageDirectory))
                Directory.CreateDirectory(pageDirectory);
        }

        protected override string FinalizePageMdPostProcessing(Page page, string md)
        {
            // Vault readers may not resolve relative URLs embedded in raw HTML tables.
            if (!portable && md.Contains("<table", StringComparison.OrdinalIgnoreCase))
            {
                var tableLinks = page.ImageAttachements.Select(GetAttachmentMdReference)
                    .Distinct().Where(path => md.Contains($"src=\"{path}\""))
                    .Select((path, index) => $"[Table image {index + 1}]({path})").ToList();
                if (tableLinks.Count != 0) md += "\n\n" + string.Join(" · ", tableLinks) + "\n";
            }
            return AppSettings.AddFrontMatterHeader ? AddFrontMatterHeader(page, md) : md;
        }

        protected override string GetPageWikilink(Page source, Page target, string linkText)
        {
            var relative = Path.GetRelativePath(source.GetNotebook().ExportFolder, GetPageMdFilePath(target));
            if (!portable && AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.ConvertToWikilink
                && relative.IndexOfAny(['#', '^', '[', ']', '%']) < 0 && linkText.IndexOfAny(['|', '[', ']']) < 0)
            {
                var normalizedPath = Path.ChangeExtension(relative, null).Replace('\\', '/');
                return normalizedPath == linkText ?
                    $"[[{normalizedPath}]]" :
                    $"[[{normalizedPath}|{linkText}]]";
            }
            return base.GetPageWikilink(source, target, linkText);
        }

        protected override string GetPageLinkTarget(Page source, Page target)
            => EncodePath(Path.GetRelativePath(Path.GetDirectoryName(GetPageMdFilePath(source)), GetPageMdFilePath(target)));

        internal static string EncodePath(string path)
            => string.Join("/", path.Replace('\\', '/').Split('/').Select(Uri.EscapeDataString));

        private string AddFrontMatterHeader(Page page, string pageMd)
        {
            var headerModel = new FrontMatterHeader
            {
                Title = page.Title,
                Author = page.Author,
                Tags = page.Tags,
                Created = page.CreationDate,
                Updated = page.LastModificationDate
            };

            var headerYaml = serializer.Serialize(headerModel);

            return "---\n" + headerYaml + "---\n\n" + pageMd;
        }

        private class FrontMatterHeader
        {
            public string Title { get; set; }
            public string Author { get; set; }
            public string[] Tags { get; set; }
            public DateTime Updated { get; set; }
            public DateTime Created { get; set; }
        }
    }

}
