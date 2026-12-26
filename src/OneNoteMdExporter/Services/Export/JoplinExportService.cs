using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    /// <summary>
    /// Joplin exporter service
    /// </summary>
    public class JoplinExportService : ExportServiceBase
    {
        private const string JoplinResourceFolderName = "resources";

        protected override string ExportFormatCode { get; } = "joplin-raw-dir";

        internal static string GetNoteBookFolderRoot(Node node)
            => node.GetNotebook().ExportFolder;

        protected override string GetResourceFolderPath(Page node)
            => Path.Combine(GetNoteBookFolderRoot(node), JoplinResourceFolderName);

        protected override string GetPageMdFilePath(Page page)
            => Path.Combine(GetNoteBookFolderRoot(page), page.Id + ".md");


        /// <summary>
        /// Location in the export folder of the original attachment file
        /// </summary>
        /// <param name="page"></param>
        /// <param name="attachId">Id of the attachment</param>
        /// <param name="oneNoteFilePath">Original file path of the file in OneNote</param>
        /// <returns></returns>
        protected override string GetAttachmentFilePath(Attachement attachment)
            => Path.Combine(
                GetResourceFolderPath(attachment.ParentPage),
                attachment.Id + (string.IsNullOrEmpty(Path.GetExtension(attachment.FriendlyFileName))
                    ? ".bin" : Path.GetExtension(attachment.FriendlyFileName).ToLowerInvariant()));

        protected override string GetAttachmentMdReference(Attachement attachment)
            => $":/{attachment.Id}";

        /// <summary>
        /// Path of the joplin md file created in the export folder
        /// </summary>
        /// <param name="page"></param>
        /// <param name="attachId"></param>
        /// <returns></returns>
        private static string GetJoplinAttachmentMdFilePath(Page page, string attachId)
            => Path.Combine(GetNoteBookFolderRoot(page), attachId + ".md");

        private static string GetSectionMdFilePath(Node section)
            => Path.Combine(GetNoteBookFolderRoot(section), $"{section.Id}.md");

        internal override void PrepareStructure(Notebook notebook, List<Section> sections, List<Page> pages)
        {
            Directory.CreateDirectory(Path.Combine(notebook.ExportFolder, JoplinResourceFolderName));
            var folders = new HashSet<Node> { notebook };
            foreach (var section in sections)
                for (Node node = section; node != null && folders.Add(node); node = node.Parent) { }
            foreach (var folder in folders) WriteSectionNodeMdFile(folder);
            if (AppSettings.ProcessingOfPageHierarchy == PageHierarchyEnum.HierarchyAsFolderTree)
            {
                var required = new HashSet<Page>();
                foreach (var page in pages)
                    for (var parent = page.ParentPage; parent != null; parent = parent.ParentPage)
                        required.Add(parent);
                foreach (var parent in required.OrderBy(p => p.PageLevel))
                    MovePageHierarchyInADedicatedNotebook(parent);
            }
        }

        internal override void FinalizeNotebook(Notebook notebook, NotebookExportResult result)
        {
            var tags = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var page in result.Pages)
            {
                if (page.Tags.Length == 0 || !File.Exists(Path.Combine(notebook.ExportFolder, page.Path))) continue;
                var timestamps = $"created_time: {FormatJoplinDate(page.Created)}\nupdated_time: {FormatJoplinDate(page.Updated)}";
                foreach (var tag in page.Tags)
                {
                    var title = SanitizeJoplinTitle(tag).Trim();
                    if (!tags.TryGetValue(title, out var tagId))
                    {
                        tagId = Guid.NewGuid().ToString("N");
                        tags.Add(title, tagId);
                        File.WriteAllText(Path.Combine(notebook.ExportFolder, tagId + ".md"),
                            $"{title}\n\nid: {tagId}\n{timestamps}\ntype_: 5");
                    }
                    var id = Guid.NewGuid().ToString("N");
                    File.WriteAllText(Path.Combine(notebook.ExportFolder, id + ".md"),
                        $"id: {id}\nnote_id: {page.Id}\ntag_id: {tagId}\n{timestamps}\ntype_: 6");
                }
            }
            JoplinRawValidator.Validate(notebook.ExportFolder, result);
        }

        /// <summary>
        /// Create the joplin md file of the notebook, section group or section
        /// </summary>
        /// <param name="section"></param>
        /// <param name="pageNameFilter"></param>
        private static void WriteSectionNodeMdFile(Node section)
        {
            // Write Joplin Section Md File (metadata header + empty content)
            var sectionMd = string.Empty;
            InsertJoplinNodeMetadataFooter(section, ref sectionMd);

            File.WriteAllText(GetSectionMdFilePath(section), sectionMd);
        }


        private static void MovePageHierarchyInADedicatedNotebook(Page page)
        {
            if (page.ChildPages.Any())
            {
                // Page has subpage attached to it => Create a new section and attach the page to it

                var pageSection = new Section(page.Parent)
                {
                    Title = page.Title,
                    CreationDate = page.CreationDate,
                    LastModificationDate = page.LastModificationDate,
                    IsSectionGroup = false
                };

                foreach (var subpage in page.ChildPages)
                {
                    subpage.ReplaceParent(pageSection);
                }

                page.ReplaceParent(pageSection);

                WriteSectionNodeMdFile(pageSection);
            }
        }

        internal static string GetJoplinAttachmentMetadata(Attachement attach, string exportFilePath)
        {
            var sb = new StringBuilder();
            sb.Append($"{SanitizeJoplinTitle(attach.FriendlyFileName)}\n");

            var data = new Dictionary<string, string>
            {
                ["id"] = attach.Id,
                ["mime"] = MimeTypes.GetMimeType(exportFilePath),
                ["filename"] = "",
                ["created_time"] = FormatJoplinDate(attach.ParentPage.CreationDate),
                ["updated_time"] = FormatJoplinDate(attach.ParentPage.LastModificationDate),
                ["user_created_time"] = FormatJoplinDate(attach.ParentPage.CreationDate),
                ["user_updated_time"] = FormatJoplinDate(attach.ParentPage.LastModificationDate),
                ["file_extension"] = Path.GetExtension(exportFilePath).Replace(".", ""),
                ["encryption_cipher_text"] = "",
                ["encryption_applied"] = "0",
                ["encryption_blob_encrypted"] = "0",
                ["size"] = new FileInfo(exportFilePath).Length.ToString(),
                ["share_id"] = "",
                ["is_shared"] = "0",
                ["master_key_id"] = "",
                ["user_data"] = "",
                ["blob_updated_time"] = ToUnixTimeMilliseconds(attach.ParentPage.LastModificationDate).ToString(),
                ["is_locked"] = "0",
                ["type_"] = "4"
            };

            foreach (var metadata in data)
            {
                sb.Append($"\n{metadata.Key}: {metadata.Value}");
            }

            return sb.ToString();
        }

        private static string SanitizeJoplinTitle(string title)
            => (title ?? "Resource").Replace('\r', ' ').Replace('\n', ' ');

        private static string FormatJoplinDate(DateTime value)
            => value.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.fff'Z'", CultureInfo.InvariantCulture);

        private static long ToUnixTimeMilliseconds(DateTime value)
            => new DateTimeOffset(value.ToUniversalTime()).ToUnixTimeMilliseconds();

        private static void InsertJoplinNodeMetadataFooter(Node node, ref string mdFileContent)
        {
            var sb = new StringBuilder();

            if (node is Page page && AppSettings.ProcessingOfPageHierarchy == PageHierarchyEnum.HierarchyAsPageTitlePrefix)
            {
                sb.Append($"{SanitizeJoplinTitle(page.TitleWithPageLevelTabulation)}\n\n");
            }
            else
            {
                sb.Append($"{SanitizeJoplinTitle(node.Title)}\n\n");
            }

            sb.Append($"{mdFileContent}\n");

            var data = new Dictionary<string, string>
            {
                ["id"] = node.Id,
                ["parent_id"] = node.Parent?.Id ?? "",
                ["is_shared"] = "0",
                ["share_id"] = "",
                ["encryption_applied"] = "0",
                ["encryption_cipher_text"] = "",
                ["master_key_id"] = "",
                ["user_data"] = "",
                ["deleted_time"] = "0",
                ["updated_time"] = FormatJoplinDate(node.LastModificationDate),
                ["user_updated_time"] = FormatJoplinDate(node.LastModificationDate),
                ["created_time"] = FormatJoplinDate(node.CreationDate),
                ["user_created_time"] = FormatJoplinDate(node.CreationDate)
            };


            if (node is Page page2)
            {
                data["is_conflict"] = "0";
                data["latitude"] = "0.00000000";
                data["longitude"] = "0.00000000";
                data["altitude"] = "0.0000";
                data["author"] = SanitizeJoplinTitle(page2.Author ?? "");
                data["source_url"] = "";
                data["is_todo"] = "0";
                data["todo_due"] = "0";
                data["todo_completed"] = "0";
                data["source"] = "onenote";
                data["source_application"] = "OneNoteMdExporter";
                data["application_data"] = "";
                data["order"] = ((int.MaxValue - (long)page2.PageSectionOrder) * 1000).ToString(CultureInfo.InvariantCulture);
                data["markup_language"] = "1";
                data["conflict_original_id"] = "";
                data["is_locked"] = "0";
                data["extracted_resource_ids"] = "";
                data["type_"] = "1";
            }
            else
            {
                data["icon"] = "";
                data["type_"] = "2";
            }

            foreach (var metadata in data)
            {
                sb.Append($"\n{metadata.Key}: {metadata.Value}");
            }

            mdFileContent = sb.ToString();
        }

        /// <summary>
        /// Write the content of the page markdown in the joplin md file
        /// </summary>
        /// <param name="page"></param>
        /// <param name="pageMd"></param>
        protected override void WritePageMdFile(Page page, string pageMd)
        {
            // Append the Joplin metadata footer to page md
            InsertJoplinNodeMetadataFooter(page, ref pageMd);

            // Write joplin md file of the page
            File.WriteAllText(GetPageMdFilePath(page), pageMd);
        }

        protected override void FinalizeExportPageAttachments(Page page, Attachement attachment)
        {
            // Create joplin md file for the attachment
            var exportFilePath = GetAttachmentFilePath(attachment);
            File.WriteAllText(
                GetJoplinAttachmentMdFilePath(page, attachment.Id),
                GetJoplinAttachmentMetadata(attachment, exportFilePath));
        }

        protected override void CleanupExportPageAttachmentArtifacts(Page page, Attachement attachment)
        {
            TryDeleteExportArtifact(GetJoplinAttachmentMdFilePath(page, attachment.Id), page);
        }

        protected override void PrepareFolders(Page page)
        {
            return; // nothing to prepare
        }

        protected override string FinalizePageMdPostProcessing(Page page, string md)
        {
            return md;
        }


        protected override string GetPageLinkTarget(Page source, Page target) => $":/{target.Id}";
    }
}
