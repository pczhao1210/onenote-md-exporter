using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using alxnbl.OneNoteMdExporter.Services.Export;
using NUnit.Framework;
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;

namespace alxnbl.OneNoteMdExporter.IntTests
{
    public class ImageAndJoplinResourceTests
    {
        private string testRoot;
        private Notebook notebook;
        private Page page;

        [SetUp]
        public void Setup()
        {
            AppSettings.MdMaxFileLength = 50;
            AppSettings.ResourceFolderName = "_resources";
            AppSettings.ValidateExportedImages = true;
            testRoot = Path.Combine(Path.GetTempPath(), $"OneNoteMdExporterTests-{Guid.NewGuid():N}");
            notebook = new Notebook
            {
                Title = Path.GetFileName(testRoot),
                ExportFolder = testRoot
            };
            var section = new Section(notebook) { Title = "Section" };
            notebook.Childs.Add(section);
            page = new Page(section)
            {
                Title = "Page",
                CreationDate = new DateTime(2024, 1, 2, 3, 4, 5, DateTimeKind.Utc),
                LastModificationDate = new DateTime(2024, 2, 3, 4, 5, 6, DateTimeKind.Utc)
            };
            section.Childs.Add(page);
        }

        [TearDown]
        public void TearDown()
        {
            if (Directory.Exists(testRoot))
                Directory.Delete(testRoot, true);

            var exporterTempRoot = Path.Combine(Path.GetTempPath(), notebook.Title);
            if (Directory.Exists(exporterTempRoot))
                Directory.Delete(exporterTempRoot, true);
        }

        [Test]
        public void ExtractImagesToResourceFolder_HandlesMarkdownAndHtmlImages()
        {
            var pandocMediaFolder = Path.Combine(Path.GetTempPath(), notebook.Title, "pandoc", "media");
            Directory.CreateDirectory(pandocMediaFolder);
            CreateTestImage(Path.Combine(pandocMediaFolder, "markdown.png"), Color.Blue);
            CreateTestImage(Path.Combine(pandocMediaFolder, "html.jpg"), Color.Green);

            var markdown = "![Markdown image](media/markdown.png)\n<img alt='HTML image' src='media/html.jpg'>";
            var service = new MdExportService();

            var success = service.ExtractImagesToResourceFolder(page, ref markdown);

            Assert.That(success, Is.True);
            Assert.That(markdown, Does.Not.Contain("media/markdown.png"));
            Assert.That(markdown, Does.Not.Contain("media/html.jpg"));
            Assert.That(page.ImageAttachements, Has.Count.EqualTo(2));
            Assert.That(
                page.ImageAttachements.Select(a => Path.Combine(testRoot, "_resources", a.Id + Path.GetExtension(a.FriendlyFileName))),
                Has.All.Matches<string>(File.Exists));
        }

        [Test]
        public void ExtractImagesToResourceFolder_LeavesMissingReferenceAndReportsFailure()
        {
            var markdown = "![Missing](media/missing.png)";
            var service = new MdExportService();

            var success = service.ExtractImagesToResourceFolder(page, ref markdown);

            Assert.That(success, Is.False);
            Assert.That(markdown, Is.EqualTo("![Missing](media/missing.png)"));
            Assert.That(page.ImageAttachements, Is.Empty);
        }

        [Test]
        public void ExtractImagesToResourceFolder_DoesNotReadOrDeleteOutsidePandocFolder()
        {
            Directory.CreateDirectory(testRoot);
            var outsidePath = Path.Combine(testRoot, "outside.png");
            CreateTestImage(outsidePath, Color.Red);
            var markdown = $"![Outside](<{outsidePath}>)";
            var service = new MdExportService();

            var success = service.ExtractImagesToResourceFolder(page, ref markdown);

            Assert.That(success, Is.False);
            Assert.That(File.Exists(outsidePath), Is.True);
            Assert.That(page.ImageAttachements, Is.Empty);
        }

        [Test]
        public void ImageValidation_ReportsBlankRasterImage()
        {
            Directory.CreateDirectory(testRoot);
            var imagePath = Path.Combine(testRoot, "blank.png");
            CreateTestImage(imagePath, Color.White);

            var valid = ImageValidationHelper.TryValidate(imagePath, out var error);

            Assert.That(valid, Is.False);
            Assert.That(error, Does.Contain("blank"));
        }

        [Test]
        public void AttachmentReferences_HandleMultiplePlaceholdersOnOneLine()
        {
            var first = new Attachement(page) { OneNotePreferredFileName = "first.txt" };
            var second = new Attachement(page) { OneNotePreferredFileName = "second.txt" };
            var markdown = @"\<\<first.txt\>\> and \<\<second.txt\>\>";

            ExportServiceBase.InsertPageMdAttachmentReference(ref markdown, first, attachment => $":/{attachment.Id}");
            ExportServiceBase.InsertPageMdAttachmentReference(ref markdown, second, attachment => $":/{attachment.Id}");

            Assert.That(markdown, Is.EqualTo($"[first.txt](:/{first.Id}) and [second.txt](:/{second.Id})"));
        }

        [Test]
        public void AttachmentReferences_MapDuplicateNamesInOccurrenceOrder()
        {
            var first = new Attachement(page) { OneNotePreferredFileName = "file.txt" };
            var second = new Attachement(page) { OneNotePreferredFileName = "file.txt" };
            var markdown = @"\<\<file.txt\>\> and \<\<file.txt\>\>";

            ExportServiceBase.InsertPageMdAttachmentReference(ref markdown, first, attachment => $":/{attachment.Id}");
            ExportServiceBase.InsertPageMdAttachmentReference(ref markdown, second, attachment => $":/{attachment.Id}");

            Assert.That(markdown, Is.EqualTo($"[file.txt](:/{first.Id}) and [file.txt](:/{second.Id})"));
        }

        [Test]
        public void SectionPathUniqueness_DisambiguatesSanitizedNames()
        {
            AppSettings.MdMaxFileLength = 5;
            var first = new Section(notebook) { Title = "abcd ef" };
            var second = new Section(notebook) { Title = "abcd" };
            notebook.Childs.Add(first);
            notebook.Childs.Add(second);

            ExportServiceBase.EnsureSectionPathUniqueness(notebook);

            Assert.That(first.GetPath(AppSettings.MdMaxFileLength), Is.Not.EqualTo(second.GetPath(AppSettings.MdMaxFileLength)));
            Assert.That(Path.GetFileName(first.GetPath(AppSettings.MdMaxFileLength)), Does.Not.EndWith(" "));
        }

        [Test]
        public void CleanupFailedPageArtifacts_RemovesPartialPageAndResources()
        {
            var service = new TestExportService(testRoot);
            var attachment = new Attachement(page)
            {
                OneNotePreferredFileName = "file.bin",
                ActualSourceFilePath = Path.Combine(testRoot, "source.bin")
            };
            page.Attachements.Add(attachment);
            Directory.CreateDirectory(testRoot);
            Directory.CreateDirectory(Path.GetDirectoryName(service.AttachmentPath(attachment)));
            File.WriteAllText(service.PagePath(page), "partial page");
            File.WriteAllText(service.AttachmentPath(attachment), "partial resource");
            File.WriteAllText(service.MetadataPath(attachment), "partial metadata");

            service.CleanupFailedPageArtifacts(page);

            Assert.That(File.Exists(service.PagePath(page)), Is.False);
            Assert.That(File.Exists(service.AttachmentPath(attachment)), Is.False);
            Assert.That(File.Exists(service.MetadataPath(attachment)), Is.False);
        }

        [Test]
        public void GetJoplinAttachmentMetadata_IncludesBlobTimestampAndMatchingFileData()
        {
            var resourcePath = Path.Combine(testRoot, "resource.png");
            Directory.CreateDirectory(testRoot);
            File.WriteAllBytes(resourcePath, [1, 2, 3, 4]);
            var attachment = new Attachement(page)
            {
                Type = AttachementType.Image,
                OriginalUserFilePath = resourcePath,
                ActualSourceFilePath = resourcePath
            };

            var metadata = JoplinExportService.GetJoplinAttachmentMetadata(attachment, resourcePath);

            Assert.That(metadata, Does.StartWith("resource.png\n\n"));
            Assert.That(metadata, Does.Contain($"\nid: {attachment.Id}\n"));
            Assert.That(metadata, Does.Contain("\nmime: image/png\n"));
            Assert.That(metadata, Does.Contain("\nfile_extension: png\n"));
            Assert.That(metadata, Does.Contain("\nsize: 4\n"));
            Assert.That(metadata, Does.Contain("\nblob_updated_time: 1706933106000\n"));
            Assert.That(metadata, Does.EndWith("\ntype_: 4"));
        }

        [Test]
        public void JoplinRawRoot_IsTheReportedExportFolder()
        {
            Assert.That(JoplinExportService.GetNoteBookFolderRoot(page), Is.EqualTo(testRoot));
        }

        private static void CreateTestImage(string path, Color color)
        {
            using var bitmap = new Bitmap(4, 4);
            using var graphics = Graphics.FromImage(bitmap);
            graphics.Clear(color);
            bitmap.Save(
                path,
                Path.GetExtension(path).Equals(".jpg", StringComparison.OrdinalIgnoreCase)
                    ? ImageFormat.Jpeg
                    : ImageFormat.Png);
        }

        private sealed class TestExportService(string root) : ExportServiceBase
        {
            protected override string ExportFormatCode => "test";

            public string PagePath(Page value) => GetPageMdFilePath(value);
            public string AttachmentPath(Attachement value) => GetAttachmentFilePath(value);
            public string MetadataPath(Attachement value) => Path.Combine(root, value.Id + ".meta");

            protected override string GetAttachmentFilePath(Attachement attachment)
                => Path.Combine(root, "resources", attachment.Id + Path.GetExtension(attachment.FriendlyFileName));

            protected override string GetAttachmentMdReference(Attachement attachment) => attachment.Id;
            protected override string GetResourceFolderPath(Page node) => Path.Combine(root, "resources");
            protected override string GetPageMdFilePath(Page value) => Path.Combine(root, value.Id + ".md");
            protected override void PrepareFolders(Page value) { }
            protected override void WritePageMdFile(Page value, string pageMd) { }
            protected override void FinalizeExportPageAttachments(Page value, Attachement attachment) { }
            protected override string FinalizePageMdPostProcessing(Page value, string md) => md;
            protected override string GetPageWikilink(string linkText, string mdFilePath, string pageId) => linkText;
            public override NotebookExportResult ExportNotebookInTargetFormat(Notebook value, string sectionNameFilter = "", string pageNameFilter = "")
                => new();

            protected override void CleanupExportPageAttachmentArtifacts(Page value, Attachement attachment)
                => TryDeleteExportArtifact(MetadataPath(attachment), value);
        }
    }
}
