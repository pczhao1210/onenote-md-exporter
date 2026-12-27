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
using System.Xml.Linq;
using alxnbl.OneNoteMdExporter.Services;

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
                ExportFolder = testRoot,
                TempFolder = testRoot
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

        [Test, Platform("Win")]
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
        public void MissingImage_RecoversOriginalAndKeepsFailureVisible()
        {
            var service = new JoplinExportService();
            var body = "text ![missing](media/not-found.png)";
            Assert.That(service.ExtractImagesToResourceFolder(page, ref body), Is.False);
            var image = XElement.Parse("<Image format='png'><Data>AQID</Data></Image>");
            service.RecoverOriginalImages(page, [image], ref body);
            service.ExportPageAttachments(page, ref body);
            var id = page.ImageAttachements.Single().Id;
            Assert.That(body, Does.Contain($"![OneNote original](:/{id})"));
            Assert.That(File.ReadAllBytes(Path.Combine(testRoot, "resources", id + ".png")), Is.EqualTo(new byte[] { 1, 2, 3 }));
            Assert.That(File.ReadAllText(Path.Combine(testRoot, id + ".md")), Does.Contain("type_: 4"));
            Assert.That(page.Issues, Is.Not.Empty);
        }

        [Test]
        public void ImageGap_AppendsOnlyDistinctMissingOriginalsAndReportsAmbiguousCounts()
        {
            var media = Directory.CreateDirectory(Path.Combine(testRoot, "pandoc", "media"));
            File.WriteAllBytes(Path.Combine(media.FullName, "image.svg"), [1, 2, 3]);
            var service = new MdExportService();
            var body = "![existing](media/image.svg)";
            Assert.That(service.ExtractImagesToResourceFolder(page, ref body), Is.True);
            XElement Original(string data) => XElement.Parse($"<Image format='png'><Data>{data}</Data></Image>");
            service.RecoverOriginalImages(page, [Original("AQID"), Original("BAUG"), Original("BAUG")], ref body);
            Assert.That(page.ImageAttachements, Has.Count.EqualTo(2));
            Assert.That(page.RecoveredImages, Is.EqualTo(1));
            Assert.That(body.Split("[OneNote original]"), Has.Length.EqualTo(2));
            Assert.That(page.Issues, Has.Some.Contains("Image mismatch"));
        }

        [Test, Platform("Win")]
        [TestCase(49, false)]
        [TestCase(116, false)]
        [TestCase(49, true)]
        public void Thumbnail_RequiresUniqueOrderedMatchAndKeepsRawResourceConsistent(int height, bool ambiguous)
        {
            var media = Directory.CreateDirectory(Path.Combine(testRoot, "pandoc", "media"));
            using var image = new Bitmap(960, 540);
            using (var graphics = Graphics.FromImage(image))
            {
                graphics.Clear(Color.White);
                graphics.FillRectangle(Brushes.DarkBlue, 100, 50, 500, 200);
                graphics.FillEllipse(Brushes.Red, 500, 200, 280, 240);
            }
            XElement Original()
            {
                using var bytes = new MemoryStream();
                image.Save(bytes, ImageFormat.Png);
                return new XElement("Image", new XElement("Data", Convert.ToBase64String(bytes.ToArray())));
            }
            var original = Original();
            using (var small = new Bitmap(image, 116, height))
                small.Save(Path.Combine(media.FullName, "image1.png"), ImageFormat.Png);
            image.SetPixel(5, 5, Color.Black);
            var service = new JoplinExportService();
            var body = "![one](media/image1.png)\n<table><td><img src='media/image1.png'></td></table>";
            Assert.That(service.ExtractImagesToResourceFolder(page, ref body), Is.True);
            var oldId = page.ImageAttachements.Single().Id;
            body += $"\n`![example](:/{oldId})`";
            service.RecoverOriginalImages(page, ambiguous ? [original, original, Original()] : [original, original], ref body);
            service.ExportPageAttachments(page, ref body);
            if (ambiguous)
            {
                Assert.That(page.Issues, Has.Some.Contains("Image mismatch"));
                Assert.That(body, Does.StartWith($"![one](:/{oldId})"));
                return;
            }
            Assert.That(page.Issues, Is.Empty);
            var id = page.ImageAttachements.Single().Id;
            Assert.That(body, Does.Contain($"src=\":/{id}\"").And.StartWith($"![one](:/{id})").And.EndWith($"`![example](:/{oldId})`"));
            Assert.That(Directory.GetFiles(Path.Combine(testRoot, "resources")), Has.Length.EqualTo(1));
            Assert.That(File.ReadAllBytes(Path.Combine(testRoot, "resources", id + ".png")), Is.EqualTo(Convert.FromBase64String(original.Value)));
            Assert.That(File.ReadAllText(Path.Combine(testRoot, id + ".md")), Does.Contain("type_: 4"));
        }

        [Test, Platform("Win")]
        public void StrongReduction_RejectsAnOtherwiseIdenticalSlideWithALocalChange()
        {
            Directory.CreateDirectory(testRoot);
            var large = Path.Combine(testRoot, "large.png");
            var small = Path.Combine(testRoot, "small.png");
            using var image = new Bitmap(1152, 1152);
            using (var graphics = Graphics.FromImage(image))
            {
                graphics.Clear(Color.White);
                graphics.FillRectangle(Brushes.Navy, 0, 0, 1152, 192);
            }
            image.Save(large, ImageFormat.Png);
            using var slide = new Bitmap(image, 384, 384);
            slide.Save(small, ImageFormat.Png);
            var target = new ImageValidationHelper.FileImage("slide", small, 1);
            var original = new ImageValidationHelper.FileImage("source", large, 1);
            Assert.That(ImageValidationHelper.Match([target], [original])["slide"].Upgrade, Is.True);
            using (var graphics = Graphics.FromImage(slide))
                graphics.FillRectangle(Brushes.Black, 256, 256, 12, 12);
            slide.Save(small, ImageFormat.Png);
            Assert.That(ImageValidationHelper.Match([target], [original]), Is.Empty);
        }

        [Test, Platform("Win")]
        public void BlankImage_RequiresMatchingOriginalToAcceptIt()
        {
            var media = Directory.CreateDirectory(Path.Combine(testRoot, "pandoc", "media"));
            var file = Path.Combine(media.FullName, "blank.png");
            CreateTestImage(file, Color.White);
            var service = new MdExportService();
            var body = "![blank](media/blank.png)";
            service.ExtractImagesToResourceFolder(page, ref body, true);
            var original = new XElement("Image", new XElement("Data", Convert.ToBase64String(File.ReadAllBytes(file))));
            Assert.That(ExportServiceBase.ConfirmPlaceholders(page, [XElement.Parse("<Image><Data>AQID</Data></Image>")]), Is.False);
            Assert.That(ExportServiceBase.ConfirmPlaceholders(page, [original]), Is.True);
            Assert.That(page.Issues, Is.Empty);
            Assert.That(page.Notices, Has.Some.Contains("byte-identical"));
            Assert.That(page.RecoveredImages, Is.Zero);
            Assert.That(body, Does.Not.Contain("OneNote original"));
        }

        [Test]
        public void MissingCacheAndEscapedFileName_PreserveOtherContent()
        {
            Directory.CreateDirectory(testRoot);
            var source = Path.Combine(testRoot, "cache.bin");
            File.WriteAllText(source, "attachment");
            var xml = new XElement("Page", new XElement("InsertedFile", new XAttribute("preferredName", "absent")),
                new XElement("InsertedFile", new XAttribute("pathCache", source + ".missing")),
                new XElement("InsertedFile", new XAttribute("preferredName", "file[1].txt"), new XAttribute("pathCache", source)));
            ExportServiceBase.ProcessPageAttachments("", page, xml);
            var body = @"text \<\<file\[1\].txt\>\>";
            new MdExportService().ExportPageAttachments(page, ref body);
            Assert.That(body, Does.StartWith(@"text [file\[1\].txt]("));
            Assert.That(page.Issues, Has.Count.EqualTo(2));
            Assert.That(page.FileAttachements, Has.Count.EqualTo(1));
        }

        [Test]
        public void PageDiscovery_RetainsFullTitleAndResetsSubpageCursor()
        {
            var longTitle = new string('A', 80);
            var section = (Section)page.Parent;
            var pages = OneNoteExtensions.ReadPages(section, XElement.Parse(
                $"<Section><Page name='A' pageLevel='1'/><Page name='B' pageLevel='2'/><Page name='{longTitle}' pageLevel='1'/><Page name='D' pageLevel='3'/></Section>"));
            Assert.That(pages[3].ParentPage.Title, Is.EqualTo(longTitle));
            Assert.That(pages[2].TitleWithNoInvalidChars(50), Has.Length.EqualTo(50));
        }

        [Test]
        public void InternalLinks_ResolveEncodedIdsAndRetainUnresolvedTargets()
        {
            var translator = new OneNoteLinkTranslatorService();
            translator.Register(page, "onenote:#test&page-id={ABC}");
            var converted = translator.Convert(page, "[A](onenote:#x&page-id=%7Babc%7D) [B](onenote:#y) <a href='onenote:#x&amp;page-id={abc}'>C</a>",
                (_, target, _) => target.Title, (_, target) => target.Title + ".md");
            Assert.That(converted, Is.EqualTo("Page [B](onenote:#y) <a href=\"Page.md\">C</a>"));
            Assert.That(page.Issues, Has.Count.EqualTo(1));
        }

        [Test]
        public void PandocImage_HandlesBackticksInAltWithoutRewritingCode()
        {
            var media = Directory.CreateDirectory(Path.Combine(testRoot, "pandoc", "media"));
            File.WriteAllText(Path.Combine(media.FullName, "image14.svg"), "<svg/>");
            var sample = "`<img src=\"./media/code.svg\">`\n```html\n<img src='./media/example.svg'>\n```\n";
            var md = sample + "<img alt=\"a `term` > b src='not-a-source'\" src=\"./media/image14.svg\" />\n" +
                "<table><tr><td><img src='./media/image14.svg' alt='`a` and `b`'></td></tr></table>";
            Assert.That(new MdExportService().ExtractImagesToResourceFolder(page, ref md, true), Is.True);
            Assert.That(md, Does.StartWith(sample).And.Not.Contain("./media/image14.svg"));
            Assert.That(page.ImageReferences, Is.EqualTo(2));
            Assert.That(md.Split(page.ImageAttachements.Single().Id), Has.Length.EqualTo(3));
        }

        [TestCase("R0lGODlhEAAQAIEAAAAAAAAAAAAAAAAAACH/C05FVFNDQVBFMi4wAwEAAAAh+QQJDgAAACwAAAAAEAAQAAAIHQABCBxIsKDBgwgTKlzIsKHDhxAjSpxIsaLFgQEBACH5BAkOAAAALAAAAAAQABAAgQAAAP8AAAAAAAAAAAgzAAEIHEiwoMGDBgMoXMgwQMGGEB9CZChxosKKFjFO1BiRoMWFHBuGpOjxo0OEKFOqXBkQADs=")]
        [TestCase("R0lGODlhEAAQAIEAAAAAAAAAAAAAAAAAACH/C05FVFNDQVBFMi4wAwEAAAAh+QQJDgAAACwAAAAAEAAQAAAIHQABCBxIsKDBgwgTKlzIsKHDhxAjSpxIsaLFgQEBACH5BAkOAAAALAAAAAAQABAAgQAAAP///wAAAAAAAAgzAAEIHEiwoMGDBgMoXMgwQMGGEB9CZChxosKKFjFO1BiRoMWFHBuGpOjxo0OEKFOqXBkQADs=")]
        [Platform("Win")]
        public void AnimatedGif_InspectsLaterFramesOnLightAndDarkBackgrounds(string encoded)
        {
            Directory.CreateDirectory(testRoot);
            var path = Path.Combine(testRoot, "animated.gif");
            File.WriteAllBytes(path, Convert.FromBase64String(encoded));
            Assert.That(ImageValidationHelper.TryValidate(path, out var error), Is.True, error);
            var first = Path.Combine(testRoot, "first.png");
            using (var frame = new Bitmap(16, 16))
                frame.Save(first, ImageFormat.Png);
            var gif = new ImageValidationHelper.FileImage("gif", path, 2);
            var png = new ImageValidationHelper.FileImage("first", first, 2);
            Assert.That(ImageValidationHelper.Match([gif], [png])["gif"].Upgrade, Is.False);
            Assert.That(ImageValidationHelper.Match([gif], [png with { Count = 1 }]), Is.Empty);
        }

        [Test]
        public void MixedTableAndCode_RewritesRealReferencesOnly()
        {
            var media = Directory.CreateDirectory(Path.Combine(testRoot, "pandoc", "media"));
            File.WriteAllText(Path.Combine(media.FullName, "vector.svg"), "<svg/>");
            var body = "```md\n![sample](media/mock.png)\n```\n" +
                "<table><tr><td><img src = 'media/vector.svg' />&lt;&lt;audio.wav&gt;&gt;</td></tr></table>";
            var service = new JoplinExportService();
            Assert.That(service.ExtractImagesToResourceFolder(page, ref body), Is.True);
            var image = page.ImageAttachements.Single();
            var audio = new Attachement(page) { OneNotePreferredFileName = "audio.wav" };
            ExportServiceBase.InsertPageMdAttachmentReference(ref body, audio, a => ":/" + a.Id);
            Assert.That(body, Does.Contain("![sample](media/mock.png)")
                .And.Contain($"src=\":/{image.Id}\"").And.Contain($"<a href=\":/{audio.Id}\">audio.wav</a>"));
        }

        [Test]
        public void TodoMarkers_AvoidDuplicateListsAndProtectCode()
        {
            var body = "- «☑» done\n«☐» pending\n`«☐»`";
            ConverterService.PageMdPostConversion(ref body, "Title");
            Assert.That(body, Is.EqualTo("- [x] done\n- [ ] pending\n`«☐»`"));
        }

        [Test]
        public void PostProcessing_PreservesTimeLikeBodyAndCode()
        {
            var content = "Title\n\nBody\n\n12:30 meeting\n\n10\u00a0kg Âge\n\n```\n> output\n\nend\n```";
            var expected = content.Replace('\u00a0', ' ');
            ConverterService.PageMdPostConversion(ref content, "Title");
            Assert.That(content, Is.EqualTo(expected));
        }

        [TestCase("\n")]
        [TestCase("\r\n")]
        public void PostProcessing_LimitsBlankLinesWithoutChangingLineEndings(string newline)
        {
            var code = "```\na\n\n\nb\n```".ReplaceLineEndings(newline);
            var content = "Intro\n\n\n\n".ReplaceLineEndings(newline) + code;
            ConverterService.PageMdPostConversion(ref content, "Title");
            Assert.That(content, Is.EqualTo("Intro" + newline + newline + code));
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

        [Test, Platform("Win")]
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

        [Test, Platform("Win")]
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
        public void AttachmentReferences_MatchEscapedUnderscoresAndCollapsedSpacesButNotAmbiguousNames()
        {
            var file = new Attachement(page) { Type = AttachementType.File, OneNotePreferredFileName = "A_  B.msg" };
            page.Attachements.Add(file);
            var body = @"\<\<A\_ B.msg\>\>";
            var ambiguous = body;
            Assert.That(ExportServiceBase.InsertPageMdAttachmentReference(ref body, file, _ => "target"), Is.True);
            Assert.That(body, Is.EqualTo("[A_  B.msg](target)"));
            page.Attachements.Add(new Attachement(page) { Type = AttachementType.File, OneNotePreferredFileName = "A_ B.msg" });
            Assert.That(ExportServiceBase.InsertPageMdAttachmentReference(ref ambiguous, file, _ => "target"), Is.False);
            Assert.That(ambiguous, Does.StartWith(@"\<\<A\_ B.msg\>\>"));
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
            protected override string GetPageLinkTarget(Page source, Page target) => target.Title;
            internal override void PrepareStructure(Notebook notebook, System.Collections.Generic.List<Section> sections, System.Collections.Generic.List<Page> pages) { }

            protected override void CleanupExportPageAttachmentArtifacts(Page value, Attachement attachment)
                => TryDeleteExportArtifact(MetadataPath(attachment), value);
        }
    }
}
