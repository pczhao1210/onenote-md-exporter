using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using alxnbl.OneNoteMdExporter.Services.Export;
using Microsoft.Office.Interop.OneNote;
using NUnit.Framework;
using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;

namespace alxnbl.OneNoteMdExporter.IntTests
{
    [NonParallelizable]
    public class MigrationTests
    {
        private string previousDirectory;
        private string root;
        private FixtureOffice office;

        [SetUp]
        public void SetUp()
        {
            previousDirectory = Environment.CurrentDirectory;
            root = Directory.CreateTempSubdirectory("MigrationTest-").FullName;
            Environment.CurrentDirectory = root;
            AppSettings.LoadAppSettings();
            AppSettings.ValidateExportedImages = OperatingSystem.IsWindows();
            var proxy = DispatchProxy.Create<Application, FixtureOffice>();
            office = (FixtureOffice)(object)proxy;
            typeof(OneNoteApp).GetProperty(nameof(OneNoteApp.Instance)).SetValue(null, proxy);
        }

        [TearDown]
        public void TearDown()
        {
            TemporaryNotebook.CleanUp();
            typeof(OneNoteApp).GetProperty(nameof(OneNoteApp.Instance)).SetValue(null, null);
            AppSettings.LoadAppSettings();
            AppSettings.Debug = false;
            AppSettings.CheckpointDirectory = null;
            Environment.CurrentDirectory = previousDirectory;
            Directory.Delete(root, true);
        }

        [TestCase(ExportFormat.Markdown)]
        [TestCase(ExportFormat.GenericMarkdown)]
        [TestCase(ExportFormat.JoplinMdFolder)]
        public void Export_FixturePreservesAllImagesAndDoesNotOverwrite(ExportFormat format)
        {
            var service = ExportServiceFactory.GetExportService(format);
            var book = new Notebook { Title = "Book", OneNoteId = "book" };
            AppSettings.Debug = true;
            var result = service.ExportNotebook(book);
            Assert.That(result.Complete, Is.True, string.Join("\n", result.Issues) + result.NoteBookExportErrorMessage);
            Assert.That(result.ImagesReferenced, Is.EqualTo(10));
            var initialRoot = book.ExportFolder;
            var files = Directory.GetFiles(Path.Combine(initialRoot, "resources"));
            Assert.That(files, Has.Length.EqualTo(10));
            Assert.That(Directory.GetFiles(initialRoot, "*.pandoc.md", SearchOption.AllDirectories), Is.Empty);
            if (format == ExportFormat.JoplinMdFolder)
            {
                var items = Directory.GetFiles(initialRoot, "*.md").Select(File.ReadAllText).ToList();
                Assert.That(items.Count(s => s.EndsWith("type_: 2")), Is.EqualTo(3));
                var note = items.Single(s => s.EndsWith("type_: 1"));
                foreach (var file in files)
                    Assert.That(note, Does.Contain(":/" + Path.GetFileNameWithoutExtension(file)));
                Assert.That(note, Does.Contain("src=\":/"));
                File.WriteAllText(files[0], "truncated");
                JoplinRawValidator.Validate(initialRoot, result);
                Assert.That(result.Complete, Is.False);
            }
            else
            {
                var path = Directory.GetFiles(initialRoot, "*.md", SearchOption.AllDirectories).Single();
                var body = File.ReadAllText(path);
                foreach (var file in files)
                    Assert.That(body, Does.Contain(Path.GetRelativePath(Path.GetDirectoryName(path), file).Replace('\\', '/')));
                if (format == ExportFormat.Markdown)
                    Assert.That(body, Does.Contain("[Table image 1]("));
            }
            var missing = service.ExportNotebook(book, "Section", "nonexistent");
            Assert.That(missing.Complete, Is.False);
            Assert.That(book.ExportFolder, Is.Not.EqualTo(initialRoot));
            Assert.That(files.All(File.Exists), Is.True);
        }

        [TestCase(false, "[[Book/Section/Parent/Child-1|See]]")]
        [TestCase(true, "[See](Parent/Child-1.md)")]
        public void Links_UseFinalChildPath(bool portable, string expected)
        {
            var book = new Notebook { Title = "Book", ExportFolder = root };
            var section = new Section(book) { Title = "Section" };
            var parent = new Page(section) { Title = "Parent" };
            var first = new Page(section) { Title = "Child" };
            var second = new Page(section) { Title = "Child" };
            first.SetParentPage(parent);
            second.SetParentPage(parent);
            section.Childs.AddRange([parent, first, second]);
            var service = new TestMarkdown(portable);
            service.PrepareStructure(book, [section], [parent, first, second]);
            Assert.That(service.Link(parent, second), Is.EqualTo(expected));
        }

        [TestCase(ExportFormat.Markdown)]
        [TestCase(ExportFormat.JoplinMdFolder)]
        public void Resume_RebuildsLinksAndReusesOnlyVerifiedPages(ExportFormat format)
        {
            AppSettings.CheckpointDirectory = Path.Combine(root, "checkpoints");
            AppSettings.DeduplicateResources = true;
            office.PageCount = 2;
            var service = ExportServiceFactory.GetExportService(format);
            var book = new Notebook { Title = "Resume", OneNoteId = "book" };
            var first = service.ExportNotebook(book);
            Assert.That(first.Complete, Is.True, string.Join("\n", first.Issues));
            Assert.That(first.ReusedResources, Is.EqualTo(10));
            Assert.That(office.Publications, Is.EqualTo(2));
            var initial = Directory.GetFiles(Path.Combine(book.ExportFolder, "resources")).Select(Path.GetFileName).ToArray();
            Assert.That(initial, Has.Length.EqualTo(10));
            var second = service.ExportNotebook(book);
            Assert.That(second.Complete, Is.True, string.Join("\n", second.Issues));
            Assert.That(second.ResumedPages, Is.EqualTo(2));
            Assert.That(office.Publications, Is.EqualTo(2));
            Assert.That(Directory.GetFiles(Path.Combine(book.ExportFolder, "resources")).Select(Path.GetFileName),
                Has.None.Matches<string>(name => initial.Contains(name)));

            File.WriteAllText(Directory.GetFiles(AppSettings.CheckpointDirectory, "*.zip").First(), "corrupt");
            var repaired = service.ExportNotebook(book);
            Assert.That(repaired.ResumedPages, Is.EqualTo(1));
            Assert.That(office.Publications, Is.EqualTo(3));
            Assert.That(repaired.Complete, Is.True);
            office.ContentRevision++;
            var changed = service.ExportNotebook(book);
            Assert.That(changed.ResumedPages, Is.Zero);
            Assert.That(office.Publications, Is.EqualTo(5));
            Assert.That(changed.Complete, Is.True);
        }

        [Test]
        public void InkAndTags_KeepSourceFilesOutsideRawAndLinkTheVisualCopy()
        {
            AppSettings.PreserveSourceXml = true;
            AppSettings.PreserveSourcePdf = true;
            AppSettings.PreserveSourceDocx = true;
            office.ExtraXml = "<InkDrawing/><TagDef index='1' name='Review'/><OE><Tag index='1'/></OE>";
            var book = new Notebook { Title = "Ink", OneNoteId = "book" };
            var result = new JoplinExportService().ExportNotebook(book);
            Assert.That(result.Complete, Is.True, string.Join("\n", result.Issues));
            Assert.That(result.PdfFallbacks, Is.EqualTo(1));
            var exported = result.Pages.Single();
            var sources = Path.Combine(book.SessionFolder, "sources");
            Assert.That(File.ReadAllText(Path.Combine(sources, exported.Id + ".xml")), Does.Contain("InkDrawing"));
            Assert.That(File.Exists(Path.Combine(sources, exported.Id + ".docx")), Is.True);
            var pdf = Directory.GetFiles(Path.Combine(book.ExportFolder, "resources"), "*.pdf").Single();
            Assert.That(File.ReadAllBytes(pdf), Is.EqualTo(File.ReadAllBytes(Path.Combine(sources, exported.Id + ".pdf"))));
            var body = File.ReadAllText(Path.Combine(book.ExportFolder, exported.Path));
            Assert.That(body, Does.Contain("[OneNote page (PDF)](:/" + Path.GetFileNameWithoutExtension(pdf) + ")"));
            Assert.That(exported.Tags, Is.EqualTo(new[] { "Review" }));
            Assert.That(Directory.GetFiles(book.ExportFolder, "*.md").Select(File.ReadAllText).Count(s => s.EndsWith("type_: 6")), Is.EqualTo(1));
        }

        [TestCase("file[1].txt", @"[file\[1\].txt](")]
        [TestCase("Fwd_  Re__ 文档.msg", "[Fwd_  Re__ 文档.msg](")]
        public void Obsidian_UsesPortableMathAndPreservesImageAndFileTargets(string filename, string link)
        {
            office.AddLinkedContent = true;
            office.Placeholder = filename;
            office.ExtraXml = $"<InsertedFile preferredName='{filename}'><Data>AQID</Data></InsertedFile>";
            var book = new Notebook { Title = "Vault", OneNoteId = "book" };
            var result = new MdExportService().ExportNotebook(book);
            Assert.That(result.Complete, Is.True, string.Join("\n", result.Issues));
            var body = File.ReadAllText(Path.Combine(book.ExportFolder, result.Pages.Single().Path));
            Assert.That(body, Does.Contain("$x^{2}$").And.Contain("[[Vault/Group/Section/Long text|Return]]")
                .And.Contain(link));
            Assert.That(result.FilesCopied, Is.EqualTo(1));
            Assert.That(result.ImagesReferenced, Is.EqualTo(10));
            Assert.That(office.ReadIds, Is.EqualTo(new[] { "p1" }));
        }

        private string SetUpWorkbook()
        {
            var cache = Path.Combine(root, "cache.bin");
            using (var zip = ZipFile.Open(cache, ZipArchiveMode.Create))
            {
                using var writer = new StreamWriter(zip.CreateEntry("xl/workbook.xml").Open());
                writer.Write("<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'/>");
            }
            office.AddLinkedContent = true;
            office.Placeholder = "Budget_1.xlsx";
            office.InitialContent = "<Page ID='p1' lastModifiedTime='2025-02-04T15:05:06Z'/>";
            office.ExtraXml = new XElement("InsertedFile", new XAttribute("preferredName", office.Placeholder),
                new XAttribute("pathCache", cache), new XElement("Previews", new XElement("Preview"))).ToString();
            return cache;
        }

        [TestCase(ExportFormat.Markdown)]
        [TestCase(ExportFormat.GenericMarkdown)]
        [TestCase(ExportFormat.JoplinMdFolder)]
        public void Workbook_RefreshesMissingFileAndPreviewsAfterWordPublish(ExportFormat format)
        {
            var cache = SetUpWorkbook();
            AppSettings.CheckpointDirectory = Path.Combine(root, "checkpoints");
            AppSettings.PreserveSourceXml = true;
            var book = new Notebook { Title = "Workbook", OneNoteId = "book" };
            var result = ExportServiceFactory.GetExportService(format).ExportNotebook(book);

            Assert.That(result.Complete, Is.True, string.Join("\n", result.Issues));
            Assert.That(office.ReadIds, Is.EqualTo(new[] { "p1", "p1" }));
            Assert.That(office.PublishedIds, Is.EqualTo(new[] { "p1" }));
            Assert.That(result.FilesExpected, Is.EqualTo(1));
            Assert.That(result.FilesCopied, Is.EqualTo(1));
            Assert.That(result.ImagesExpected, Is.EqualTo(10));
            Assert.That(result.ImagesReferenced, Is.EqualTo(10));
            var note = result.Pages.Single();
            var file = note.Resources.Single(r => r.Type == "File");
            Assert.That(File.ReadAllBytes(Path.Combine(book.ExportFolder, file.Path)), Is.EqualTo(File.ReadAllBytes(cache)));
            var body = File.ReadAllText(Path.Combine(book.ExportFolder, note.Path));
            Assert.That(body, Does.Contain("[Budget_1.xlsx](").And.Contain(file.Id));
            Assert.That(body.IndexOf(file.Id, StringComparison.Ordinal), Is.LessThan(body.IndexOf("Return", StringComparison.Ordinal)));
            Assert.That(File.ReadAllText(Path.Combine(book.SessionFolder, "sources", note.Id + ".xml")), Does.Contain("InsertedFile"));
            Assert.That(Directory.Exists(AppSettings.CheckpointDirectory), Is.False);
        }

        [Test]
        public void Workbook_EmptyCacheKeepsTheWarningAndPreviewImages()
        {
            File.WriteAllBytes(SetUpWorkbook(), []);
            var book = new Notebook { Title = "Workbook", OneNoteId = "book" };
            var result = new MdExportService().ExportNotebook(book);
            Assert.That(result.Complete, Is.False);
            Assert.That(result.FilesExpected, Is.EqualTo(1));
            Assert.That(result.FilesCopied, Is.Zero);
            Assert.That(result.ImagesReferenced, Is.EqualTo(10));
            Assert.That(result.Pages.Single().Issues, Has.Some.Contains("Empty resource"));
        }

        [TestCase("p2", "2025-02-04T15:05:06Z")]
        [TestCase("p1", "2025-02-04T15:06:07Z")]
        public void Workbook_DoesNotMixPagesOrRevisions(string id, string modified)
        {
            office.AddLinkedContent = true;
            office.Placeholder = "Budget.xlsx";
            office.InitialContent = $"<Page ID='{id}' lastModifiedTime='{modified}'/>";
            office.ExtraXml = "<InsertedFile preferredName='Budget.xlsx'><Data>AQID</Data></InsertedFile>";
            var result = new MdExportService().ExportNotebook(new Notebook { Title = "Workbook", OneNoteId = "book" });
            Assert.That(result.Complete, Is.False);
            Assert.That(result.PagesWritten, Is.EqualTo(1));
            Assert.That(result.ImagesReferenced, Is.EqualTo(10));
            Assert.That(result.FilesCopied, Is.Zero);
            Assert.That(result.Pages.Single().Issues, Has.Some.Contains("Unresolved attachment placeholder"));
        }

        [Test]
        public void ConversionFailure_StillExportsOriginalTextMediaAndPdf()
        {
            office.FailWord = true;
            office.ExtraXml = "<Outline><OE><T><![CDATA[Important <b>text</b>]]></T></OE></Outline>" +
                "<MediaFile fileName='recording.mp3'><Data>AQID</Data></MediaFile>";
            var book = new Notebook { Title = "Fallback", OneNoteId = "book" };
            var result = new MdExportService().ExportNotebook(book);
            Assert.That(result.Complete, Is.False);
            Assert.That(result.PagesWritten, Is.EqualTo(1), string.Join("\n", result.Issues) + result.NoteBookExportErrorMessage);
            Assert.That(result.FilesCopied, Is.EqualTo(1));
            Assert.That(result.PdfFallbacks, Is.EqualTo(1));
            var body = File.ReadAllText(Path.Combine(book.ExportFolder, result.Pages.Single().Path));
            Assert.That(body, Does.Contain("Important text").And.Contain("[recording.mp3](").And.Contain("[OneNote page (PDF)]("));
        }

        [Test, Category("JoplinCli")]
        public void JoplinCli_RoundTripPreservesImageBytesAndTags()
        {
            var cli = Environment.GetEnvironmentVariable("JOPLIN_CLI");
            if (string.IsNullOrEmpty(cli)) Assert.Ignore("Set JOPLIN_CLI to the Joplin terminal executable to test RAW import.");
            var workbook = SetUpWorkbook();
            office.ExtraXml += "<TagDef index='1' name='Review'/><OE><Tag index='1'/></OE>";
            var book = new Notebook { Title = "RoundTrip", OneNoteId = "book" };
            var result = new JoplinExportService().ExportNotebook(book);
            Assert.That(result.Complete, Is.True, string.Join("\n", result.Issues));
            void Run(string action, string path)
            {
                var info = new ProcessStartInfo(cli)
                {
                    UseShellExecute = false,
                    ArgumentList = { "--profile", Path.Combine(root, "profile"), action, path, "--format", "raw" }
                };
                if (action == "import") info.ArgumentList.Add("--force");
                info.Environment["HOME"] = root;
                info.Environment["XDG_CONFIG_HOME"] = root;
                using var process = Process.Start(info);
                if (!process.WaitForExit(60000))
                {
                    process.Kill(true);
                    process.WaitForExit();
                    Assert.Fail("Joplin CLI timed out.");
                }
                Assert.That(process.ExitCode, Is.Zero);
            }
            Run("import", book.ExportFolder);
            var roundTrip = Path.Combine(root, "roundtrip");
            Run("export", roundTrip);
            var items = Directory.GetFiles(roundTrip, "*.md").Select(File.ReadAllText).ToList();
            var note = items.Single(item => item.StartsWith("Long text\n"));
            var remappedId = note.Split('\n').Last(line => line.StartsWith("id: "))[4..];
            Assert.That(note, Does.Contain($"[Return](:/{remappedId})"));
            Assert.That(note, Does.Contain("$x^{2}$"));
            Assert.That(items.Any(item => item.StartsWith("RoundTrip\n") && item.EndsWith("type_: 2")), Is.True);
            Assert.That(items.Any(item => item.EndsWith("type_: 6") && item.Contains($"note_id: {remappedId}")), Is.True);
            var images = Directory.GetFiles(Path.Combine(roundTrip, "resources"));
            Assert.That(images, Has.Length.EqualTo(11));
            foreach (var image in images)
                Assert.That(note, Does.Contain(":/" + Path.GetFileNameWithoutExtension(image)));
            static string Hash(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
            Assert.That(Hash(images.Single(path => path.EndsWith(".xlsx"))), Is.EqualTo(Hash(workbook)));
            Assert.That(images.Select(Hash), Is.EquivalentTo(Directory.GetFiles(Path.Combine(book.ExportFolder, "resources")).Select(Hash)));
        }

        [Test]
        public void XmlRejection_RetriesOnlyChangedStepsAndDoesNotCacheDegradedCopy()
        {
            AppSettings.CheckpointDirectory = Path.Combine(root, "checkpoints");
            office.ExtraXml = "<Outline><OEChildren><OE collapsed='1'><T><![CDATA[First]]></T></OE></OEChildren></Outline>" +
                "<Outline><OEChildren><OE><T><![CDATA[Next]]></T></OE></OEChildren></Outline>";
            office.AcceptWithoutSeparator = true;
            var book = new Notebook { Title = "Fallback", OneNoteId = "book" };
            var note = new MdExportService().ExportNotebook(book).Pages.Single();
            Assert.That(office.Updates, Has.Count.EqualTo(2));
            Assert.That(office.Updates.First(), Does.Contain("---"));
            Assert.That(office.Updates.Last(), Does.Not.Contain("---").And.Not.Contain("collapsed").And.Contain("Next"));
            Assert.That(office.Updates.All(xml => XElement.Parse(xml).Attribute("ID").Value == "clone"), Is.True);
            Assert.That(note.Issues, Is.Empty);
            Assert.That(note.Notices, Has.Some.Contains("without separators"));
            Assert.That(note.Metrics.PdfFallbacks, Is.EqualTo(1));
            Assert.That(office.PublishedIds, Is.EqualTo(new[] { "clone", "p1" }));
            Assert.That(Directory.Exists(AppSettings.CheckpointDirectory), Is.False);
        }

        [TestCase(@"\<\< more information \>\>", false)]
        [TestCase(@"`\<\<lost.txt\>\>`", false)]
        [TestCase(@"&lt;&lt;lost\_1.txt&gt;&gt;", true)]
        [TestCase(@"\<\<lost.txt\>\>", true)]
        [TestCase(@"<<README>>", true)]
        public void Placeholder_RequiresFileEvidenceOutsideCode(string text, bool expected)
            => Assert.That(ExportServiceBase.HasUnresolvedAttachment(text, ["README"]), Is.EqualTo(expected));

        [Test]
        public void XmlRejection_PublishesOriginalAndAttachesPdfWithoutHidingWarning()
        {
            office.ExtraXml = "<Outline><OE collapsed='1'><T>text</T></OE></Outline>";
            var book = new Notebook { Title = "Fallback", OneNoteId = "book" };
            var result = new MdExportService().ExportNotebook(book);
            var note = result.Pages.Single();
            Assert.That(note.Issues, Has.Some.Contains("XML preprocessing failed"));
            Assert.That(note.Metrics.PdfFallbacks, Is.EqualTo(1));
            Assert.That(note.Resources.Single(r => r.Type == "Preview").Sha256, Is.Not.Empty);
            Assert.That(File.ReadAllText(Path.Combine(book.ExportFolder, note.Path)), Does.Contain("[OneNote page (PDF)]"));
            Assert.That(office.PublishedIds, Is.EqualTo(new[] { "p1", "p1" }));
        }

        [TestCase("Genèse", true, true)]
        [TestCase("Text absent from the DOCX", true, false)]
        [TestCase("Genèse", false, false)]
        public void XmlRejection_StylingOnlyRequiresSourceTextAndPdf(string text, bool pdf, bool complete)
        {
            AppSettings.AttachPdfFallback = pdf;
            AppSettings.CheckpointDirectory = Path.Combine(root, "checkpoints");
            office.ExtraXml = $"<Outline><OE><T><![CDATA[<span style='color:red'>{text}</span>]]></T></OE></Outline>";
            var book = new Notebook { Title = "Style", OneNoteId = "book" };
            var result = new MdExportService().ExportNotebook(book);
            var page = result.Pages.Single();
            Assert.That(result.Complete, Is.EqualTo(complete), string.Join("\n", page.Issues));
            Assert.That(page.Notices, Has.Some.Contains("through styling"));
            Assert.That(page.Notices.Any(n => n.Contains("Colours")), Is.EqualTo(complete));
            Assert.That(page.Metrics.ImagesReferenced, Is.EqualTo(10));
            Assert.That(page.Metrics.PdfFallbacks, Is.EqualTo(pdf ? 1 : 0));
            Assert.That(office.PublishedIds, Has.All.EqualTo("p1"));
            Assert.That(Directory.Exists(AppSettings.CheckpointDirectory), Is.False);
        }

        [Test]
        public void Recovery_MatchesActualDocxMediaAndAddsOnlyOneMissingImage()
        {
            using var zip = ZipFile.OpenRead(Path.Combine(AppContext.BaseDirectory, "Resources", "test.docx"));
            office.OriginalData = zip.Entries.Where(e => e.FullName.StartsWith("word/media/")).Select(e =>
            {
                using var input = e.Open();
                using var copy = new MemoryStream();
                input.CopyTo(copy);
                return Convert.ToBase64String(copy.ToArray());
            }).ToArray();
            office.ExtraXml = "<Image format='png'><Data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=</Data></Image>";
            var book = new Notebook { Title = "Gap", OneNoteId = "book" };
            var result = new MdExportService().ExportNotebook(book);
            var note = result.Pages.Single();
            Assert.That(note.Metrics.ImagesExpected, Is.EqualTo(11));
            Assert.That(note.Metrics.ImagesReferenced, Is.EqualTo(10));
            Assert.That(note.Metrics.OriginalsRecovered, Is.EqualTo(1));
            Assert.That(note.Metrics.PdfFallbacks, Is.EqualTo(1));
            Assert.That(note.Notices, Has.Some.Contains("Appended 1"));
            Assert.That(note.Resources.Count(r => r.Type == "Image"), Is.EqualTo(11));
            Assert.That(File.ReadAllText(Path.Combine(book.ExportFolder, note.Path)).Split("[OneNote original]"), Has.Length.EqualTo(2));
        }

        [TestCase(false)]
        [TestCase(true)]
        public void Recovery_PairsWordReencodedImagesOnlyWhenTheVisualMatchIsUnique(bool ambiguous)
        {
            if (!OperatingSystem.IsWindows()) Assert.Ignore("Visual matching uses System.Drawing on Windows.");
            using var zip = ZipFile.OpenRead(Path.Combine(AppContext.BaseDirectory, "Resources", "test.docx"));
            byte[] Read(ZipArchiveEntry entry)
            {
                using var input = entry.Open();
                using var copy = new MemoryStream();
                input.CopyTo(copy);
                return copy.ToArray();
            }
            string Reencode(string name, double scale, long quality)
            {
                using var input = new MemoryStream(Read(zip.GetEntry($"word/media/{name}")));
                using var image = System.Drawing.Image.FromStream(input);
                using var resized = new System.Drawing.Bitmap(image, (int)(image.Width * scale), (int)(image.Height * scale));
                using var parameters = new System.Drawing.Imaging.EncoderParameters(1);
                parameters.Param[0] = new System.Drawing.Imaging.EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
                using var output = new MemoryStream();
                resized.Save(output, System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders()
                    .First(c => c.FormatID == System.Drawing.Imaging.ImageFormat.Jpeg.Guid), parameters);
                return Convert.ToBase64String(output.ToArray());
            }
            var originals = zip.Entries.Where(e => e.FullName.StartsWith("word/media/")).ToDictionary(e => e.Name, e => Convert.ToBase64String(Read(e)));
            originals["image1.jpg"] = Reencode("image1.jpg", 1, 90);
            originals["image3.jpg"] = Reencode("image3.jpg", 0.75, 90);
            if (ambiguous) originals["copy.jpg"] = Reencode("image1.jpg", 0.9, 85);
            office.OriginalData = [.. originals.Values];
            office.ExtraXml = "<Image format='png'><Data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=</Data></Image>";
            var book = new Notebook { Title = "Reencoded", OneNoteId = "book" };
            var note = new MdExportService().ExportNotebook(book).Pages.Single();
            if (ambiguous)
            {
                Assert.That(note.Issues, Has.Some.Contains("OneNote=12, exported references=10"));
                Assert.That(note.Metrics.OriginalsRecovered, Is.EqualTo(4));
            }
            else
            {
                Assert.That(note.Issues, Is.Empty);
                Assert.That(note.Metrics.OriginalsRecovered, Is.EqualTo(1));
                Assert.That(note.Notices, Has.Some.Contains("Matched 2 re-encoded"));
                Assert.That(note.Notices, Has.Some.Contains("Appended 1"));
            }
        }

        [TestCase(false)]
        [TestCase(true)]
        public void Retry_OnlyPublishesFlaggedIdAndPreservesHealthyLinkTargetAndBackup(bool legacy)
        {
            office.PageCount = 2;
            office.AddLinkedContent = true;
            office.ExtraXml = "<InsertedFile preferredName='file[1].txt'><Data>AQID</Data></InsertedFile>";
            office.BrokenPage = "p2";
            var book = new Notebook { Title = "Retry", OneNoteId = "book" };
            var first = new MdExportService(portable: !legacy).ExportNotebook(book);
            Assert.That(first.PagesOnError, Is.EqualTo(1));
            var output = book.ExportFolder;
            var session = book.SessionFolder;
            var summary = Path.Combine(session, "export-summary.json");
            var healthy = Path.Combine(output, first.Pages[0].Path);
            var flagged = Path.Combine(output, first.Pages[1].Path);
            var before = File.ReadAllBytes(flagged);
            var unchanged = File.ReadAllBytes(healthy);
            var resources = Directory.GetFiles(Path.Combine(output, "resources"));
            if (legacy)
            {
                var old = JsonNode.Parse(File.ReadAllText(summary)).AsObject();
                foreach (var key in new[] { "NotebookId", "NotebookTitle", "Format", "ResourceTotalsFromOriginalExport" })
                    old.Remove(key);
                foreach (var page in old["Pages"].AsArray())
                {
                    foreach (var key in new[] { "Sha256", "Notices", "Metrics", "Resources" }) page.AsObject().Remove(key);
                    page["Path"] = page["Path"].ToString().Replace('/', '\\');
                }
                File.WriteAllText(summary, old.ToJsonString());
            }
            var initialReport = File.ReadAllBytes(summary);
            office.BrokenPage = null;
            office.PublishedIds.Clear();
            office.ReadIds.Clear();
            var retry = new RetrySession(legacy ? session : summary);
            var result = retry.Run([book]);
            Assert.That(office.PublishedIds, Is.EqualTo(new[] { "p2" }));
            Assert.That(office.ReadIds, Is.EqualTo(new[] { "p2" }));
            Assert.That(result.Complete, Is.True, string.Join("\n", result.Issues));
            Assert.That(result.ResourceTotalsFromOriginalExport, Is.EqualTo(legacy));
            Assert.That(File.ReadAllBytes(healthy), Is.EqualTo(unchanged));
            Assert.That(File.ReadAllBytes(Path.Combine(retry.Staging, "backup", "output", first.Pages[1].Path)), Is.EqualTo(before));
            Assert.That(File.ReadAllBytes(Path.Combine(retry.Staging, "backup", "export-summary.json")), Is.EqualTo(initialReport));
            Assert.That(File.ReadAllText(flagged), Does.Contain(legacy
                ? "[[Retry/Group/Section/Long text|Return]]" : "[Return](Long%20text.md)"));
            var saved = JsonSerializer.Deserialize<NotebookExportResult>(File.ReadAllText(summary));
            Assert.That(saved.Pages[1].Id, Is.EqualTo(first.Pages[1].Id));
            Assert.That(saved.Pages[1].Sha256, Is.EqualTo(ExportServiceBase.FileHash(flagged)));
            Assert.That(Directory.GetFiles(Path.Combine(output, "resources")), Is.EquivalentTo(resources));
            Assert.That(saved.Pages[1].Metrics.ReusedResources, Is.EqualTo(saved.Pages[1].Resources.Count).And.GreaterThan(0));
            foreach (var resource in saved.Pages[1].Resources)
                Assert.That(ExportServiceBase.FileHash(Path.Combine(output, resource.Path)), Is.EqualTo(resource.Sha256));
            Assert.Throws<InvalidDataException>(() => new RetrySession(session));
        }

        [Test]
        public void Retry_DoesNotOverwriteUnresolvedOrLocallyEditedPages()
        {
            office.PageCount = 3;
            office.AddLinkedContent = true;
            var book = new Notebook { Title = "Partial", OneNoteId = "book" };
            var original = new MdExportService().ExportNotebook(book);
            var session = book.SessionFolder;
            var paths = original.Pages.Select(p => Path.Combine(book.ExportFolder, p.Path)).ToArray();
            File.AppendAllText(paths[2], "local edits");
            var hashes = paths.Select(ExportServiceBase.FileHash).ToArray();
            office.ExtraXml = "<InsertedFile preferredName='file[1].txt'><Data>AQID</Data></InsertedFile>";
            office.BrokenPage = "p2";
            var candidate = new RetrySession(session, "2,3");
            Assert.That(candidate.Run([book]).Complete, Is.False);
            Assert.That(paths.Select(ExportServiceBase.FileHash), Is.EqualTo(hashes));
            var result = new RetrySession(session).Run([book]);
            Assert.That(result.PagesOnError, Is.EqualTo(2));
            Assert.That(result.Complete, Is.False);
            Assert.That(ExportServiceBase.FileHash(paths[0]), Is.Not.EqualTo(hashes[0]));
            Assert.That(paths.Skip(1).Select(ExportServiceBase.FileHash), Is.EqualTo(hashes.Skip(1)));
        }

        [TestCase("<InsertedFile preferredName='original.txt'><Data>AQID</Data></InsertedFile>")]
        [TestCase("<InsertedFile preferredName='missing.txt'/>")]
        public void Retry_RejectsMediaRegressionEvenWhenTheNewConversionIsClean(string attachment)
        {
            office.ExtraXml = attachment;
            var book = new Notebook { Title = "Missing", OneNoteId = "book" };
            var first = new MdExportService().ExportNotebook(book);
            var note = Path.Combine(book.ExportFolder, first.Pages.Single().Path);
            var retry = new RetrySession(book.SessionFolder);
            office.ExtraXml = "";
            Assert.That(retry.Run([book]).Complete, Is.False);
            Assert.That(ExportServiceBase.FileHash(note), Is.EqualTo(first.Pages.Single().Sha256));
            Assert.That(File.ReadAllText(Path.Combine(retry.Staging, "export-summary.json")), Does.Contain("fewer media"));
        }

        [TestCase(null, false)]
        [TestCase("Other.xlsx", false)]
        [TestCase("Budget.xlsx", false)]
        [TestCase("Other.xlsx", true)]
        [TestCase("Budget.xlsx", true)]
        public void Retry_RequiresTheOriginalWorkbookEvenIfThePlaceholderDisappears(string replacement, bool legacy)
        {
            office.AddLinkedContent = true;
            office.Placeholder = "Budget.xlsx";
            office.OriginalData = [];
            var book = new Notebook { Title = "Workbook", OneNoteId = "book" };
            var original = new MdExportService().ExportNotebook(book);
            var session = book.SessionFolder;
            var output = book.ExportFolder;
            var old = original.Pages.Single();
            Assert.That(old.Issues, Does.Contain("Unresolved attachment placeholder."));
            Assert.That(old.Metrics.FilesExpected, Is.Zero);
            Assert.That(old.Metrics.ImagesExpected, Is.Zero);
            Assert.That(old.Metrics.ImagesReferenced, Is.EqualTo(10));
            Assert.That(office.ReadIds, Has.Count.EqualTo(2));
            if (legacy)
            {
                original.Pages[0] = old with { Metrics = null, Resources = null };
                File.WriteAllText(Path.Combine(session, "export-summary.json"), JsonSerializer.Serialize(original));
            }

            office.AddLinkedContent = replacement != null;
            office.Placeholder = replacement;
            office.OriginalData = null;
            if (replacement != null)
                office.ExtraXml = $"<InsertedFile preferredName='{replacement}'><Data>AQID</Data></InsertedFile>";
            var retry = new RetrySession(session);
            var result = retry.Run([book]);
            var path = Path.Combine(output, old.Path);
            if (replacement == "Budget.xlsx")
            {
                Assert.That(result.Complete, Is.True, string.Join("\n", result.Issues));
                Assert.That(File.ReadAllText(path), Does.Contain("[Budget.xlsx]("));
                Assert.That(ExportServiceBase.FileHash(Path.Combine(retry.Staging, "backup", "output", old.Path)), Is.EqualTo(old.Sha256));
                Assert.That(new RetrySession(session, mode: RetrySession.Mode.Inspect).Audit(), Is.Zero);
            }
            else
            {
                Assert.That(result.Complete, Is.False);
                Assert.That(File.ReadAllText(Path.Combine(retry.Staging, "export-summary.json")), Does.Contain("original attachment placeholders"));
                Assert.That(ExportServiceBase.FileHash(path), Is.EqualTo(old.Sha256));
            }
        }

        [Test]
        public void Retry_RejectsDroppedWorkbookPreviewsEvenWhenTheSourceCountWasZero()
        {
            office.AddLinkedContent = true;
            office.Placeholder = "Budget.xlsx";
            office.OriginalData = [];
            var book = new Notebook { Title = "Workbook", OneNoteId = "book" };
            var first = new MdExportService().ExportNotebook(book);
            var old = first.Pages.Single();
            var retry = new RetrySession(book.SessionFolder);
            var candidate = new Page(new Section(book)) { OneNoteId = old.OneNoteId, ImageReferences = 9 };
            candidate.Attachements.Add(new Attachement(candidate)
                { Type = AttachementType.File, OneNotePreferredFileName = office.Placeholder });
            retry.CheckMediaCounts(candidate);
            Assert.That(candidate.Issues.Single(), Does.Contain("fewer image references").And.Contain("9/10"));
        }

        [TestCase("![still used]({0}/a{1} \"title\")")]
        [TestCase("![still used]({0}/%61{1} \"title\")")]
        [TestCase("<img src=\"{0}/&#x61;{1}\">")]
        public void Retry_MovesResourcesThatOnlyReplacedNotesUsedIntoItsBackup(string survivingLink)
        {
            office.PageCount = 2;
            office.BrokenPage = "p2";
            var book = new Notebook { Title = "Orphans", OneNoteId = "book" };
            var first = new MdExportService().ExportNotebook(book);
            var session = book.SessionFolder;
            var summary = Path.Combine(session, "export-summary.json");
            var resources = Path.Combine(book.ExportFolder, "resources");
            var healthy = Path.Combine(book.ExportFolder, first.Pages[0].Path);
            var flagged = Path.Combine(book.ExportFolder, first.Pages[1].Path);
            var link = Path.GetRelativePath(Path.GetDirectoryName(flagged), resources).Replace('\\', '/');
            var kept = Directory.GetFiles(resources);
            string Add(string extension)
            {
                var file = Path.Combine(resources, Guid.NewGuid().ToString("N") + extension);
                File.Copy(kept[0], file);
                return Path.GetFileName(file);
            }
            var duplicate = Add(".jpg");
            var pdf = Add(".pdf");
            const string shared = "abcdef0123456789abcdef0123456789.png";
            File.Copy(kept[0], Path.Combine(resources, shared));
            File.AppendAllText(flagged, $"\n![](<{link}/{duplicate}>)\n![]({link}/{shared})\n");
            File.AppendAllText(healthy, "\n" + string.Format(survivingLink, link, shared[1..]) + "\n");
            var earlier = Path.Combine(session, $"retry-{Guid.NewGuid():N}", "backup", "output", first.Pages[1].Path);
            Directory.CreateDirectory(Path.GetDirectoryName(earlier));
            File.WriteAllText(earlier, $"[PDF]({link}/{pdf})");
            var report = JsonNode.Parse(File.ReadAllText(summary));
            report["Pages"][1]["Sha256"] = ExportServiceBase.FileHash(flagged);
            File.WriteAllText(summary, report.ToJsonString());
            office.BrokenPage = null;

            var interrupted = new RetrySession(session);
            File.AppendAllText(summary, "\n");
            Assert.Throws<InvalidDataException>(() => interrupted.Run([book]));
            Assert.That(Directory.GetFiles(resources).Select(Path.GetFileName),
                Is.EquivalentTo(kept.Select(Path.GetFileName).Concat([duplicate, pdf, shared])));

            var retry = new RetrySession(session);
            var result = retry.Run([book]);
            Assert.That(result.Complete, Is.True, string.Join("\n", result.Issues));
            Assert.That(result.Pages[1].Metrics.ReusedResources, Is.EqualTo(result.Pages[1].Resources.Count).And.GreaterThan(0));
            Assert.That(Directory.GetFiles(resources).Select(Path.GetFileName),
                Is.EquivalentTo(kept.Select(Path.GetFileName).Append(shared)));
            Assert.That(Directory.GetFiles(Path.Combine(retry.Staging, "backup", "output", "resources")).Select(Path.GetFileName),
                Is.EquivalentTo(new[] { duplicate, pdf }));
        }

        [Test]
        public void Retry_RollsBackNewResourcesAndReplacedNotesIfSummaryChanges()
        {
            office.BrokenPage = "p1";
            var book = new Notebook { Title = "Interrupted", OneNoteId = "book" };
            var export = new MdExportService().ExportNotebook(book);
            var note = Path.Combine(book.ExportFolder, export.Pages.Single().Path);
            var resources = Path.Combine(book.ExportFolder, "resources");
            var files = Directory.GetFiles(resources);
            var session = book.SessionFolder;
            var retry = new RetrySession(session);
            office.BrokenPage = null;
            office.AddLinkedContent = true;
            office.ExtraXml = "<InsertedFile preferredName='file[1].txt'><Data>AQID</Data></InsertedFile>";
            var summary = Path.Combine(session, "export-summary.json");
            File.AppendAllText(summary, "\n");
            var modifiedHash = ExportServiceBase.FileHash(summary);
            Assert.Throws<InvalidDataException>(() => retry.Run([book]));
            Assert.That(ExportServiceBase.FileHash(note), Is.EqualTo(export.Pages[0].Sha256));
            Assert.That(ExportServiceBase.FileHash(summary), Is.EqualTo(modifiedHash));
            Assert.That(Directory.GetFiles(resources), Is.EquivalentTo(files));
        }

        [Test]
        public void Retry_RejectsRawTraversalAndDuplicateSourceIdsBeforePublishing()
        {
            office.BrokenPage = "p1";
            office.PageCount = 2;
            var book = new Notebook { Title = "Guard", OneNoteId = "book" };
            new JoplinExportService().ExportNotebook(book);
            Assert.Throws<InvalidDataException>(() => new RetrySession(book.SessionFolder));
            var result = new MdExportService().ExportNotebook(book);
            var summary = Path.Combine(book.SessionFolder, "export-summary.json");
            Assert.Throws<InvalidDataException>(() => new RetrySession(summary, "2"));
            var p = result.Pages[1];
            result.Pages[1] = p with { Path = @"Guard\..\..\escape.md" };
            File.WriteAllText(summary, JsonSerializer.Serialize(result));
            Assert.Throws<InvalidDataException>(() => new RetrySession(summary));
            result.Pages[1] = p with { OneNoteId = "p1" };
            File.WriteAllText(summary, JsonSerializer.Serialize(result));
            Assert.Throws<InvalidDataException>(() => new RetrySession(summary));
        }

        [Test]
        public void OfflineRetry_PreviewReadsOnlyAndMergeUsesBackupsAndOriginalSlots()
        {
            var (source, page) = OfflineFixture();
            var original = Path.Combine(root, "output", page.Path);
            var candidate = Path.Combine(source, "output", page.Path);
            var before = File.ReadAllText(original);
            var files = Directory.GetFiles(root, "*", SearchOption.AllDirectories).Order().ToArray();
            var hashes = files.Select(ExportServiceBase.FileHash).ToArray();
            var retry = new RetrySession(root, "1");
            Assert.That(retry.Offline(Path.GetFileName(source), true).Complete, Is.True);
            Assert.That(Directory.GetFiles(root, "*", SearchOption.AllDirectories).Order(), Is.EqualTo(files));
            Assert.That(files.Select(ExportServiceBase.FileHash), Is.EqualTo(hashes));
            Assert.That(Directory.Exists(retry.Staging), Is.False);
            var result = retry.Offline(source, false);
            Assert.That(result.Complete, Is.True);
            Assert.That(office.ReadIds, Is.Empty);
            var saved = Path.Combine(retry.Staging, "backup");
            Assert.That(File.ReadAllText(Path.Combine(saved, "output", page.Path)), Is.EqualTo(before));
            Assert.That(File.Exists(Path.Combine(saved, "export-summary.json")), Is.True);
            Assert.That(ExportServiceBase.FileHash(candidate), Is.EqualTo(page.Sha256));
            var fixedText = File.ReadAllText(original);
            Assert.That(fixedText, Does.Contain("`<img src=\"./media/example.png\">`")
                .And.Contain($"before ![&#96;detail&#96;](../{page.Resources[2].Path.Replace('\\', '/')}) after")
                .And.Not.Contain("OneNote original").And.Not.Contain("./media/image2.png"));
            var current = result.Pages.Single();
            Assert.That(current.Sha256, Is.EqualTo(ExportServiceBase.FileHash(original)));
            Assert.That(current.Metrics.ImagesReferenced, Is.EqualTo(3));
            Assert.That(current.Metrics.OriginalsRecovered, Is.EqualTo(1));
            foreach (var resource in current.Resources)
            {
                Assert.That(fixedText, Does.Contain(resource.Id));
                Assert.That(ExportServiceBase.FileHash(Path.Combine(root, "output", resource.Path)), Is.EqualTo(resource.Sha256));
            }
        }

        [TestCase("order")]
        [TestCase("candidate")]
        [TestCase("resource")]
        [TestCase("position")]
        [TestCase("edited")]
        [TestCase("unknown warning")]
        public void OfflineRetry_BlocksUnverifiedEvidenceWithoutReplacingOriginal(string failure)
        {
            var (source, page) = OfflineFixture(failure);
            var note = Path.Combine(root, "output", page.Path);
            var original = ExportServiceBase.FileHash(note);
            if (failure == "candidate") File.AppendAllText(Path.Combine(source, "output", page.Path), "edit");
            if (failure == "resource") File.AppendAllText(Path.Combine(source, "output", page.Resources[2].Path), "bad");
            if (failure == "edited") File.SetLastWriteTimeUtc(note, DateTime.UtcNow.AddMinutes(5));
            var retry = new RetrySession(root);
            Assert.That(retry.Offline(source, true).PagesOnError, Is.EqualTo(1));
            Assert.That(retry.Offline(source, false).Complete, Is.False);
            Assert.That(Directory.Exists(retry.Staging), Is.False);
            Assert.That(ExportServiceBase.FileHash(note), Is.EqualTo(original));
        }

        [TestCase(null)]
        [TestCase("tampered backup")]
        [TestCase("changed report")]
        [TestCase("edited note")]
        public void OfflineRetry_RequiresExplicitPageAndExactBackupForPreviouslyAppendedOriginal(string failure)
        {
            var (source, page) = OfflineFixture();
            var note = Path.Combine(root, "output", page.Path);
            var backup = Path.Combine(source, "backup", "output", page.Path);
            Directory.CreateDirectory(Path.GetDirectoryName(backup));
            File.Move(note, backup);
            var later = Path.Combine(root, $"retry-{Guid.NewGuid():N}", "backup", "output", "resources");
            Directory.CreateDirectory(later);
            var name = $"{Guid.NewGuid():N}.png";
            File.WriteAllText(backup, File.ReadAllText(backup).Replace(
                $"![OneNote original](../resources/{page.Resources[1].Id}.png)", $"![OneNote original](../resources/{name})"));
            File.Copy(Path.Combine(root, "output", page.Resources[1].Path), Path.Combine(later, name));
            if (failure == "tampered backup") File.AppendAllText(Path.Combine(later, name), "other");

            var candidate = Path.Combine(source, "output", page.Path);
            File.WriteAllText(note, File.ReadAllText(candidate).Replace("[OneNote original]", "![OneNote original]"));
            File.Delete(candidate);
            var pdf = page.Resources.Last().Path;
            File.Move(Path.Combine(source, "output", pdf), Path.Combine(root, "output", pdf));
            var merged = page with
            {
                Issues = [], Notices = ["Appended 1 unmatched original image(s); check placement against the PDF."],
                Sha256 = ExportServiceBase.FileHash(note)
            };
            var report = new NotebookExportResult
            {
                NotebookId = "book", Format = "markdown", Pages = [merged], PagesExpected = 1, PagesWritten = 1
            };
            File.WriteAllText(Path.Combine(root, "export-summary.json"), JsonSerializer.Serialize(report));
            if (failure == "changed report") report.Pages[0] = merged with { Sha256 = "changed" };
            File.WriteAllText(Path.Combine(source, "export-summary.json"), JsonSerializer.Serialize(report));
            if (failure == "edited note") File.AppendAllText(note, "edit");
            var before = File.ReadAllText(note);
            Assert.Throws<InvalidDataException>(() => new RetrySession(root, "1"));
            Assert.Throws<InvalidDataException>(() => new RetrySession(root, mode: RetrySession.Mode.Offline));
            var retry = new RetrySession(root, "1", RetrySession.Mode.Offline);
            Assert.That(retry.Offline(source, true).Complete, Is.EqualTo(failure == null));
            Assert.That(File.ReadAllText(note), Is.EqualTo(before));
            var result = retry.Offline(source, false);
            Assert.That(result.Complete, Is.EqualTo(failure == null));
            if (failure != null)
            {
                Assert.That(File.ReadAllText(note), Is.EqualTo(before));
                Assert.That(Directory.Exists(retry.Staging), Is.False);
                return;
            }
            Assert.That(result.Pages.Single().Metrics.ImagesReferenced, Is.EqualTo(3));
            Assert.That(result.Pages.Single().Notices, Has.None.StartsWith("Appended"));
            Assert.That(File.ReadAllText(note), Does.Not.Contain("[OneNote original]").And.Not.Contain("./media/image2.png")
                .And.Contain($"before ![&#96;detail&#96;](../resources/{page.Resources[2].Id}.png) after"));
            Assert.That(File.ReadAllText(Path.Combine(retry.Staging, "backup", "output", page.Path)), Is.EqualTo(before));
            Assert.That(new RetrySession(root, mode: RetrySession.Mode.Inspect).Audit(), Is.Zero);
            Assert.Throws<InvalidDataException>(() => new RetrySession(root, "1", RetrySession.Mode.Offline));
        }

        [Test]
        public void OfflineRetry_RollsBackNoteAndNewPdfWhenOldResourceCannotBeBackedUp()
        {
            var (source, _) = OfflineFixture();
            var summary = Path.Combine(root, "export-summary.json");
            var before = ExportServiceBase.FileHash(summary);
            var output = Path.Combine(root, "output");
            var files = Directory.GetFiles(output, "*", SearchOption.AllDirectories).Order().ToArray();
            var hashes = files.Select(ExportServiceBase.FileHash).ToArray();
            var retry = new RetrySession(root);
            var previousPdf = files.Single(path => path.EndsWith(".pdf"));
            var conflict = Path.Combine(retry.Staging, "backup", "output", Path.GetRelativePath(output, previousPdf));
            Directory.CreateDirectory(Path.GetDirectoryName(conflict));
            File.WriteAllText(conflict, "do not overwrite");
            Assert.Throws<IOException>(() => retry.Offline(source, false));
            Assert.That(ExportServiceBase.FileHash(summary), Is.EqualTo(before));
            Assert.That(Directory.GetFiles(output, "*", SearchOption.AllDirectories).Order(), Is.EqualTo(files));
            Assert.That(files.Select(ExportServiceBase.FileHash), Is.EqualTo(hashes));
            Assert.That(File.ReadAllText(conflict), Is.EqualTo("do not overwrite"));
        }

        [TestCase(null)]
        [TestCase("body")]
        [TestCase("other transformation")]
        [TestCase("truncated PDF")]
        [TestCase("wrong image count")]
        [TestCase("PDF in code")]
        public void OfflineRetry_StylingOnlyNeedsIdenticalBodyVerifiedMediaAndPdf(string failure)
        {
            var (source, page) = OfflineFixture();
            var image = page.Resources[0];
            var pdf = page.Resources.Last();
            var file = Path.Combine(root, "output", page.Path);
            var candidate = Path.Combine(source, "output", page.Path);
            var text = $"Original ![image](../resources/{image.Id}.png)";
            if (failure == "PDF in code") text += "\n```\n";
            File.WriteAllText(file, text);
            File.WriteAllText(candidate, (failure == "body" ? "different " : "") + text +
                $"\n\n[OneNote page (PDF)](../resources/{pdf.Id}.pdf)\n");
            if (failure == "truncated PDF")
            {
                var path = Path.Combine(source, "output", pdf.Path);
                File.WriteAllText(path, "%PDF-1.7");
                pdf = pdf with { Sha256 = ExportServiceBase.FileHash(path) };
            }
            const string issue = "XML preprocessing failed, publishing the original page: 0x80042001";
            var original = page with { Issues = [issue], Sha256 = null, Metrics = null, Resources = [] };
            var attempt = original with
            {
                Notices = [failure == "other transformation" ? "OneNote rejected XML (0x80042001) through tags."
                    : "OneNote rejected XML (0x80042001) through styling."],
                Resources = [image, pdf], Sha256 = ExportServiceBase.FileHash(candidate),
                Metrics = new PageMetrics(failure == "wrong image count" ? 2 : 1, 1, 0, 0, 1, 0, 0, 0, 0, 1)
            };
            foreach (var (dir, entry) in new[] { (root, original), (source, attempt) })
                File.WriteAllText(Path.Combine(dir, "export-summary.json"), JsonSerializer.Serialize(new NotebookExportResult
                {
                    Format = "markdown", NotebookId = "book", PagesExpected = 1, PagesWritten = 1,
                    PagesOnError = 1, Pages = [entry], Issues = [$"p1 (note): {issue}"]
                }));
            var retry = new RetrySession(root);
            Assert.That(retry.Offline(source, true).Complete, Is.EqualTo(failure == null));
            Assert.That(File.ReadAllText(file), Is.EqualTo(text));
            var result = retry.Offline(source, false);
            Assert.That(result.Complete, Is.EqualTo(failure == null));
            Assert.That(File.Exists(Path.Combine(root, "output", pdf.Path)), Is.EqualTo(failure == null));
            Assert.That(File.ReadAllText(file), Is.EqualTo(failure == null ? File.ReadAllText(candidate) : text));
            if (failure == null)
            {
                Assert.That(result.Pages.Single().Notices, Has.Some.Contains("Colours"));
                Assert.That(File.ReadAllText(Path.Combine(retry.Staging, "backup", "output", page.Path)), Is.EqualTo(text));
            }
        }

        [Test]
        public void OfflineRetry_RejectsDifferentSessionsAndRaw()
        {
            var (source, _) = OfflineFixture();
            var retry = new RetrySession(root);
            Assert.Throws<InvalidDataException>(() => retry.Offline(Path.Combine(root, "..", Path.GetFileName(source)), true));
            var summary = Path.Combine(source, "export-summary.json");
            var report = JsonSerializer.Deserialize<NotebookExportResult>(File.ReadAllText(summary));
            report.NotebookId = "other";
            File.WriteAllText(summary, JsonSerializer.Serialize(report));
            Assert.Throws<InvalidDataException>(() => retry.Offline(source, false));
            report.Format = "joplin";
            report.NotebookId = "book";
            File.WriteAllText(summary, JsonSerializer.Serialize(report));
            Assert.Throws<InvalidDataException>(() => retry.Offline(source, false));
            Assert.That(Directory.Exists(retry.Staging), Is.False);
        }

        private (string Source, ExportedPage Page) OfflineFixture(string failure = "")
        {
            var source = Path.Combine(root, $"retry-{Guid.NewGuid():N}");
            foreach (var directory in new[] { root, source })
            {
                Directory.CreateDirectory(Path.Combine(directory, "output", "book"));
                Directory.CreateDirectory(Path.Combine(directory, "output", "resources"));
            }
            ExportedResource Resource(string name, byte[] bytes, bool preview = false)
            {
                var id = Guid.NewGuid().ToString("N");
                var path = Path.Combine("resources", id + Path.GetExtension(name));
                var file = Path.Combine(source, "output", path);
                File.WriteAllBytes(file, bytes);
                if (!preview) File.Copy(file, Path.Combine(root, "output", path));
                return new(id, preview ? "Preview" : "Image", name, path, ExportServiceBase.FileHash(file));
            }
            var first = Resource("image1.png", Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAAAGUlEQVR4nGNkYGhgIAUwkaR6VMOohiGlAQC6nwCgXe7drgAAAABJRU5ErkJggg=="));
            var last = Resource("image3.png", Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAAAGElEQVR4nGNkaGAgCTCRpnxUw6iGoaQBALsfAKDg6Y6zAAAAAElFTkSuQmCC"));
            var missing = Resource("original.png", Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAAAF0lEQVR4nGP8z0AaYCJR/aiGUQ1DSAMAQC4BH2bjRnMAAAAASUVORK5CYII="));
            var pdf = Resource("candidate.pdf", "%PDF-1.7\n%%EOF"u8.ToArray(), true);
            var previousPdf = $"resources/{Guid.NewGuid():N}.pdf";
            File.WriteAllText(Path.Combine(root, "output", previousPdf), "%PDF-1.6\n%%EOF");
            static string Url(ExportedResource r) => "../" + r.Path.Replace('\\', '/');
            var body = $"`<img src=\"./media/example.png\">`\n![first]({Url(first)})\nbefore " +
                (failure == "position" ? "" : "<img src=\"./media/image2.png\" alt=\"`detail`\" />") +
                $" after\n![last]({Url(last)})";
            var ordered = failure == "order" ? new[] { last, missing, first } : new[] { first, missing, last };
            var issue = failure == "unknown warning" ? "XML preprocessing failed" : "Image mismatch or invalid media: OneNote=3, exported references=2.";
            var old = new ExportedPage(Guid.NewGuid().ToString("N"), "p1", "note", "author", Path.Combine("book", "note.md"),
                DateTime.UnixEpoch, DateTime.UnixEpoch, [], [issue]);
            File.WriteAllText(Path.Combine(root, "output", old.Path), body +
                string.Concat(ordered.Select(r => $"\n\n![OneNote original]({Url(r)})\n")) + $"\n\n[OneNote page (PDF)](../{previousPdf})\n");
            var candidate = Path.Combine(source, "output", old.Path);
            File.WriteAllText(candidate, body + $"\n\n[OneNote original]({Url(missing)})\n\n\n[OneNote page (PDF)]({Url(pdf)})\n");
            var page = old with
            {
                Sha256 = ExportServiceBase.FileHash(candidate), Resources = [first, last, missing, pdf],
                Metrics = new PageMetrics(3, 2, 1, 0, 1, 0, 0, 0, 0, 3)
            };
            void Save(string directory, ExportedPage entry) => File.WriteAllText(Path.Combine(directory, "export-summary.json"),
                JsonSerializer.Serialize(new NotebookExportResult
                {
                    NotebookId = "book", Format = "markdown", Pages = [entry], PagesExpected = 1,
                    PagesWritten = 1, PagesOnError = 1, Issues = [$"p1 (note): {issue}"]
                }));
            Save(root, old);
            Save(source, page);
            return (source, page);
        }

        [Test]
        public void LargeSection_PlansDistinctPathsForTruncatedAndRepeatedTitles()
        {
            var book = new Notebook { Title = "Book", ExportFolder = root };
            var section = new Section(book) { Title = "S" };
            var pages = Enumerable.Range(0, 10000)
                .Select(i => new Page(section) { Title = new string('X', 60) + i }).ToList();
            section.Childs.AddRange(pages);
            new MdExportService().PrepareStructure(book, [section], pages);
            Assert.That(pages.Select(p => p.OverridePageFilePath).Distinct(StringComparer.OrdinalIgnoreCase).Count(),
                Is.EqualTo(pages.Count));
            Assert.That(pages.Last().OverridePageFilePath, Does.EndWith("-9999.md"));
        }

        [Test]
        public void Export_ReportsTemporaryImagePathsInFinalMarkdownEvenWhenCountsMatch()
        {
            var book = new Notebook { Title = "Audit", OneNoteId = "book" };
            var result = new ResidualImages().ExportNotebook(book);
            var page = result.Pages.Single();
            Assert.That(page.Metrics.ImagesExpected, Is.EqualTo(page.Metrics.ImagesReferenced));
            Assert.That(result.Complete, Is.False);
            Assert.That(page.Issues, Is.EquivalentTo(new[]
            {
                "Unresolved Pandoc image: ./media/image55.jpg",
                "Unresolved Pandoc image: media/image3.png"
            }));
        }

        private sealed class ResidualImages : MdExportService
        {
            protected override string FinalizePageMdPostProcessing(Page page, string md) =>
                base.FinalizePageMdPostProcessing(page, md) + """

                <img src="./media/image55.jpg" alt="a `term` > 0">
                ![missing](media/image3.png)
                `![example](media/image4.png)`
                \<img src="./media/image5.png" /\>
                \![escaped](./media/image6.png)
                ```
                <img src="./media/image7.png">
                ```
                """;
        }

        [Test]
        public void Audit_ScansUnflaggedLegacyNotesWithoutWritingOrFollowingCodeExamples()
        {
            var (_, page) = OfflineFixture();
            var summary = Path.Combine(root, "export-summary.json");
            var image = page.Resources.First();
            var path = Path.Combine(root, "output", page.Path);
            var legacy = page with { Issues = [], Resources = [], Metrics = null, Sha256 = null };
            File.WriteAllText(summary, JsonSerializer.Serialize(new NotebookExportResult
            {
                Format = "md", Pages = [legacy], PagesExpected = 1, PagesWritten = 1
            }));
            var text = $"![image](../resources/{image.Id}.png)\n`![example](./media/image2.png)`\n" +
                "\\<img src='media/image3.jpg' /\\>\n~~~\n<img src='media/image4.jpg'>\n~~~\n";
            File.WriteAllText(path, text);
            var audit = new RetrySession(root, mode: RetrySession.Mode.Inspect);
            var files = Directory.GetFiles(root, "*", SearchOption.AllDirectories).Order().ToArray();
            var before = files.Select(ExportServiceBase.FileHash).ToArray();
            Assert.That(audit.Audit(), Is.Zero);
            Assert.That(Directory.GetFiles(root, "*", SearchOption.AllDirectories).Order(), Is.EqualTo(files));
            Assert.That(files.Select(ExportServiceBase.FileHash), Is.EqualTo(before));
            Assert.That(Directory.Exists(audit.Staging), Is.False);
            Assert.That(office.ReadIds, Is.Empty);
            File.WriteAllText(path, text + "<img alt='`old` > new' src='./media/image5.jpg'>");
            Assert.That(audit.Audit(), Is.EqualTo(3));
            File.WriteAllText(path, text + $"[PDF](../resources/{Guid.NewGuid():N}.pdf)");
            Assert.That(audit.Audit(), Is.EqualTo(3));
            File.WriteAllText(path, text + "![outside](../../export-summary.json)");
            Assert.That(audit.Audit(), Is.EqualTo(3));
            File.Delete(path);
            Assert.That(audit.Audit(), Is.EqualTo(3));
        }

        [Test]
        public void Audit_ValidatesActualNoteAndResourceHashesInCleanReport()
        {
            office.AddLinkedContent = true;
            office.Placeholder = "README";
            office.ExtraXml = "<InsertedFile preferredName='README'><Data>AQID</Data></InsertedFile>";
            var book = new Notebook { Title = "Audit", OneNoteId = "book" };
            var result = new MdExportService().ExportNotebook(book);
            var audit = new RetrySession(book.SessionFolder, mode: RetrySession.Mode.Inspect);
            Assert.That(audit.Audit(), Is.Zero);
            var page = result.Pages.Single();
            var note = Path.Combine(book.ExportFolder, page.Path);
            var bytes = File.ReadAllBytes(note);
            File.AppendAllText(note, "edit");
            Assert.That(audit.Audit(), Is.EqualTo(3));
            File.WriteAllBytes(note, bytes);
            File.AppendAllText(Path.Combine(book.ExportFolder, page.Resources.First().Path), "tampered");
            Assert.That(audit.Audit(), Is.EqualTo(3));
        }

        private sealed class TestMarkdown(bool portable) : MdExportService(portable)
        {
            public string Link(Page source, Page target) => GetPageWikilink(source, target, "See");
        }

        public class FixtureOffice : DispatchProxy
        {
            public int PageCount { get; set; } = 1;
            public int Publications { get; private set; }
            public int ContentRevision { get; set; }
            public string ExtraXml { get; set; } = "";
            public string InitialContent { get; set; }
            public bool FailWord { get; set; }
            public bool AddLinkedContent { get; set; }
            public bool AcceptWithoutSeparator { get; set; }
            public System.Collections.Generic.List<string> Updates { get; } = [];
            public string Placeholder { get; set; } = "file[1].txt";
            public string BrokenPage { get; set; }
            public string[] OriginalData { get; set; }
            public System.Collections.Generic.List<string> ReadIds { get; } = [];
            public System.Collections.Generic.List<string> PublishedIds { get; } = [];

            private static void AddLinksAndMath(string path, string placeholder, string target = "p1")
            {
                using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
                void Edit(string name, Action<XElement> edit)
                {
                    using var stream = zip.GetEntry(name).Open();
                    var xml = XElement.Load(stream);
                    edit(xml);
                    stream.SetLength(0);
                    stream.Position = 0;
                    xml.Save(stream);
                }
                const string schema = "http://schemas.openxmlformats.org/";
                XNamespace w = schema + "wordprocessingml/2006/main";
                XNamespace m = schema + "officeDocument/2006/math";
                XNamespace r = schema + "officeDocument/2006/relationships";
                XElement Run(XNamespace ns, string text) => new XElement(ns + "r", new XElement(ns + "t", text));
                Edit("word/document.xml", doc => doc.Element(w + "body").AddFirst(
                    new XElement(w + "p", Run(w, $"<<{placeholder}>>")),
                    new XElement(w + "p", new XElement(w + "hyperlink", new XAttribute(r + "id", "reviewLink"), Run(w, "Return"))),
                    new XElement(w + "p", new XElement(m + "oMath", new XElement(m + "sSup",
                        new XElement(m + "e", Run(m, "x")), new XElement(m + "sup", Run(m, "2")))))));
                Edit("word/_rels/document.xml.rels", doc => doc.Add(new XElement(doc.Name.Namespace + "Relationship",
                    new XAttribute("Id", "reviewLink"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
                    new XAttribute("TargetMode", "External"), new XAttribute("Target", $"onenote:#Long&page-id=%7B{target}%7D"))));
            }

            protected override object Invoke(MethodInfo method, object[] args)
            {
                const string dates = "dateTime='2025-02-03T15:05:06Z' lastModifiedTime='2025-02-04T15:05:06Z'";
                switch (method.Name)
                {
                    case "GetHierarchy":
                        args[2] = (string)args[0] == "book"
                            ? $"<Notebook><SectionGroup name='Group' ID='g' {dates}><Section name='Section' ID='s' {dates}/></SectionGroup></Notebook>"
                            : "<Section>" + string.Concat(Enumerable.Range(1, PageCount)
                                .Select(i => $"<Page ID='p{i}' name='Long text' pageLevel='1' {dates}/>")) + "</Section>";
                        break;
                    case "GetHyperlinkToObject":
                        args[2] = "onenote:#Long&page-id={" + args[0] + "}";
                        break;
                    case "GetPageContent":
                        ReadIds.Add((string)args[0]);
                        if (ReadIds.Count == 1 && InitialContent != null)
                        {
                            args[1] = InitialContent;
                            break;
                        }
                        args[1] = new XElement("Page", new XAttribute("ID", args[0]), new XAttribute("revision", ContentRevision),
                            new XAttribute("lastModifiedTime", "2025-02-04T15:05:06Z"),
                            XElement.Parse("<Extra>" + ExtraXml + "</Extra>"),
                            OriginalData?.Select(data => new XElement("Image", new XElement("Data", data))) ??
                            Enumerable.Range(0, 10).Select(_ => new XElement("Image"))).ToString();
                        break;
                    case "OpenHierarchy": args[2] = "temporary"; break;
                    case "CreateNewPage": args[1] = "clone"; break;
                    case "UpdatePageContent":
                        Updates.Add((string)args[0]);
                        if (AcceptWithoutSeparator && !Updates.Last().Contains("---")) break;
                        throw new COMException("0x80042001", unchecked((int)0x80042001));
                    case "CloseNotebook": break;
                    case "Publish":
                        PublishedIds.Add((string)args[0]);
                        Publications++;
                        if ((PublishFormat)args[2] == PublishFormat.pfPDF)
                            File.WriteAllText((string)args[1], "%PDF-1.7\n%%EOF");
                        else if (FailWord) throw new IOException("Word unavailable");
                        else
                        {
                            File.Copy(Path.Combine(AppContext.BaseDirectory, "Resources", "test.docx"), (string)args[1]);
                            if ((string)args[0] == BrokenPage) AddLinksAndMath((string)args[1], "more", "missing");
                            else if (AddLinkedContent) AddLinksAndMath((string)args[1], Placeholder);
                        }
                        break;
                    default:
                        throw new NotSupportedException(method.Name);
                }
                return null;
            }
        }
    }
}
