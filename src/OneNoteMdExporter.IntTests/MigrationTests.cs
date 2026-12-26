using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using alxnbl.OneNoteMdExporter.Services.Export;
using Microsoft.Office.Interop.OneNote;
using NUnit.Framework;
using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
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
            typeof(OneNoteApp).GetProperty(nameof(OneNoteApp.Instance)).SetValue(null, null);
            AppSettings.LoadAppSettings();
            AppSettings.Debug = false;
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

        private sealed class TestMarkdown(bool portable) : MdExportService(portable)
        {
            public string Link(Page source, Page target) => GetPageWikilink(source, target, "See");
        }

        public class FixtureOffice : DispatchProxy
        {
            protected override object Invoke(MethodInfo method, object[] args)
            {
                const string dates = "dateTime='2025-02-03T15:05:06Z' lastModifiedTime='2025-02-04T15:05:06Z'";
                switch (method.Name)
                {
                    case "GetHierarchy":
                        args[2] = (string)args[0] == "book"
                            ? $"<Notebook><SectionGroup name='Group' ID='g' {dates}><Section name='Section' ID='s' {dates}/></SectionGroup></Notebook>"
                            : $"<Section><Page ID='p' name='Long text' pageLevel='1' {dates}/></Section>";
                        break;
                    case "GetHyperlinkToObject":
                        args[2] = "onenote:#Long&page-id={1234}";
                        break;
                    case "GetPageContent":
                        args[1] = new XElement("Page", Enumerable.Range(0, 10).Select(_ => new XElement("Image"))).ToString();
                        break;
                    case "Publish":
                        File.Copy(Path.Combine(AppContext.BaseDirectory, "Resources", "test.docx"), (string)args[1]);
                        break;
                    default:
                        throw new NotSupportedException(method.Name);
                }
                return null;
            }
        }
    }
}
