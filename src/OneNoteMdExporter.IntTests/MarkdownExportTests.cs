using alxnbl.OneNoteMdExporter.IntTests.Helpers;
using NUnit.Framework;
using System.IO;
using System.Text.RegularExpressions;

namespace alxnbl.OneNoteMdExporter.IntTests
{
    public class MarkdownExportTests : ExportTests
    {
        [SetUp]
        public void Setup()
        {
        }

        [Test]
        public override void Image_SimpleImage()
        {
            var res = TestHelper.RunExporter(Work, "1", "TestBloc", "Image", "Simple image");
            Assert.That(res.exitCode, Is.Zero, res.output);
            var file = Path.Combine(res.folder, "TestBloc", "Image", "Simple image.md");
            var match = Regex.Match(File.ReadAllText(file), @"!\[.*?\]\(([^)]+)\)");
            Assert.That(match.Success, Is.True);
            Assert.That(File.Exists(Path.Combine(Path.GetDirectoryName(file), match.Groups[1].Value)), Is.True);
        }
    }
}