using alxnbl.OneNoteMdExporter.IntTests.Helpers;
using NUnit.Framework;
using System;
using System.IO;
using System.Text.RegularExpressions;
using System.Linq;

namespace alxnbl.OneNoteMdExporter.IntTests
{
    public class JoplinExportTests : ExportTests
    {
        [SetUp]
        public void Setup()
        {
        }

        [Test]
        public override void Image_SimpleImage()
        {
            var res = TestHelper.RunExporter(Work, "2", "TestBloc", "Image", "Simple image");

            Assert.That(res.exitCode, Is.Zero, res.output);
            var note = Directory.GetFiles(res.folder, "*.md").Select(File.ReadAllText).Single(s => s.EndsWith("type_: 1"));
            var image = Regex.Match(note, @"!\[.*?\]\(:/([a-f0-9]{32})\)");
            Assert.That(image.Success, Is.True);
            Assert.That(Directory.GetFiles(Path.Combine(res.folder, "resources"), image.Groups[1].Value + ".*"), Has.Length.EqualTo(1));
        }
    }
}