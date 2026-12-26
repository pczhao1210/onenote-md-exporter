using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using NUnit.Framework;

namespace alxnbl.OneNoteMdExporter.IntTests
{
    [Category("Office"), Platform("Win")]
    public abstract class ExportTests
    {
        protected string Work { get; private set; }

        [SetUp]
        public void CreateWorkDirectory() => Work = System.IO.Directory.CreateTempSubdirectory("OfficeExport-").FullName;

        [TearDown]
        public void CleanWorkDirectory() => System.IO.Directory.Delete(Work, true);

        public abstract void Image_SimpleImage();
    }
}
