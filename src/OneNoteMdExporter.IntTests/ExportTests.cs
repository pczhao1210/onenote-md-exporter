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
        public abstract void Image_SimpleImage();
    }
}
