using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace alxnbl.OneNoteMdExporter.Models
{
    public class NotebookExportResult
    {
        /// <summary>
        /// Contains the errorCode of the error that cause a crash during the export. Null if export ended correctly.
        /// </summary>
        public string NoteBookExportErrorCode { get; set; }

        /// <summary>
        /// Contains the error message the an error that cause a crash during the export. Null if export ended correctly.
        /// </summary>
        public string NoteBookExportErrorMessage { get; set; }

        /// <summary>
        /// Number of pages that fail to be exported
        /// </summary>
        public int PagesOnError { get; set; } = 0;
        public int PagesExpected { get; set; }
        public int PagesWritten { get; set; }
        public int ImagesExpected { get; set; }
        public int ImagesReferenced { get; set; }
        public int OriginalsRecovered { get; set; }
        public int PdfFallbacks { get; set; }
        public List<ExportedPage> Pages { get; } = [];
        public int FilesExpected { get; set; }
        public int FilesCopied { get; set; }
        public int InternalLinks { get; set; }
        public int ResumedPages { get; set; }
        public int ReusedResources { get; set; }
        public List<string> Issues { get; } = [];
        public bool Complete => NoteBookExportErrorCode == null && Issues.Count == 0
            && PagesOnError == 0 && PagesWritten == PagesExpected;
    }

    public record ExportedPage(string Id, string OneNoteId, string Title, string Author, string Path,
        DateTime Created, DateTime Updated, string[] Tags, List<string> Issues);
}
