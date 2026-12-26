using System;
using System.Collections.Generic;
using System.Linq;

namespace alxnbl.OneNoteMdExporter.Models
{
    public class NotebookExportResult
    {
        public string NotebookId { get; set; }
        public string NotebookTitle { get; set; }
        public string Format { get; set; }
        public DateTime? OriginalReportUtc { get; set; }
        public bool ResourceTotalsFromOriginalExport { get; set; }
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
        public List<ExportedPage> Pages { get; set; } = [];
        public int FilesExpected { get; set; }
        public int FilesCopied { get; set; }
        public int InternalLinks { get; set; }
        public int ResumedPages { get; set; }
        public int ReusedResources { get; set; }
        public List<string> Issues { get; set; } = [];
        public bool Complete => NoteBookExportErrorCode == null && Issues.Count == 0
            && PagesOnError == 0 && PagesWritten == PagesExpected;

        internal void RefreshResourceTotals()
        {
            // Old summaries have no per-page counters to subtract after replacing a note.
            ResourceTotalsFromOriginalExport = Pages.Any(p => p.Metrics == null);
            if (ResourceTotalsFromOriginalExport) return;
            ImagesExpected = Pages.Sum(p => p.Metrics.ImagesExpected);
            ImagesReferenced = Pages.Sum(p => p.Metrics.ImagesReferenced);
            OriginalsRecovered = Pages.Sum(p => p.Metrics.OriginalsRecovered);
            PdfFallbacks = Pages.Sum(p => p.Metrics.PdfFallbacks);
            FilesExpected = Pages.Sum(p => p.Metrics.FilesExpected);
            FilesCopied = Pages.Sum(p => p.Metrics.FilesCopied);
            InternalLinks = Pages.Sum(p => p.Metrics.InternalLinks);
            ResumedPages = Pages.Sum(p => p.Metrics.ResumedPages);
            ReusedResources = Pages.Sum(p => p.Metrics.ReusedResources);
        }
    }

    public record ExportedPage(string Id, string OneNoteId, string Title, string Author, string Path,
        DateTime Created, DateTime Updated, string[] Tags, List<string> Issues)
    {
        public string Sha256 { get; init; }
        public List<string> Notices { get; init; } = [];
        public PageMetrics Metrics { get; init; }
        public List<ExportedResource> Resources { get; init; } = [];
    }

    public record ExportedResource(string Id, string Type, string Name, string Path, string Sha256);

    public record PageMetrics(int ImagesExpected, int ImagesReferenced, int OriginalsRecovered,
        int ImageRecoveryFailures, int PdfFallbacks, int FilesExpected, int FilesCopied, int InternalLinks,
        int ResumedPages, int ReusedResources);
}
