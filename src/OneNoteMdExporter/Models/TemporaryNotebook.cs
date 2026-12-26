using alxnbl.OneNoteMdExporter.Infrastructure;
using Microsoft.Office.Interop.OneNote;
using Microsoft.VisualBasic.FileIO;
using Serilog;
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Xml.Linq;

namespace alxnbl.OneNoteMdExporter.Models
{
    /// <summary>
    /// TemporaryNotebook used to temporary store XML OneNote pages at temporary section for pre-processing such as:
    /// Sections unfold, Convert OneNote tags to #hash-tags, Keep checkboxes, etc.
    /// Reference - https://github.com/idvorkin/onom/blob/master/OneNoteObjectModelTests/TemporaryNoteBookHelper.cs
    /// </summary>
    public class TemporaryNotebook : Notebook
    {
        public static new string Title { get; } = "__TempExporterNotebook__";

        private static new string OneNoteId { get; set; }

        private static new string OneNotePath { get; set; }

        private static string SectionOneNoteId { get; set; }

        /// <summary>
        /// Create page clone at temporary notebook
        /// Reference - https://github.com/idvorkin/onom/blob/master/OneNoteObjectModel/OneNoteApplication.cs#L160
        /// </summary>
        /// <param name="xmlPageContent">Page to clone</param>
        /// <returns>Temporary OneNote ID of cloned page</returns>
        public static string ClonePage(XElement xmlPageContent)
        {
            Log.Debug($"Start cloning page {xmlPageContent.Attribute("ID")}");

            var oneNoteApp = OneNoteApp.Instance;

            if (OneNoteId == null)
            {
                OneNotePath = Path.GetFullPath(Path.Combine(Localizer.GetString("ExportFolder"), Title + Guid.NewGuid().ToString("N")));

                // Create Temporary notebook if not exists and open at OneNote
                oneNoteApp.OpenHierarchy(OneNotePath, null, out string tempNotebookId, CreateFileType.cftNotebook);

                // Create new Section at Temporary notebook if not exists and open at OneNote
                var sectionName = $"{DateTime.Now:yyyy-MM-dd HH-mm}.one";
                OneNoteId = tempNotebookId;
                oneNoteApp.OpenHierarchy(sectionName, OneNoteId, out string tempSectionId, CreateFileType.cftSection);
                SectionOneNoteId = tempSectionId;

                Log.Debug(@$"Created temporary section: {OneNotePath}\{sectionName}");
            }

            // When cloning a page need to remove all object ID's as OneNote needs to write them out
            foreach (var xmlElement in xmlPageContent.Descendants())
            {
                xmlElement.Attribute("objectID")?.Remove();
            }

            // Create the new Page and write it to OneNote
            oneNoteApp.CreateNewPage(SectionOneNoteId, out string tempPageId);

            // Update the XML as it still points to the page to clone
            xmlPageContent.Attribute("ID").Value = tempPageId;

            // Replace created temp page with our page content
            oneNoteApp.UpdatePageContent(xmlPageContent.ToString(SaveOptions.DisableFormatting));

            Log.Debug($"Page successfully cloned to the temp page {tempPageId}");

            return tempPageId;
        }

        /// <summary>
        /// Close and remove only this session's temporary notebook.
        /// </summary>
        public static void CleanUp()
        {
            if (OneNoteId != null)
            {
                try
                {
                    OneNoteApp.Instance?.CloseNotebook(OneNoteId, true);
                }
                catch (COMException ex)
                {
                    Log.Warning(ex, "Unable to close the temporary OneNote notebook.");
                }

                try
                {
                    if (Directory.Exists(OneNotePath))
                        FileSystem.DeleteDirectory(OneNotePath, UIOption.OnlyErrorDialogs, RecycleOption.DeletePermanently);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    Log.Warning(ex, "Unable to delete the temporary OneNote notebook at '{Path}'.", OneNotePath);
                }
                finally
                {
                    OneNoteId = null;
                    OneNotePath = null;
                    SectionOneNoteId = null;
                }
            }
        }
    }
}
