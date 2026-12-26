using alxnbl.OneNoteMdExporter.Models;
using Microsoft.Office.Interop.OneNote;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Serilog;

namespace alxnbl.OneNoteMdExporter.Helpers
{
    public static class OneNoteExtensions
    {
        public static IList<Notebook> GetNotebooks(this Application oneNoteApp)
        {
            oneNoteApp.GetHierarchy(null, HierarchyScope.hsNotebooks, out string xmlStr);

            var xmlNotebooks = XDocument.Parse(xmlStr).Root;
            var ns = xmlNotebooks.Name.Namespace;

            return xmlNotebooks.Elements(ns + "Notebook").Select(element =>
            {
                return element == null ? null : new Notebook
                {
                    OneNoteId = element.Attribute("ID")?.Value,
                    Title = element.Attribute("name")?.Value,
                    OneNotePath = element.Attribute("path")?.Value,
                    CreationDate = element.GetDate("lastModifiedTime"),
                    LastModificationDate = element.GetDate("lastModifiedTime")
                };
            }).Where(element => element.Title != TemporaryNotebook.Title &&
                !(element.Title.StartsWith(TemporaryNotebook.Title, StringComparison.Ordinal) &&
                  Guid.TryParseExact(element.Title[TemporaryNotebook.Title.Length..], "N", out _))).ToList();
        }

        public static DateTime GetDate(this XElement element, string attributeName)
        {
            DateTime dt;
            if (DateTime.TryParse(element.Attribute(attributeName)?.Value, out var datetimeRes))
                dt = datetimeRes;
            else
            {
                Log.Warning("Missing or invalid {Attribute} on {Name}", attributeName, element.Attribute("name")?.Value);
                dt = DateTime.UtcNow;
            }
            return dt;
        }

        public static Section GetSection(this XElement element, Node parentNode)
        {
            var section = new Section(parentNode)
            {
                Title = element.Attribute("name")?.Value,
                OneNoteId = element.Attribute("ID")?.Value,
                IsLocked = (bool?)element.Attribute("locked") == true || (bool?)element.Attribute("isLocked") == true,
                OneNotePath = element.Attribute("path")?.Value,
                CreationDate = element.GetDate("lastModifiedTime"),
                LastModificationDate = element.GetDate("lastModifiedTime"),
                IsSectionGroup = element.Name.LocalName switch
                {
                    "SectionGroup" => true,
                    "Section" => false,
                    _ => throw new NotImplementedException(),
                }
            };

            return section;
        }

        public static Page GetPage(this XElement element, Section parentSection)
        {
            var pageId = element.Attribute("ID")?.Value;

            var title = element.Attribute("name")?.Value;
            return new Page(parentSection)
            {
                OneNoteId = pageId,
                Title = string.IsNullOrWhiteSpace(title) ? "Untitled" : title,
                PageLevel = int.TryParse(element.Attribute("pageLevel")?.Value, out var level) ? Math.Clamp(level, 1, 3) : 1,
                CreationDate = element.GetDate("dateTime"),
                LastModificationDate = element.GetDate("lastModifiedTime")
            };
        }


        /// <summary>
        /// Browse notebook tree and fill Notebook (except pages and attachments)
        /// </summary>
        /// <param name="notebook"></param>
        /// <returns></returns>
        public static void FillNodebookTree(this Application oneNoteApp, Notebook notebook)
        {
            oneNoteApp.GetHierarchy(notebook.OneNoteId, HierarchyScope.hsSections, out var xmlStr);
            var xmlSections = XDocument.Parse(xmlStr).Elements().First();

            FillNodebookSections(notebook, xmlSections);
        }


        private static void FillNodebookSections(Node node, XElement xmlNode)
        {
            List<XElement> xmlChildSections =
                xmlNode.Elements()
                    .Where(e => e.Name.LocalName is "Section" or "SectionGroup")
                    .Where(e => (bool?)e.Attribute("isRecycleBin") != true && (bool?)e.Attribute("isDeletedPages") != true)
                    .ToList();

            foreach (XElement xmlChildSection in xmlChildSections)
            {
                Section childSection = xmlChildSection.GetSection(node);
                node.Childs.Add(childSection);

                if (childSection.IsSectionGroup)
                {
                    // If node is not a section, continue to browse section tree
                    FillNodebookSections(childSection, xmlChildSection);
                }
            }
        }


        /// <summary>
        /// Get pages of a OneNote section and attach them in the notebook tree
        /// </summary>
        /// <param name="section"></param>
        /// <returns>List of pages</returns>
        public static IList<Page> FillSectionPages(this Application oneNoteApp, Section section)
        {
            oneNoteApp.GetHierarchy(section.OneNoteId, HierarchyScope.hsPages, out var xmlStr);
            var xmlSection = XDocument.Parse(xmlStr).Root;
            return ReadPages(section, xmlSection);
        }

        internal static IList<Page> ReadPages(Section section, XElement xmlSection)
        {
            var ns = xmlSection.Name.Namespace;

            var xmlPages = xmlSection.Descendants(ns + "Page")
                .Where(e => (bool?)e.Attribute("isRecycleBin") != true && (bool?)e.Attribute("isDeletedPages") != true);

            var childPages = xmlPages.Select(xmlP => xmlP.GetPage(section)).ToList();

            Page pageL1Cursor = null;
            Page pageL2Cursor = null;

            int position = 0;
            foreach (Page page in childPages)
            {
                position++;
                page.PageSectionOrder = position;

                if (page.PageLevel == 1)
                {
                    pageL1Cursor = page;
                    pageL2Cursor = null;
                }
                else if (page.PageLevel == 2)
                {
                    pageL2Cursor = page;
                    page.SetParentPage(pageL1Cursor);
                }
                else if (page.PageLevel == 3)
                {
                    page.SetParentPage(pageL2Cursor ?? pageL1Cursor); // If page level 3 under a page level 1
                }

                section.Childs.Add(page);
            }

            return childPages;
        }
    }
}
