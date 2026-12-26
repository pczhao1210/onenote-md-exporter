# Introduction
One of the objectives of this tool it to offer the most simple and lossless solution to migrate from OneNote to Joplin. Indeed, the alternative way to migrate is to use the Evernote export format (OneNote-> ENEX -> Joplin) which cause lost of sections and page hierarchy.

# OneNote Md Exporter vs Evernote migration comparison

| | OneNote Md Exporter | EverNote Export (ENEX) |
| --- | --- | --- |
| Formatted content | ✅ | ✅ |
| **Hierarchy of sections** | ✅ Sub-Notebooks | 🟠 Flattened as Tag |
| **Page order inside a section** | ✅ | 🔴 All pages part of a single Notebook |
| **Page hierarchy (level)** | ✅ Sub-Notebooks (\*1)<br />✅ Prefix page title (\*2)| 🔴 |
| Attachments  | ✅ At their original position | 🟠 At the end of the page |
| Note metadata | ✅ | ✅ |
| Image  | ✅ | ✅ |
| Table  | ✅ | ✅ |
| Table with nested image  | HTML table with Joplin resource links | ✅ Markdown |
| Page Header | ✅ Note title and date removed from beginning of pages | 🟠 Note title in both Joplin note title and md file |
| Page Footer | ✅ No footer | 🟠 "Created by OneNote" |
| Mark (\<mark\>)  | 🔴 | 🔴 |
| Drawing | 🟠 Flattened as image | 🟠 Flattened as image |
| Handwriting  | PDF fallback for detected ink | 🟠 Flattened as image |
| Text tags (task, star...)  | Native tags and supported task markers | ✅ Image |
| Formula  | Dollar-delimited LaTeX for recognized Word equations | ? |
| Revision history | 🔴 Lost | 🔴 Lost |
| Password protected sections | 🔴 Lost | 🔴 Lost |
| Notebook internal link | Joplin IDs for exported pages; unresolved links reported | 🔴 onenote:// url |

(\*1) : setting `ProcessingOfPageHierarchy = HierarchyAsFolderTree` (default)<br />
(\*2) : setting `ProcessingOfPageHierarchy = HierarchyAsPageTitlePrefix`

# User guide

1. Export your notebook as described in [Readme](/README.md) by choosing `Joplin Raw Directory` format
2. Check `export-summary.json` and resolve any issues. The exporter checks item metadata, parent folders, resource sizes and links. Only `output/` contains importable data.
3. Launch a current Joplin release, click File > Import > "RAW - Joplin Export Directory" and select the export folder location
4. Wait for the import to finish before enabling synchronisation. For a replacement migration, use a new Joplin profile or an empty sync target so old resources cannot be mixed with the new import.
5. Check the root notebook, nested sections, custom page ordering, images (including tables), and attachments before enabling sync. RAW import assigns new IDs; importing the same export again is not an incremental update.