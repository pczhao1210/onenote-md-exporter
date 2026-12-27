**OneNote Md Exporter** is a console application running on Windows that exports your OneNote notebooks in different markdown formats.

This tool is usefull to :
* evaluate or migrate to an alternative Knowledge Management Software like Joplin, Obsidian or other softwares based on Markdown format
* backup your OneNote Notebooks in an interoperable and open file format

The tool is easy to install and use, and can produce better results than other OneNote export methods.

# Requirements

- Windows 10 or later with x64 application support (the bundled Pandoc is x64, even in the x86 and ARM64 packages)
- OneNote >= 2013, OneNote for Windows (from the Windows store) is not supported
- Word >= 2013

# Getting started

1. Download the latest Windows ZIP: [x64 (recommended)](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.x64.zip), [x86](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.x86.zip) or [ARM64](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.arm64.zip). The [latest release](https://github.com/pczhao1210/onenote-md-exporter/releases/latest) lists the source commit and SHA-256 checksums.
2. Extract the content of the Zip archive
3. Launch OneNote and be sure that notebooks to export are loaded
4. Export your notebooks :
   * Start `OneNoteMdExporter.exe`
   * Select the Notebook to export
   * Select the export format
   * [Optional] Edit advanced settings
   * Go take a coffee ☕
   * At the end of the export the export folder is open in Windows file explorer

Command line is supported, run `OneNoteMdExporter.exe --help` for instructions.

### Before importing

Sync OneNote, download all files and images, unlock protected sections and keep a separate backup.
Every normal export creates a unique session. Import **only `output/`**. Check `export-summary.json` next to it:
`Complete: false` means review the listed issues before importing. A missing attachment no longer
discards the note. On image discrepancies, SHA-256 identifies originals already present. Distinct
unmatched originals are appended rather than guessed into place. On Windows, a Word re-encoded image
counts as present only with a unique match in both directions and matching occurrence counts.
For heavily reduced thumbnails the exporter checks detail, colour at two scales, competing matches
and source order before restoring the higher-resolution original in place. Animated GIFs are kept
even when OneNote supplies a still first frame. An exact count and content match after recovery is reported in
`Notices`; ambiguous matches remain issues. Compare recovered images with the PDF. A tiny, white or transparent image is accepted
as-is only when it matches the source bytes. For animated GIFs the validator checks later frames
and white artwork on transparency, not just the opening frame against white. Unreadable media is still reported.
Diagnostic files stay outside the import directory. Reports can contain private titles and paths.
The final Markdown check also looks for unresolved Pandoc image paths in live HTML and Markdown,
even when the expected count was recovered in an appendix. Escaped examples and code are excluded.
On OneNote error `0x80042001`, the exporter retries temporary copies with fewer XML transformations
and records the omitted steps. It requests a PDF of the original and skips checkpointing degraded
conversions. If every changed copy is rejected it publishes the original page and keeps the warning.
When styling was the **only** change, the fallback can instead be a notice after checking the source
text in order, media counts, original PDF and final references. Colours and highlighting may differ.
Double-angle text is flagged as an unresolved attachment only for file-like names or known attachments.
The `Pages` list in the report maps original OneNote IDs and titles to exported paths and
source backup IDs. A successful report is not a substitute for opening the imported notes.

For automation, use `--no-input -n "Notebook" -f 1` (or `--all-notebooks` instead of `-n`).
Exit codes: 0 complete, 1 invalid options/configuration, 2 OneNote startup failure,
3 page errors, 4 incomplete selection/validation, 5 interrupted notebook or I/O failure.
`--ignore-errors` continues with later notebooks without masking failures.

### Audit a Markdown export without Office

```powershell
.\OneNoteMdExporter.exe --audit "D:\Exports\md\MyNotebook-..."
```

Pass the main session folder or its summary. This read-only check runs without OneNote, Word,
Pandoc or logging. It reads every listed note, including unflagged pages, and reports 1-based page
numbers for existing issues, temporary image paths, missing or empty local images and GUID resources,
and mismatched note or resource checksums where available. It checks files, not visual fidelity or
external URLs. A local edit may legitimately change a checksum. Exit `0` means the checks passed
and the summary is complete; `3` means pages need review, `4` an otherwise incomplete report.
Audit does not change eligibility for retry or modify the summary. Joplin RAW is not supported.

### Repair flagged Markdown pages in place

Use `--retry` for an existing **Obsidian or portable Markdown** export, not a Joplin RAW directory.
Keep `output/` and `export-summary.json` together. For older reports, keep the session under
`md/` (Obsidian) or `markdown/` (portable); the report did not store the format or notebook ID.
Use the original settings and a separate backup. Close your vault and pause sync while repairing.

```powershell
$session = "D:\Exports\md\MyNotebook-..."
.\OneNoteMdExporter.exe --retry "$session" --dry-run
.\OneNoteMdExporter.exe --retry "$session" --retry-pages "1,7"
.\OneNoteMdExporter.exe --retry "$session"
```

- Pass the session directory or its summary file. The preview lists flagged **1-based report positions**, not current OneNote positions. It reads no page content and needs no Office connection. The second command is an example: both numbers must still be flagged. Omit `--retry-pages` for all remaining flagged pages.
- Open the original synced notebook in desktop OneNote. The exporter reads the hierarchy and rebuilds the link index for the report, but only converts selected OneNote IDs. It never falls back to matching page titles. No old logs or `--resume` cache are required. Do not combine this mode with ordinary selection, format or resume options.
- Candidates and their report are staged in `retry-<id>/` beside the original `output/`. Only verified notes replace their original paths. Identical resources keep their existing names and are counted as `ReusedResources`. Existing resources are never overwritten.
- A GUID-named resource linked by a replaced note or a note in an earlier `retry-*/backup/` moves to the new backup only if no current note or report entry mentions it. This check includes URL-encoded links and HTML character references. The old summary, replaced notes and moved resources are in `retry-<id>/backup/`; to restore, close the vault and copy the backup contents back to the session, newest retry first. Only import the original `output/`, not the retry folder.
- Unresolved warnings, unavailable IDs, fewer images or attachments than the report records, and detected local edits leave the old notes intact. Inspect the retry report, remaining candidates and log. New reports use note hashes; older ones rely on modification time, which cannot detect every edit. Exit code `3` means flagged pages remain in the original report, even if a selected subset succeeded.
- New reports include per-page `Metrics`, `Resources`, hashes and `Notices`. If `ResourceTotalsFromOriginalExport` is true, old untouched pages lack per-page statistics: the top-level resource counters still describe the original run. Page status and the statistics on replaced pages are current.

#### Verify and repair from a previous retry without Office

If a previous online retry left unmerged candidates, use the **main** session as `--retry` and
the name or full path of its existing `retry-<id>` child as `--offline`. Use the same backup and
sync precautions as online retry. Replace the sample folder name and page numbers:

```powershell
$prior = "retry-0123456789abcdef0123456789abcdef"
.\OneNoteMdExporter.exe --retry "$session" --offline "$prior" --dry-run
.\OneNoteMdExporter.exe --retry "$session" --offline "$prior" --retry-pages "7"
.\OneNoteMdExporter.exe --retry "$session" --offline "$prior"
```

- Offline preview reads notes, resources and both reports but writes nothing. It returns `0` when
  all selected pages can be verified, `3` when any are blocked. Neither mode starts Office or Pandoc.
- If an older retry **already merged** a note with an `Appended ... unmatched original image(s)`
  notice, specify that retry folder and explicit main `--retry-pages` numbers. This is an offline-only
  exception for otherwise unflagged pages. Keep all retry backups: the original note must be in that
  retry's backup and its resource files may have moved to later backups. Every image position must
  match by SHA-256. Only verified temporary image tags are replaced, removing the duplicate appendix
  and keeping the PDF. Preview each group before merging.
- This is a narrow repair for older exports with a complete ordered `OneNote original` image appendix,
  a PDF and a matching retry manifest, or identical notes with a false attachment warning. It checks
  page identity, timestamps, checksums, unchanged body, Word numbering, repeated images, original order
  and final references. Only existing broken HTML image slots are repaired; missing positions are never
  guessed. Windows is required for visual comparison and GIF validation.
- A prior `0x80042001` retry with **only** the `through styling` notice can also be verified offline.
  The candidate must match the original note exactly except for the appended PDF link, with a
  verified PDF, matching image counts and hashes, and no other warnings. Other XML failures stay blocked.
- Without `--dry-run`, verified candidates use a **new** staging and backup folder. Blocked pages keep
  their originals. The previous retry folder is not consumed. Check the main report afterwards;
  run ordinary online `--retry` for XML problems, missing evidence, pages with attachments or internal
  links, or ambiguous comparisons. Joplin RAW is not supported for either kind of retry.

### Large notebooks and interrupted runs

Use `--resume "D:\private\OneNote-checkpoints"` on **both** the first run and subsequent full exports.
Successful page conversions are cached outside the import tree. The next run reads OneNote again,
reuses verified Pandoc results for unchanged pages, retries uncached pages, and regenerates all IDs,
links and resources in a **new** output directory. This is not incremental import into Joplin.
Debug and `KeepOneNoteTempFiles` bypass the cache. Checkpoints contain unencrypted notes and media:
use a private local directory, not an import or sync folder, and remove it when finished.

`DeduplicateResources` (off by default) shares byte-identical images within the same resource
directory and file type. Attached files must also have identical names. See `ResumedPages` and
`ReusedResources` in the report.

### Content preservation

- With the default GFM converter, Word equations become `$...$` / `$$...$$` LaTeX where Pandoc recognizes them. Rendering depends on the reader.
- Used OneNote tags are recorded in Markdown properties and as native Joplin tags. Text tasks become checkboxes.
- Images in HTML tables keep HTML `src` links. Backticks in Pandoc image descriptions do not turn part of a tag into code. The Obsidian profile also appends clickable Markdown links to those resources because vault readers may not resolve local HTML images. Attachments with no matching inline placeholder are appended and reported. A failed Word/Pandoc conversion attempts to retain text, original images and files, and still reports an incomplete page.
- `AttachPdfFallback` (default `true`) asks OneNote to publish the original page as a PDF for detected ink, failed media, XML preprocessing failure or incomplete conversion. This is a visual copy, not handwriting recognition. A failed XML preprocessing step remains a warning even if the PDF succeeds.
- `PreserveSourceXml`, `PreserveSourceDocx` and `PreserveSourcePdf` (default `false`) save original page exports under `sources/` next to `output/`. These files are not imported automatically. They may contain private metadata, local paths and personal content. Allow extra disk space and do not share the session directory.

# Export formats supported

| Option | Import procedure |
| --- | --- |
| `-f 1` (default) | Obsidian: open the entire `output/` directory as a vault. Do not move just the notebook folder: the default resources directory is its sibling. |
| `-f 2` | Joplin: import `output/` using **RAW - Joplin Export Directory**, not Markdown import. |
| `-f 3` | Other Markdown tools: copy the whole `output/` tree. Page links are URL-encoded relative paths, not Wikilinks. OneNote color styling is disabled; complex tables can still require HTML. |

## Markdown

* Sections and section groups are exported as a folder hierarchy containing pages :
   ```yaml
   Notebook1
   - Section1
     - Section1.1
       - Page1.md
       - Page2.md
   - Section2
   ```
* Settings
  * `ProcessingOfPageHierarchy` : page hierarchy as parent folder of md file (ParentPage\Child Page.md ; default value) or as md file prefix (ParentPage_ChildPage.md)
  * `ResourceFolderLocation` : images and file attachments can be stored in a single folder at the root of the export or in a folder next to each md file
  * `OneNoteConnectionRenewalPageInterval` : renew the OneNote automation connection periodically to reduce blank images during large exports (`0` disables it)
  * `ValidateExportedImages` : report raster images that cannot be decoded or appear blank while preserving the exported file
  * `PanDocTimeoutSeconds` : stop a stalled Pandoc conversion after the configured duration (`0` disables the timeout)
  * `AddFrontMatterHeader` : add a YAML header containing page metadata at the beginning of each md file
    ```yaml
    ---
    title: Page title
    updated: 2021-11-11 14:55:00Z
    created: 2021-11-11 14:54:43Z
    ---
    Page content
    ```
  * `PanDocMarkdownFormat` : choose the markdown syntax to use among [those supported by pandoc](https://pandoc.org/MANUAL.html#general-options). Use *GitHub flavor* by default.
  * `OneNoteLinksHandling` : 
    * KeepOriginal: Keep the original OneNote link format (onenote://...)
    * ConvertToMarkdown: Convert OneNote links to markdown format "[text](url)"
    * ConvertToWikilink (default): Convert OneNote links to wikilink format "[[Page Title|Display Text]]"
    * Remove: Remove all OneNote links
  * `UseHtmlStyling` : disable if your markdown editor do not supports HTML.

## Joplin Raw Directory

* Import format of the  [Joplin](https://github.com/laurent22/joplin) app
* The displayed export directory is the Raw import root and directly contains item `.md` files and the `resources` folder
* More details [available here](/doc/migration-to-joplin.md)

# Features and limitations

| Export format: | Markdown | Joplin |
| --- | --- | --- |
| Hierarchy of sections | ✅ Folder hierarchy | ✅ Notebook hierarchy |
| Page ordering inside a section | 🔴 Ordering based on md filename | ✅ Order preserved |
| Page hierarchy | ✅ Page prefix or folder prefix | ✅ |
| Notebook internal link (onenote://) | ✅ * | ✅ *

\* Unresolved links are retained as OneNote links and reported, unless removal is explicitly requested.
___
___

| All formats : |  |
| --- | --- |
| Attachment  | ✅ |
| Image  | ✅ |
| Simple table  | ✅ as markdown |
| Complex table  | ✅ as HTML* |
| Folded paragraphs | ✅ |
| Font color| ✅ as HTML* |
| Background color  | ✅ as HTML*  |
| Text tags (task, star...)  | ✅ Metadata, task markers and supported symbols |
| Drawing | 🟠 Image or visual PDF fallback |
| Password protected section | 🟠 Lost unless unlocked before export |
| Handwriting  | 🟠 PDF fallback for detected ink; inspect the exported PDF |

\* Support of the feature requires a mardown editor that supports HTML (like Joplin and Obsidian)

# FAQ

* An error `Unhandled exception. System.Runtime.InteropServices.COMException` occurs after starting the tool 
  * This error in usually caused by a problem specific to your computer installation. Consider :
    * Uninstall and reinstall Office
    * Export notebook from an other computer : [export your notebook](/doc/notebook-onepkg-export.md), import it on an other computer and run OneNoteMdExporter

* Some of my images are lost / broken during export
  * Try to enable the option `Download all files and images` from `File -> Options -> Sync`. Force synchronisation of your notebook and try again the export.
  * The exporter reports missing or empty Pandoc media as page errors instead of silently writing broken links. For large exports, keep `OneNoteConnectionRenewalPageInterval` enabled.

* Joplin creates many attachment conflicts after importing a raw directory
  * Use a current Joplin release and finish the import before enabling synchronisation. Older Joplin releases could expose resource metadata before the corresponding file was copied.
  * Import into a new profile or an empty sync target when replacing a previous migration.

# Technical characteristics

* DotNet 10 self-contained console application
* Export pages as DocX files and translate them in Markdown using PanDoc
* Offline : no dependency to Microsoft cloud
* Rely on OneNote and Word apps (based on Interop APIs)
* Pre-processing stage of OneNote page XML structure
* Post-processing stage based on Regex to fix formatting issues

# Licence

Released under the GPL, version 3.

This software carries no warranty of any kind. Some data can be lost during the export process. I recommend to review your notes after export and keep a backup of your OneNote notebooks just in case.

## Pandoc licence terms

OneNote Md Exporter uses PanDoc universal markup converter.

Pandoc is available at https://github.com/jgm/pandoc

Pandoc is released under the following licence terms, full licence details can be found on the pandoc site.

> © 2006-2021 John MacFarlane (jgm@berkeley.edu). Released under the GPL, version 2 or greater. This software carries no warranty of any kind.


# Build sources

* Install DotNet 10 : https://dotnet.microsoft.com/download/dotnet/10.0
* For a small checkout without historical binaries, run `git clone --depth 1 https://github.com/pczhao1210/onenote-md-exporter.git`.
* Install [Pandoc](https://pandoc.org/installing.html) on `PATH` for local conversions and tests. The GitHub release ZIP already includes Pandoc.
* Run `dotnet build src/OneNoteMdExporter.sln`. The .NET SDK uses the packaged OneNote interop assembly.
* Run `dotnet test src/OneNoteMdExporter.sln --filter "TestCategory!=Office"` with Pandoc on PATH, without Office. Raster decoding tests require Windows.
* To test the actual RAW importer, set `JOPLIN_CLI` to the absolute path of a Joplin terminal executable. The optional `JoplinCli` test uses a disposable profile and compares resource checksums, remapped links and tags after import and re-export.
* For Windows Office tests, open [TestBloc.onepkg](https://raw.githubusercontent.com/pczhao1210/onenote-md-exporter/bdb736b1834de85fbb94bcc3cc69564561f6b03f/src/OneNoteMdExporter.IntTests/Resources/TestBloc.onepkg) in desktop OneNote as `TestBloc` and run `dotnet test src/OneNoteMdExporter.sln --filter "TestCategory=Office"`. The [larger sample notebook](https://github.com/pczhao1210/onenote-md-exporter/blob/bdb736b1834de85fbb94bcc3cc69564561f6b03f/sample/TestNotebook.onepkg) is also available on demand.

GitHub Actions builds every branch push. Only a successful build of the current `main` commit updates the single [rolling release](doc/publish-new-release.md).

# Contribute

Bugs and feature requests can be reported under: https://github.com/alxnbl/onenote-md-exporter/issues.

You can contribute by adding an new feature or add translations. See [this page](/doc/contribute.md) for more details.

# Support

I developed this tool on a voluntary basis, but if you like my work you can [buy me a ☕](https://www.buymeacoffee.com/alxnbl).