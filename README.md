# OneNote Md Exporter

**English** | [简体中文](./README.zh-CN.md)

Export desktop OneNote notebooks on Windows to **Obsidian**, **Joplin RAW** or **portable Markdown**.
The exporter keeps notes, images and attachments together, converts internal links and writes a
page-by-page report so you can check the migration before switching apps.

[Getting started](#getting-started) · [Import formats](#export-formats-supported) · [Audit](#audit-a-markdown-export-without-office) · [Retry](#repair-flagged-markdown-pages-in-place) · [Build](#build-sources)

## Requirements

- Windows 10 or later with x64 application support. Even the x86 and ARM64 packages bundle x64 Pandoc.
- For a new export or online retry: desktop OneNote and Word 2013 or later. The former **OneNote for Windows 10** app does not support the required automation interfaces.
- The release ZIP includes the .NET runtime and Pandoc. Read-only audits and offline repairs do not require Office.

## Getting started

1. Download [x64 (recommended)](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.x64.zip), [x86](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.x86.zip) or [ARM64](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.arm64.zip). The [latest release](https://github.com/pczhao1210/onenote-md-exporter/releases/latest) includes the source commit and `SHA256SUMS`. Extract the ZIP into a new folder.
2. Back up your notebooks. In desktop OneNote, open and sync them, download all images and files, and unlock protected sections.
3. Run `OneNoteMdExporter.exe`, select the notebooks and format, then optionally edit [appSettings.json](./src/OneNoteMdExporter/appSettings.json).
4. Check `export-summary.json` in each new session. For Markdown exports, run `--audit` before importing.
5. **Import only `output/`**, never the whole session. Open a few notes in the destination app and check images, attachments, page hierarchy and links before enabling sync.

### Export formats supported

| Option | Destination | How to import |
| --- | --- | --- |
| `-f 1` | Obsidian (interactive default) | Open `output/` as a vault. By default `resources/` sits beside the notebook folder, so moving just the notebook breaks media links. |
| `-f 2` | Joplin | Choose **File → Import → RAW - Joplin Export Directory** and select `output/`. Do not use Markdown import. |
| `-f 3` | Other Markdown apps | Copy the whole `output/` tree. Converted links use URL-encoded relative paths instead of Wikilinks. Complex tables may still contain HTML. |

### Command line

Run these examples in PowerShell from the extracted program folder. Replace `My Notebook` with the
exact name in OneNote. Use `--all-notebooks` instead of `-n "My Notebook"` to export every open notebook.

```powershell
.\OneNoteMdExporter.exe --help
.\OneNoteMdExporter.exe --no-input -n "My Notebook" -f 1
```

With `--no-input`, specify the format explicitly. `--ignore-errors` continues with later notebooks
without masking failures. Exit codes: `0` complete, `1` invalid input or configuration, `2` OneNote
startup failure, `3` page issues, `4` incomplete selection or validation, `5` notebook or I/O failure.

### Before importing

Each normal export creates a new session per notebook. The default Obsidian layout looks like this:

```text
Exports/md/My Notebook-<timestamp>-<id>/
  export-summary.json
  output/
    My Notebook/
      Section/
        Page.md
    resources/
```

- `Complete: false` means review `Issues`, even if `PagesWritten` equals `PagesExpected`. A written note can still have missing media or unresolved links.
- `Pages` maps OneNote IDs and titles to exported paths. Check `Metrics`, `Resources` and `Notices` for recovery details, especially images appended at the end instead of shown inline.
- If `ResourceTotalsFromOriginalExport` is true, older untouched pages lack per-page statistics. The top-level resource counts still describe the original run. Use the updated page records and audit results instead.
- Keep reports, `retry-<id>/`, `sources/`, diagnostics and checkpoints out of the import directory. They may contain private content and local paths.

### Audit a Markdown export without Office

Replace the sample path with the **main session**, not `output/` or a retry folder. Use the same
`$session` variable for the repair examples below.

```powershell
$session = "D:\Exports\md\My Notebook-..."
.\OneNoteMdExporter.exe --audit "$session"
```

Pass the main session folder or its summary. This read-only check runs without OneNote, Word,
Pandoc or logging. It reads every listed note, including unflagged pages, and reports 1-based page
numbers for existing issues, temporary image paths, missing or empty local images and GUID resources,
and mismatched note or resource checksums where available. It checks files, not visual fidelity or
external URLs. A local edit may legitimately change a checksum. Exit `0` means the checks passed
and the summary is complete; `3` means pages need review, `4` an otherwise incomplete report.
Audit does not change eligibility for retry or modify the summary. It can find broken image paths
even in older reports marked complete. Joplin RAW has its own validation during export.

### Repair flagged Markdown pages in place

Use `--retry` for an existing **Obsidian or portable Markdown** export, not a Joplin RAW directory.
Keep `output/` and `export-summary.json` together. For older reports, keep the session under
`md/` (Obsidian) or `markdown/` (portable); the report did not store the format or notebook ID.
Use the original settings and keep a separate backup. Close your vault and pause sync. Use a local
Windows folder that supports file replacement, not a WSL network share.

**Online retry:** preview the selection without starting Office:

```powershell
.\OneNoteMdExporter.exe --retry "$session" --dry-run
```

Open the synced notebook in desktop OneNote. Replace `1,7` with the flagged page numbers you want to retry:

```powershell
.\OneNoteMdExporter.exe --retry "$session" --retry-pages "1,7"
```

- Use **1-based positions in the main report**, not the current OneNote order or positions in a retry report. Online preview reads no page content and needs no Office connection. Omit `--retry-pages` to retry all remaining flagged pages.
- The exporter rebuilds the full link index but converts only selected OneNote IDs. It never falls back to matching titles. No old logs or `--resume` cache are required. Do not combine retry with ordinary selection, format or resume options.
- Candidates and their report are staged in `retry-<id>/` beside the original `output/`. Only verified notes replace their original paths. Identical resources keep their existing names and are counted as `ReusedResources`. Existing resources are never overwritten.
- A GUID-named resource linked by a replaced note or a note in an earlier `retry-*/backup/` moves to the new backup only if no current note or report entry mentions it. This check includes URL-encoded links and HTML character references. The old summary, replaced notes and moved resources are in `retry-<id>/backup/`; to restore, close the vault and copy the backup contents back to the session, newest retry first. Only import the original `output/`, not the retry folder.
- Unresolved warnings, unavailable IDs, fewer images or attachments than the report records, and detected local edits leave the old notes intact. Inspect the retry report, remaining candidates and log. New reports use note hashes; older ones rely on modification time, which cannot detect every edit. Exit code `3` means flagged pages remain in the original report, even if a selected subset succeeded.
- For an unresolved attachment, an online retry must copy a matching file for each filename placeholder and retain at least the prior image reference count, even when the original XML reported zero files and images. A disappearing placeholder alone is not a successful recovery.

#### Verify and repair from a previous retry without Office

Use the **main** session as `--retry` and the name or full path of its existing `retry-<id>` child
as `--offline`. Group pages by the retry that produced their evidence. Replace the sample folder
name and page numbers. First preview the exact group:

```powershell
$prior = "retry-0123456789abcdef0123456789abcdef"
.\OneNoteMdExporter.exe --retry "$session" --offline "$prior" --retry-pages "7,12" --dry-run
```

After reviewing the preview, remove `--dry-run` to merge verified pages, then audit again:

```powershell
.\OneNoteMdExporter.exe --retry "$session" --offline "$prior" --retry-pages "7,12"
.\OneNoteMdExporter.exe --audit "$session"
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
  their originals. A failed merge rolls back its changes. The previous retry folder is not consumed.
  For other XML problems, missing evidence, attachments, internal links or ambiguous comparisons,
  use online retry if the page is flagged. Neither kind of retry supports Joplin RAW.

## Large notebooks and interrupted runs

Use `--resume` with the same directory on **both** the first run and subsequent full exports:

```powershell
.\OneNoteMdExporter.exe --no-input -n "My Notebook" -f 1 --resume "D:\private\OneNote-checkpoints"
```

Unlike `--retry`, this creates a **new** session. The next run reads OneNote again,
reuses verified Pandoc results for unchanged pages, retries uncached pages, and regenerates all IDs,
links and resources. This is not incremental import into Joplin.
Debug and `KeepOneNoteTempFiles` bypass the cache. Checkpoints contain unencrypted notes and media:
use a private local directory, not an import or sync folder, and remove it when finished.

`DeduplicateResources` (off by default) shares byte-identical images within the same resource
directory and file type. Attached files must also have identical names. See `ResumedPages` and
`ReusedResources` in the report.

## Features and limitations

### Images and attachments

- SHA-256 identifies matching originals. Word may resize or re-encode images. Visual matches require a unique pairing in both directions and matching occurrence counts. Before upgrading thumbnails, the exporter also checks detail, colour, competing matches and source order.
- Animated GIFs are kept even when OneNote supplies only a still frame. Validation checks later frames and white artwork on transparency. Tiny, blank or transparent placeholders need matching source bytes; unreadable media is reported.
- Unmatched originals are appended rather than placed by guesswork. Compare `OneNote original` entries with the PDF. Final Markdown checks look for temporary Pandoc paths such as `./media/image3.jpg` outside code and escaped examples, even if the appendix accounts for every image.
- Images inside HTML tables keep their `src` links. The Obsidian profile adds clickable Markdown links in case the reader cannot resolve those images. Backticks in image descriptions do not split the tag.
- A missing attachment does not discard the note. Files without a matching inline placeholder are appended and reported. Text like `<<more>>` is not treated as an attachment unless it matches a known name or looks like a filename.
- If Word shows a filename such as `<<Budget.xlsx>>` but OneNote initially lists no files, the exporter reads that page once more. It checks the page ID and modification time before using the refreshed attachments and previews. Preview images are not a substitute for an editable workbook. If the warning remains, sync the page, check that the workbook opens in OneNote and retry the flagged page online.

### Content preservation

- With the default GFM converter, Word equations become `$...$` / `$$...$$` LaTeX where Pandoc recognizes them. Rendering depends on the reader.
- OneNote tags are recorded in Markdown front matter and as native Joplin tags. Text tasks become checkboxes. Simple tables use Markdown; complex tables, colours and highlights depend on HTML support. Portable Markdown disables OneNote colour styling.
- The exporter tries to unfold collapsed paragraphs. Locked sections must be unlocked in OneNote. Revision history is not exported. If Word or Pandoc fails, the exporter tries to retain text, original images and files and reports an incomplete page.
- `AttachPdfFallback` (default `true`) requests a PDF of the original page for detected ink, media problems, XML fallback or incomplete conversion. It preserves the visual layout, not searchable handwriting.
- `0x80042001` means OneNote rejected a temporary XML copy. The exporter retries with fewer transformations, records omitted steps and skips checkpointing degraded conversions. If all changed copies fail, it publishes the original page and reports an issue. If styling was the only change, it can report a notice instead after verifying the text in order, media counts, PDF and final references. Colours or highlighting may differ.
- `PreserveSourceXml`, `PreserveSourceDocx` and `PreserveSourcePdf` (default `false`) save original page exports under `sources/` next to `output/`. These files are not imported automatically. They may contain private metadata, local paths and personal content. Allow extra disk space and do not share the session directory.

### Markdown

Sections and section groups become folders. The destination app controls file sorting; it may not
preserve OneNote page order. Common settings in [appSettings.json](./src/OneNoteMdExporter/appSettings.json):

| Setting | Default | Effect |
| --- | --- | --- |
| `ProcessingOfPageHierarchy` | `HierarchyAsFolderTree` | Use parent folders, `HierarchyAsPageTitlePrefix` for filename prefixes or `IgnoreHierarchy` for flat pages. |
| `ResourceFolderLocation` | `RootFolder` | Put `resources/` at the root or use `PageParentFolder` for a folder beside the notes. |
| `OneNoteLinksHandling` | `ConvertToWikilink` | Prefer vault-relative Wikilinks in Obsidian. `ConvertToMarkdown` uses Markdown links, `KeepOriginal` preserves OneNote URLs and `Remove` keeps only the label. |
| `AddFrontMatterHeader` | `true` | Include title, author, tags and dates in YAML front matter. |
| `UseHtmlStyling` | `true` | Preserve supported colours and highlights as HTML when the format allows it. |
| `PanDocMarkdownFormat` | `gfm` | Select a [Pandoc output format](https://pandoc.org/MANUAL.html#general-options). |
| `PanDocTimeoutSeconds` | `300` | Stop a stalled conversion after this many seconds; `0` disables the timeout. |
| `OneNoteConnectionRenewalPageInterval` | `100` | Renew the OneNote connection periodically to reduce blank images; `0` disables renewal. |
| `ValidateExportedImages` | `true` | Check for unreadable or apparently blank raster images without discarding the file. |

When converting links, the exporter retains unresolved OneNote URLs and reports the affected pages.
For Obsidian, the exporter falls back to a relative Markdown link when a Wikilink would be ambiguous.

### Joplin RAW directory

[Joplin](https://github.com/laurent22/joplin) treats each root `.md` file as an item. Keep those
files and `resources/` together. RAW exports store nested notebooks, custom page order, native tags
and links using item IDs. The exporter validates parent IDs, resource metadata, sizes, links and tag
associations. See the [Joplin migration guide](./doc/migration-to-joplin.md).

## FAQ

**OneNote fails to start or reports a COM error.** Open the notebook in desktop OneNote, run both
applications as the same non-administrator user and check that Word is installed. Restart Office or
repair the installation. You can also [move a notebook to another computer](./doc/notebook-onepkg-export.md).

**Some images are missing.** Enable **File → Options → Sync → Download all files and images** in
OneNote, force a sync and check the page again. Keep connection renewal enabled for large notebooks.
For an existing Markdown export, audit it before selecting pages to retry.

**Joplin reports conflicts after import.** Use a current Joplin release and finish importing before
enabling sync. Reimporting RAW assigns new IDs; it is not an incremental update. For a replacement
migration, use a new profile or an empty sync target.

## Technical characteristics

The self-contained .NET 10 console application uses desktop Office automation. It preprocesses
OneNote XML on temporary copies, publishes DOCX, converts with Pandoc and checks the resulting
Markdown and resources locally. The exporter does not require a Microsoft cloud API.

## Licence

Released under [GPL v3](./LICENSE), without warranty. Keep a backup of your OneNote notebooks until
you have verified the import.

### Pandoc licence terms

The release packages include [Pandoc](https://github.com/jgm/pandoc). See the bundled licence and copyright files.

> © 2006-2021 John MacFarlane (jgm@berkeley.edu). Released under the GPL, version 2 or greater. This software carries no warranty of any kind.

## Build sources

Install the [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0) and put [Pandoc](https://pandoc.org/installing.html) on `PATH`. A shallow clone avoids downloading historical binaries:

```sh
git clone --depth 1 https://github.com/pczhao1210/onenote-md-exporter.git
cd onenote-md-exporter
dotnet build src/OneNoteMdExporter.sln
dotnet test src/OneNoteMdExporter.sln --filter "TestCategory!=Office"
```

- Non-Office tests use a simulated OneNote interface and a real DOCX fixture. Raster decoding tests require Windows.
- To exercise the real Joplin RAW importer, set `JOPLIN_CLI` to the absolute path of the terminal executable and run `dotnet test src/OneNoteMdExporter.sln --filter "TestCategory=JoplinCli"`. Check that it ran rather than skipped. The test uses a disposable profile and compares resource checksums, remapped links and tags after re-export.
- For Office tests on Windows, open [TestBloc.onepkg](https://raw.githubusercontent.com/pczhao1210/onenote-md-exporter/bdb736b1834de85fbb94bcc3cc69564561f6b03f/src/OneNoteMdExporter.IntTests/Resources/TestBloc.onepkg) as `TestBloc` in desktop OneNote with Word installed. Run `dotnet test src/OneNoteMdExporter.sln --filter "TestCategory=Office"`. A [larger sample notebook](https://github.com/pczhao1210/onenote-md-exporter/blob/bdb736b1834de85fbb94bcc3cc69564561f6b03f/sample/TestNotebook.onepkg) is also available.

GitHub Actions builds and tests every branch push on Windows. Only a successful build of the current
`main` commit updates the single [rolling `latest` release](./doc/publish-new-release.md).

## Contribute

See the [contribution guide](./doc/contribute.md) and [development guide](./Agents.md). Keep private
notebooks, reports and logs out of contributions. For issues with the original project, see the
[upstream tracker](https://github.com/alxnbl/onenote-md-exporter/issues).

## Support

You can [buy the original author a coffee](https://www.buymeacoffee.com/alxnbl).