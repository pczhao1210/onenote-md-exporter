# OneNote Md Exporter development guide

The goal is a verifiable migration, not just valid Markdown. Keep notes, images, attachments, hierarchy and links together. If content cannot be recovered, preserve what is available, report the affected page and return an incomplete result.

## Build and test

Run from the repository root with the .NET 10 SDK and Pandoc on `PATH`:

```sh
dotnet build src/OneNoteMdExporter.sln
dotnet test src/OneNoteMdExporter.sln --filter "TestCategory!=Office"
```

- Start with the affected NUnit cases in `src/OneNoteMdExporter.IntTests/`. Run the non-Office suite before shipping. It uses a simulated OneNote interface and a real ten-image DOCX fixture. Do not replace it with a text-only mock.
- Windows runs additional raster checks. For actual COM tests, open the `TestBloc` sample in desktop OneNote with Word installed, then run `dotnet test src/OneNoteMdExporter.sln --filter "TestCategory=Office"`. See [README](README.md#build-sources) for the sample.
- For RAW changes, set `JOPLIN_CLI` to the absolute path of the Joplin terminal executable and run `dotnet test src/OneNoteMdExporter.sln --filter "TestCategory=JoplinCli"`. Check that the round-trip ran, not just that the suite passed. Distinguish skipped tests and simulated exports from desktop verification.

## Where to change behavior

Paths below are relative to `src/OneNoteMdExporter/`.

- `Program.cs` owns CLI selection and exit codes. Keep format numbers stable: `1` Obsidian, `2` Joplin RAW, `3` portable Markdown.
- `Services/Export/ExportWorkflow.cs` plans paths and indexes links before conversion, validates final files and writes `export-summary.json`. Keep OneNote COM calls serial.
- `Services/Export/ExportServiceBase.cs` handles page conversion, recovery and resource copies. `SourcePreservation.cs` handles original data and PDF fallback. `Services/ConverterService.cs` invokes Pandoc and protects code during text transformations.
- `Services/Export/MdExportService.cs` writes vault-relative Wikilinks or URL-encoded note-relative Markdown links. `JoplinExportService.cs` writes RAW items; update `JoplinRawValidator.cs` and round-trip tests together when changing their layout.
- For a setting, update `Infrastructure/AppSettings.cs`, `appSettings.json` and the README together. Keep CLI prompts aligned in `Resources/trad.*.json`.

## Migration invariants

- Create a fresh session for normal exports. Only `output/` is imported. Keep reports, diagnostics, private sources and checkpoints outside it. Never clean an earlier export or delete files outside the current operation's owned paths.
- `--retry` is the only in-place operation. `Services/Export/RetrySession.cs` must select by OneNote ID, preserve the full link index, stage candidates, back up replaced notes and roll back failed merges. It may move a GUID-named resource into its own backup only when replaced or backed-up notes linked it and no current note or report entry mentions it; record each move for rollback. Never apply Markdown repair to Joplin RAW. Test against legacy summaries without per-page metrics as well as current ones.
- `Services/Export/OfflineRetry.cs` checks a previous retry under the same session. Keep `--dry-run` read-only, reuse the normal merge and require unchanged bodies, verified resources, ordered originals and existing slots. Never infer a missing slot from a numbering gap. Keep animated GIFs and require source order before upgrading thumbnails.
- Only explicit offline page numbers may reopen previously appended originals. Require the matching merge backup and exact hashes for every position. A styling-only XML rejection needs verified text, media and an original PDF; never waive another transformation failure.
- `--audit` is read-only, including for clean legacy summaries. Keep final Markdown image checks shared with export and ignore code and escaped examples. Never initialize Office, logging or a session lock for audit or preview.
- Verify copies and final references. Do not guess image placement, silently omit missing files or drop a note because one attachment failed. Visual image matching (`ImageValidationHelper.Difference`) may only explain a mismatch when every pair is unique in both directions and the counts then match exactly; keep the threshold calibrated against near-identical slides. Preserve unresolved links and report them. Protect inline and fenced code from rewrites.
- Resume only verified conversion intermediates, never old target IDs or rewritten links. Keep shared resources intact during page rollback.
- Joplin imports every root `.md` as an item. Keep parent IDs, resource metadata, binaries and note-tag associations consistent. End the metadata footer at `type_` without an extra newline.
- Add focused regression cases using synthetic data. Do not commit personal notebooks, exports, logs, checkpoint archives or vendor binaries.

## Release

Every branch push builds and tests on Windows. Only the current `main` commit may update the single mutable `latest` release. Keep archive names stable, verify the Pandoc checksum and preserve licenses. Do not create versioned releases or bypass the build with manual uploads. See the [release procedure](doc/publish-new-release.md).
