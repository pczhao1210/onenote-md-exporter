# Rolling Windows release

[Build and publish latest](../.github/workflows/release.yml) runs on every branch push or manually from Actions. Tag pushes do not trigger builds. No version bump, personal token or manual tag is needed.

1. A Windows runner downloads a pinned Pandoc archive, verifies its SHA-256, runs the non-Office tests and packages three self-contained applications. The `windows` workflow artifact expires after one day.
2. Only `main` can run the serialized release job with `contents: write`. It checks the ZIPs and skips superseded commits. A failed build does not replace the previous release.
3. The job creates or updates [latest](https://github.com/pczhao1210/onenote-md-exporter/releases/latest), moves the `latest` tag to the source commit, and publishes `OneNoteMdExporter.latest.{x64,x86,arm64}.zip` and `SHA256SUMS`. The tag and release must remain mutable.

Check the release commit against `main` and compare `Get-FileHash .\OneNoteMdExporter.latest.x64.zip -Algorithm SHA256` with `SHA256SUMS`. Uploads replace files individually. If interrupted, rerun the workflow on the current `main` and verify the checksums again. To roll back, revert the unwanted change on `main` rather than rerunning an older commit.

When updating Pandoc, change both the version and verified archive digest in the workflow. Preserve the bundled license files and check architecture support. The current upstream Windows converter is x64 only.