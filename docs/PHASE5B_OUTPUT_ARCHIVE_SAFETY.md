# Phase 5B — Output collision and archive decompression safety

**Status.** Implemented after accepted Phase 5A. Phase 5A documentation and
typing changes remain uncommitted and unchanged in substance; this record adds
only the 5B safety baseline.

---

## 1. Output collision protection

The safe writer resolves a destination before any replacement and records its
SHA-256 at admission time. An existing `COPY_ONLY` destination is never silently
destroyed:

| `write.output_collision_policy` | Behavior |
|---|---|
| `backup` (default) | Create a timestamped `.bak` copy of the existing destination, add `destination-collision-backup` and `destination-replaced` warnings, then replace the destination. |
| `reject` | Raise `OutputCollisionError` (`code="output_collision"`) before opening or replacing the destination. |

The default write policy remains `COPY_ONLY`, and the configured suffix remains
`_assistant`. The new collision policy changes only how an already-existing
copy-only destination is handled.

Write-policy semantics are preserved:

* `COPY_ONLY` never modifies the source workbook.
* `IN_PLACE_WITH_BACKUP` still requires `write.create_backup_in_place=true` and
  creates one timestamped source backup.
* `IN_PLACE` still replaces the source without a backup when explicitly chosen.
* Both in-place policies add `destination-replaced`; they are not governed by
  `output_collision_policy`.

The destination hash is rechecked after source-identity validation and again
immediately before `os.replace`. A destination that appears, disappears or
changes during the write raises `OutputCollisionError`, triggers existing
rollback/transaction recovery, and does not overwrite the changed file.

The `WriteOutcome.backup_path` field now reports either the in-place source
backup or the copy-only collision backup. Generated and user-edited destinations
are both preserved byte-for-byte in that backup before replacement.

### Configuration

```text
EXCEL_ASSISTANT_OUTPUT_COLLISION_POLICY=backup|reject
```

---

## 2. Archive decompression protection

`open_workbook_source()` now inspects the ZIP container before either
`openpyxl` workbook view is loaded. The inspection is bounded by
`AppConfig.workbook`:

| Field | Default | Environment override |
|---|---:|---|
| `max_file_bytes` | 268,435,456 (256 MiB) | `EXCEL_ASSISTANT_ZIP_MAX_FILE_BYTES` |
| `max_zip_entries` | 5,000 | `EXCEL_ASSISTANT_ZIP_MAX_ENTRIES` |
| `max_uncompressed_bytes` | 104,857,600 (100 MiB) | `EXCEL_ASSISTANT_ZIP_MAX_UNCOMPRESSED_BYTES` |
| `max_zip_compression_ratio` | 500.0 | `EXCEL_ASSISTANT_ZIP_MAX_COMPRESSION_RATIO` |

The loader:

* checks the on-disk file size before hashing and rechecks the number of bytes
  actually read, rejecting oversized files with `WorkbookLimitExceededError`
  (a file replaced while hashing is still outside this checkpoint);
* rejects archive entry counts above the configured bound;
* rejects duplicate raw names and normalized path aliases;
* rejects encrypted or negative-size ZIP metadata;
* checks declared per-entry and aggregate uncompressed sizes before
  decompressing workbook XML;
* checks suspicious per-entry and aggregate compression ratios;
* streams every member in 64 KiB chunks with a running total bound, verifying
  that actual decompressed bytes match declared sizes and that CRCs remain
  valid;
* requires the standard `[Content_Types].xml` and `xl/workbook.xml` parts;
* maps malformed ZIP data, unsupported compression methods, metadata
  mismatches and encrypted entries to `CorruptWorkbookError`
  (`code="corrupt_workbook"`);
* maps configured size, count and ratio violations to
  `WorkbookLimitExceededError` (`code="workbook_limit_exceeded"`).

The configured limits are bounded to sane Pydantic ranges. The ratio must be
finite; invalid environment values and out-of-range limits are reported as
`ConfigurationError`. The default permits ordinary XLSX/XLSM packages while
rejecting highly compressible bomb entries. All paths that already have an
`AppConfig` now pass it into `open_workbook_source()`; callers without one use
`load_config()`.

---

## 3. Guarantees and residual risks

Guarantees:

* An existing copy-only destination is backed up or rejected before replacement.
* A stale or concurrently changed destination is detected before commit.
* Failed commits preserve the destination under the existing rollback and
  pivot journal rules; newly created collision backups are removed only when
  the destination itself remains intact.
* On-disk size is checked before hashing, the hashed byte count is rechecked,
  and archive structure and decompression work are bounded before expensive
  workbook parsing; archives never extract to the filesystem.
* `.xlsx` and `.xlsm` inputs remain supported with the default limits.

Residual risks:

* Hash rechecks detect non-cooperative changes before commit but cannot make
  the final check-to-replace interval atomic on every filesystem.
* Backup plus `os.replace` is not a two-file transactional guarantee for
  non-pivot writes; pivot writes retain their separate advisory lock and
  journal.
* ZIP validation inspects declared and streamed sizes, but a file replaced
  after validation and before parsing is outside this checkpoint's scope.
* Configuration values that are set far above the defaults intentionally trade
  resource protection for unusually large legitimate workbooks.
* Adding these config fields changes `AppConfig.config_fingerprint`; serialized
  plan tokens created before Phase 5B are intentionally invalidated.
* Collision backups are removed on later commit failure, but a partial or empty
  `.bak` left by a process that terminates after name reservation but before
  the copy completes is outside writer recovery.

Phase 5C clarification resume is not started by this record.
