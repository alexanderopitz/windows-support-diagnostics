# Changelog

## 1.1.0

### Added
- English output. `-Language Auto|de|en`; `Auto` follows the Windows display language. All texts, file names and CSV column names are localized.
- English documentation (`README.md`, `docs/AI-Prompt.md`); German docs moved to `README.de.md`.
- Graphics adapter(s) with driver version and date in the key facts of the summary.
- `-CsvDelimiter` now defaults to the system list separator (`;` German, `,` English).
- `-Silent` is turned on automatically in non-interactive sessions (SYSTEM, scheduled tasks, RMM), so the script no longer waits for input there.

### Fixed
- Event logs: one event with a missing message DLL ("resource type not found in image file") made the whole System/Application export fail. Readable events are now kept.
- `GPResult.html` was missing when the output path was longer than 127 characters (limit of `gpresult /h`, e.g. OneDrive desktops).
- "Important service not running" no longer reports services with start type *Manual* (trigger-started on current Windows builds, e.g. NlaSvc).
- "TCP 443 direct" failures are no longer reported as issues when internet access via the system proxy works.
- CSV files written by PowerShell 7 now include a UTF-8 BOM so Excel shows umlauts correctly.

### Changed
- ZIP is created with `System.IO.Compression.ZipFile` (faster, more robust in PowerShell 5.1); `Compress-Archive` remains as fallback.
- Summary section headers have a uniform width; no more blank lines at the start of tables.

## 1.0.0

- First release.
