# Changelog

All notable changes to Freshservice Knowledge Base Exporter are documented here.

## [3.5.1-preview.2] - Development preview

### Fixed during second-pass review
- Remove the obsolete 120-character destination limit in the graphical interface; the selected folder must still be accessible to Windows.
- Reject destinations inside the staging directory and reject unexpected staged files before starting Robocopy.
- Validate manifest file membership and hashes, and hold the recovery-session lock until cleanup finishes.
- Report post-transfer cleanup or automatic folder-opening problems as warnings rather than failed exports.
- Add synthetic end-to-end coverage of deduplication, per-format counts, relative inventory paths and API failure reporting through the final transfer.

## [3.5.1-preview.1] - Development preview

### Added
- Generate exports in a unique short current-user local staging directory.
- Transfer bounded batches through Robocopy (8 threads), validate SHA-256 before deleting staged files, and write a verified transfer receipt.
- Resume an interrupted final transfer using its manifest without API requests.
- Add Windows tests for long destination paths, bounded batches, corruption retention and transfer-only recovery.

### Fixed
- Encode PNG images in memory before writing them to disk.
- Accept the common `data:image/jpg;base64` alias for embedded JPEGs.
- Continue limiting final document names where feasible.

### Scope
- Keep article retrieval sequential and preserve existing inventory and output formats.
- No changes to API credential scope or image URL security policy. Protected remote images and persistent PDF conversion failures remain separate investigations.
- Preview validation is pending; no stable release is claimed.

## [3.5.0] - 2026-12-11

Public release of optional offline image, Word and PDF article exports. The export logic remains based on the v3.4.2 inventory and API retrieval engine.

### Added
- Select any combination of per-article HTML, JSON, Word (DOCX), and PDF outputs.
- Download supported inline images from article HTML and store them as per-article local PNG assets.
- Replace successfully downloaded image URLs in HTML with relative local paths, and embed images in DOCX/PDF outputs.
- Generate DOCX using built-in .NET ZIP/OpenXML components without Microsoft Office.
- Produce PDF using a locally installed Edge or Chrome headless browser.
- Save chosen output formats and the image option in existing Windows user preferences.
- Report per-format success/failure, downloaded images, and missing images in inventories and logs.

### Security
- Send Freshservice API credentials only to the exact configured tenant hostname, not to third-party image servers or redirects.
- Allow HTTPS image retrieval only, with checks blocking loopback, local and private destinations.
- Limit individual image downloads to 16 MiB and validate the downloaded content as supported raster image data.

### Fixed
- Capture Edge/Chrome headless PDF stdout/stderr per article instead of flooding the PowerShell console with Chromium messages. Still report a genuine PDF conversion failure and validate the generated PDF header.
- Include a Unicode PDF filename in the Windows PowerShell smoke test.
- Restore preferences written by v3.4.x without accessing absent `OutputFormats` and `DownloadImages` properties under PowerShell StrictMode. HTML and JSON remain selected by default, and image downloading defaults to enabled.
- Add a regression test for older preference files and for current output-format/image preferences.

### Validation
- Windows PowerShell 5.1 syntax check and offline media, DOCX and PDF smoke tests on GitHub Actions.
- A real Freshservice article with two screenshots was checked in HTML and DOCX; screenshots were embedded in DOCX and localized in HTML. PDF files were observed being created by Edge/Chrome during an operational export, but complete document fidelity has not been independently reviewed.
- Complete conversion fidelity for complex articles, protected images and attachments remains outside the verified scope. The previous v3.4.2 release remains available as a rollback option.


## [3.4.2] - 2026-10-19

First end-to-end validated English edition.

### Added
- Automatic article inventory retrieval from a scheduled Freshservice Analytics Data Export for the Solutions module.
- Manual CSV/XLSX inventory import with article ID deduplication.
- HTML and JSON exports, category/folder organization, CSV inventory, and execution logs.
- Windows Forms interface and optional encrypted local preference storage.
- Separate counters for successful API reads and article HTML/JSON files saved.

### Fixed
- Sanitize trailing spaces and periods in Windows directory components, including after truncation.
- Report article-level file write failures accurately instead of counting all successful API reads as saved articles.
- Preserve UTF-8 BOM for Windows PowerShell 5.1 compatibility.
- Correct PowerShell interpolation when a colon follows an article ID in log messages.

### Validation

A complete automatic export was executed on Windows PowerShell 5.1 on 2026-10-19:

| Metric | Result |
| --- | ---: |
| Source report rows | 1,337 |
| Unique article IDs | 920 |
| Categories | 21 |
| Folders | 96 |
| Successful article API reads | 920 |
| HTML + JSON article pairs saved | 920 |
| Failed API reads | 0 |
| Failed article file writes | 0 |
| Logged errors | 0 |

CSV inventory generation succeeded. XLSX creation was skipped because Microsoft Excel automation was unavailable on the test machine; this is an optional output.

The results confirm successful extraction of all IDs in the *test inventory* accessible to the configured API account. They do not establish that the same article count or scope applies to other tenants.

### Compatibility

Windows PowerShell 5.1 on Windows. A scheduled Analytics Solutions Data Export is required for automatic mode; manual CSV/XLSX mode remains available.
