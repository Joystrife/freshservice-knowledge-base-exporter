# Freshservice Knowledge Base Exporter v3.5.1-preview.2

A Windows PowerShell 5.1 desktop utility for exporting Freshservice **Solutions / Knowledge Base** articles into HTML, JSON, editable Word (DOCX), and PDF, with optional locally stored article images, CSV inventories, and execution logs.

The interface, progress dialogs, error messages and generated HTML metadata are in English. The exporter uses Freshservice REST API v2 and supports two ways to build the source article inventory.

**Current branch version:** **v3.5.1-preview.2 (development preview)**. The stable v3.5.0 source remains on `main`. Read the [current preview notes](docs/releases/v3.5.1-preview.2.md), [v3.5.0 release notes](docs/releases/v3.5.0.md) and [changelog](CHANGELOG.md). The previous [v3.4.2 release](https://github.com/Joystrife/freshservice-knowledge-base-exporter/releases/tag/v3.4.2) remains available for rollback.

## Features

- **Automatic inventory** from a scheduled Freshservice Analytics **Data Export** for the `Solutions` module.
- **Manual inventory** from an existing `.csv` or `.xlsx` reporting file.
- Article-ID deduplication (one content request per unique ID).
- Retrieval of article details by ID and category/folder metadata through the API.
- User-selectable **HTML**, **JSON**, **Word (DOCX)**, and **PDF** formats, in any combination; category/folder grouping is preserved.
- Optional download of inline article images into local per-article media folders; HTML uses relative local image paths, DOCX embeds images, and PDF is printed from the localized HTML.
- Word export uses built-in .NET APIs (Microsoft Word is **not required**); PDF export requires a locally installed **Microsoft Edge or Google Chrome** browser.
- Consolidated CSV inventory, source inventory, JSON aggregation, logging, and per-article error tracking.
- Windows Forms interface with validation, progress display, and modern folder selection.
- Optional Windows-user-protected storage of the Analytics URL and API key using `ConvertFrom-SecureString` / DPAPI.
- File/path-name sanitization for Windows paths; optional XLSX index when Microsoft Excel automation is available.

**Validation scope:** v3.5.0 passed Windows PowerShell 5.1 automated tests for syntax, inline-image localization, DOCX embedding, PDF output and security URL checks. A real Freshservice article was also exported with text and two embedded screenshots in DOCX and local image references in HTML. Complete PDF fidelity and every possible Freshservice image source have **not** been validated. Review the [known limitations](#document-and-image-handling-v350) before relying on exports for long-term records.

For complete setup and troubleshooting instructions, see the [English user guide](docs/USER_GUIDE.md).

## Export reliability preview (v3.5.1-preview.2)

This preview stages the entire export in a unique, short, current-user local application-data directory (`%LOCALAPPDATA%\FSKB\<session>\export`). The selected destination is used for the final export, with a unique suffix on the timestamped folder name. Article inventory, API retrieval and output selection remain unchanged; article generation is still sequential.

The exporter calculates a SHA-256 manifest, then uses Windows Robocopy with eight threads to copy bounded batches (normally at most 128 MiB of file contents, or one larger file). Smaller subtrees are transferred together. Each complete batch is checked against the manifest before its staged files are deleted. This avoids holding two complete exports on the same volume and avoids deleting source files before the independent integrity check. A successful export contains `transfer-receipt.txt`. A synchronized folder is verified locally; cloud upload completion is not checked.

The staging location must have enough space for the entire generated export, plus space for a batch during transfer if both locations share a volume. The exporter does not change Windows long-path settings or destination ACLs. The old 120-character destination limit has been removed; the selected parent folder must still be accessible through the Windows folder picker and PowerShell 5.1. Applications may still have trouble opening exceptionally long final paths.

If transfer fails after manifest creation, retain the indicated session directory and do not edit the manifest or generated files. Correct the destination/space/access issue, then run:

```powershell
.\Freshservice-KnowledgeBase-Exporter.ps1 -ResumeTransfer "C:\path\to\transfer-manifest.json"
```

This verifies already-transferred files and resumes remaining batches without API calls. Earlier verified batches may no longer be present in staging; do not delete or edit the partial destination. If extraction was interrupted before the manifest was created, the partial staging export is retained, but this transfer-only command cannot resume the extraction itself.

Staging data and transfer manifests are sensitive and are not encrypted by the exporter. Keep them within your organization's authorized storage policy; remove abandoned sessions only after confirming that no recoverable data is needed.

This is a development preview. Full end-to-end testing against a live tenant and destination is pending. Parallel article/PDF processing is planned separately for v3.6.0.

## Requirements

- **Windows PowerShell 5.1** on Windows with Windows Forms.
- Network access to your Freshservice instance.
- An authorized Freshservice API key with access to the relevant Solutions articles, categories, and folders.
- For automatic inventory: an existing scheduled **Solutions** Analytics Data Export set to **API** delivery.
- For manual inventory: a CSV/XLSX report containing at least an `ID` column.
- For **PDF output only:** Microsoft Edge or Google Chrome installed on the Windows computer. Word (DOCX) export does not require Microsoft Office.

## Quick start

1. Download `Freshservice-KnowledgeBase-Exporter.ps1` using GitHub's **Raw / Download raw file** action (rather than copy-pasting its contents). Keep its **UTF-8 with BOM** encoding when saving edits; Windows PowerShell 5.1 can misparse UTF-8 files without BOM.
2. Open Windows PowerShell in the script directory.
3. Run:

   ```powershell
   .\Freshservice-KnowledgeBase-Exporter.ps1
   ```

4. Enter your Freshservice domain (for example `yourcompany.freshservice.com`) and API key. The Basic Auth password field uses the placeholder `X`; do not enter your personal password.
5. Choose **Automatic** (scheduled Analytics API export URL) or **Manual** (reporting CSV/XLSX).
6. Select one or more output formats (**HTML**, **JSON**, **Word**, **PDF**), and optionally leave **Download and embed article images** enabled.
7. Choose an export destination and click **Start export**.

An organization may require an approved execution policy or additional permissions. Follow your organization's security policies.

## Configure automatic inventory

In Freshservice: **Analytics → Settings → Data Export → Create Export**.

1. Select module **Solutions**.
2. Select the workspaces and scope you are authorized to export.
3. Include **ID** at minimum; **Title, Type, Status, Author, Category, Folder**, and dates are useful for the resulting inventory.
4. Choose **API** delivery, schedule the export, and save it.
5. Copy the generated Data Export API URL into the GUI.

The tool downloads the **latest available scheduled export** and then retrieves each unique article through the regular Freshservice API. It **does not trigger a fresh Analytics snapshot** at launch. A scheduled export must have run at least once.

## Output

Each run creates a dated export directory. Each article may include `.html`, `.json`, `.docx`, `.pdf` and an `<ArticleID>_media/` image folder, depending on format selections and available images. Consolidated JSON, a CSV inventory, category/folder JSON files and logs are always created. The XLSX index is optional.

The exported set is limited to article IDs present in the source inventory **and** readable with the supplied API credentials. The completion summary and `articles-clean.csv` report **successful API reads separately from successful HTML, JSON, DOCX, PDF and image outputs**. Review `export-errors.csv` and `export.log` if an image or format cannot be produced.

## Document and image handling (v3.5.0)

- The media option processes inline HTML `<img src="...">` references, including supported base64 data images, and downloads accessible HTTPS images to a folder next to each article.
- Images are converted to PNG for consistent offline HTML, Word, and PDF output. Some formats (such as SVG), attachments, CSS background images, and SSO-only assets are **not guaranteed** to be included. Failed image downloads are recorded as warnings, rather than silently presented as a complete offline copy.
- To limit SSRF risks, HTTP/local/private image endpoints are rejected. The Freshservice API key is sent only to the **configured tenant hostname**, never to third-party image hosts or redirected destinations.
- Word `.docx` is built without Office automation and preserves article text, headings, and inline images. Complex HTML layouts may not retain their exact appearance; PDF uses the HTML layout instead.
- PDF conversion uses Edge/Chrome headless printing locally. Browser availability and organizational restrictions may affect PDF generation; the other selected formats continue independently.
- The inventory and extraction algorithm from v3.4.2 is retained and errors are reported independently by format. Validate samples with tables, screenshots and links before treating generated PDF or DOCX files as a complete record.

## Verified end-to-end test (October 19, 2026)

Version **v3.4.2** completed an automatic Knowledge Base export on **Windows PowerShell 5.1** using a scheduled Freshservice Analytics inventory:

| Metric | Result |
| --- | ---: |
| Source report rows | 1,337 |
| Unique article IDs | 920 |
| Categories retrieved | 21 |
| Folders retrieved | 96 |
| Successful article API reads | 920 / 920 |
| Article HTML + JSON pairs saved | 920 / 920 |
| Failed API reads | 0 |
| Failed article file writes | 0 |
| Logged errors | 0 |

The CSV inventory was generated successfully. The optional XLSX inventory was not created because Microsoft Excel automation was unavailable on the test computer; this did not affect article exports.

These results validate the tested environment and inventory only. Other Freshservice tenants may have different article counts, permissions, or configurations.

## Security

**Do not commit exported Knowledge Base data or credentials to GitHub.** KB articles can include internal procedures, technical configuration, links, or other confidential data.

- Enter secrets in the application, never in source code.
- The Analytics URL may grant access to exported data; keep it private.
- Optional saved secrets are protected for the current Windows user. Local encryption does not authorize sharing them.
- Verify scope and authorization before bulk exporting an organization's content.

See [SECURITY.md](SECURITY.md) for more details.

## v3.5.0 validation

Automated Windows PowerShell 5.1 tests validate script parsing, offline HTML image localization, DOCX packaging and embedded images, and PDF generation using a local browser with an accented filename. A real Freshservice article containing two screenshots was checked in Word and HTML. The browser produced PDF files in an operational run, but their complete content and rendering were not independently audited. These checks do **not** prove that every Freshservice image is accessible or that all article layouts render identically.

## Compatibility notes

The **English-language v3.4.2 edition was successfully tested end to end on Windows PowerShell 5.1**, including automatic Analytics inventory retrieval, 920 article API reads, and saving 920 HTML + JSON article pairs. The script retains **UTF-8 with BOM** encoding for Windows PowerShell 5.1 compatibility. Testing on one tenant does not guarantee identical behavior across every Freshservice environment.

## References

- [Freshworks — Scheduled Data Export](https://support.freshservice.com/support/solutions/articles/238958-scheduled-data-export)
- [Freshservice API documentation](https://api.freshservice.com/)

This project is a community utility and is not an official Freshworks product.
