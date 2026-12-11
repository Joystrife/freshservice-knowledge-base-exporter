# Security Policy

This tool can export full Freshservice Knowledge Base articles. Use it only with an account that is authorized to read the articles and only for an approved purpose.

## Protect credentials and URLs

- **Never commit** a Freshservice API key, personal password, bearer token, or the URL of a live scheduled Analytics export.
- The exporter optionally stores an API key and Analytics URL with Windows user-scoped protection, using PowerShell `ConvertFrom-SecureString` / DPAPI. This protects the local settings file for the Windows account; it does not make exported data safe to share.
- Do not share `settings.json` or any generated inventory, exported article, or execution log.
- If an API key is exposed publicly, revoke or rotate it promptly.

## Handle exported articles carefully

Exported KB articles may contain internal network paths, employee names, system configurations, privileged operational procedures, or other sensitive information. Keep generated output outside the Git repository and store it in a location authorized by your organization.

The included `.gitignore` reduces the chance of adding generated reports, but is **not** a complete data-loss prevention mechanism. Inspect changes before every commit.

## Remote image retrieval (v3.5)

When article image downloading is enabled, the exporter may retrieve images from HTTPS hosts referenced by the article HTML, including external CDNs. These assets should be treated as potentially untrusted input.

- The Freshservice API key is sent only to the exact configured Freshservice tenant host. It is not forwarded to a third-party host, including after redirects.
- The image downloader rejects HTTP, local and private network destinations and validates redirect targets before contacting them.
- Downloads are limited to 16 MiB per image and must be decoded as supported raster images.
- Some SSO-protected images, SVG images, attachments and CSS background assets may not be available. Failed retrievals are recorded in the export log.
- As with any bulk export, use a destination whose permissions match the confidentiality of the underlying Knowledge Base.

## Temporary export storage (v3.5.1 preview)

The exporter stages sensitive output under the current user's local application-data directory. These files are not encrypted by the exporter. Use only a Windows profile and destination approved for the exported data. A transfer manifest contains relative filenames, SHA-256 hashes and the selected local destination; treat it as sensitive and do not edit or share it. A failed transfer preserves remaining staged files and its recovery manifest. Verified batches may already reside only at the destination. Do not remove either location before recovery is complete. Robocopy does not use /MOVE, /MIR or /PURGE in production; the exporter deletes staged files only after verifying the corresponding batch. Local verification does not establish cloud synchronization success.

## Scope and authorization

The tool retrieves article IDs from a report or the latest scheduled Analytics export, then uses the supplied Freshservice API credentials to retrieve content. Accessible results are limited by the source inventory and the credentials' permissions.

## Responsible disclosure

For potential security issues in the tool, avoid opening a public issue that contains API keys, URLs of private exports, or extracted knowledge-base content. Contact the repository owner privately.
