<div align="center">

# Outlook Alerts Email — R Template

**Build a styled monitoring email and preview it safely in Microsoft Outlook.**
A sanitized Windows/R template using mock fund data and environment-based configuration.

[![Quality checks](https://github.com/tiagoslantunes/r-outlook-alerts-template/actions/workflows/quality.yml/badge.svg)](https://github.com/tiagoslantunes/r-outlook-alerts-template/actions/workflows/quality.yml)
[![R 4.1+](https://img.shields.io/badge/R-4.1+-276DC3?logo=r&logoColor=white)](https://www.r-project.org/)
[![Platform](https://img.shields.io/badge/platform-Windows_+_Outlook-0078D4?logo=microsoftoutlook&logoColor=white)](#requirements)
[![License: MIT](https://img.shields.io/badge/license-MIT-3DA639)](LICENSE)

</div>

The script generates three HTML tables, evaluates configurable alert thresholds, and opens an Outlook draft for human review. It contains no real recipients, company references, credentials, or production data.

> [!NOTE]
> This repository is a demonstration template. Review security, compliance, and Outlook
> automation policies before adapting it to an organization.

## Start here

Read [liquidity_alerts_email.R](liquidity_alerts_email.R) and the
[configuration template](.env.example) to inspect the example without running it.
The Outlook draft workflow requires Windows and a configured desktop Outlook profile;
the Linux CI job checks syntax only.

## Highlights

- Mock data that is safe to run and customize.
- Recipients and thresholds loaded from environment variables.
- Responsive, email-friendly HTML with explicit alert messages.
- Draft-first behavior: the script displays the message instead of sending it.
- No credentials or internal paths committed to the repository.

## Project structure

| Path | Purpose |
|---|---|
| [`liquidity_alerts_email.R`](liquidity_alerts_email.R) | Data preparation, HTML generation, and Outlook COM automation |
| [`.env.example`](.env.example) | Local recipient and threshold template |
| [`.gitignore`](.gitignore) | Protects local configuration and data |

## Requirements

- Windows with Microsoft Outlook configured.
- R 4.1 or newer.
- `RDCOMClient` and `dotenv`.

```r
install.packages("dotenv")

# RDCOMClient availability depends on the R/Windows environment.
# Install it from the source appropriate for your setup.
```

## Quick start

1. Copy `.env.example` to `.env`.
2. Replace the example recipients and, optionally, the thresholds.
3. Run the script from the repository root:

```r
source("liquidity_alerts_email.R")
send_email()
```

The result opens as an Outlook draft. Review the content and recipients manually.

## Configuration

| Variable | Default | Purpose |
|---|---:|---|
| `ALERT_TO` | `alerts@example.com` | Primary recipient |
| `ALERT_CC` | empty | Carbon-copy recipients |
| `THRESHOLD_GENERAL` | `5` | Default absolute change threshold |
| `THRESHOLD_SPECIAL` | `3` | Example lower threshold for a special case |

`.env` is ignored by Git. Never commit real recipients, credentials, client names, or confidential data.

## Limitations

- Outlook COM automation requires a compatible Windows desktop Outlook installation.
- HTML appearance varies by mail client; inspect the displayed draft before delivery.
- The sample uses mock data and does not implement scheduling, retries, or delivery tracking.

## Customization

Replace the mock frames with data from CSV/Excel, a governed database query, or an API. Keep extraction separate from `build_html_table()` and `build_alerts()` so presentation and alert logic remain easy to test.

For unattended delivery, replace draft display only after validating recipient controls, logging, retry behavior, Outlook security prompts, and institutional policy. The commented `mail$Send()` line is intentionally disabled.

## Troubleshooting

- If `COMCreate` fails, confirm Outlook and its profile are configured for the current Windows user.
- If `.env` values are missing, run from the repository root or load the file with an explicit path.
- If HTML differs across clients, keep styling simple and test desktop, web, and mobile rendering.
- Keep `mail$Display()` enabled while developing to prevent unintended sending.

## Quality checks

Every push runs [`quality.yml`](.github/workflows/quality.yml) on GitHub Actions, which parses
the R source on Linux without executing any Outlook-specific code:

```bash
Rscript -e "parse(file='liquidity_alerts_email.R')"
```

End-to-end behaviour must be tested on Windows with a configured Outlook profile.

## Author

Tiago Antunes

## License

Distributed under the [MIT License](LICENSE).
