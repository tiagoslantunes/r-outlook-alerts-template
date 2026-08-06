# Outlook Alerts Email — R Template

<p align="center">
  <strong>Build a styled monitoring email and preview it safely in Microsoft Outlook.</strong><br>
  A sanitized Windows/R template using mock fund data and environment-based configuration.
</p>

<p align="center">
  <a href="https://www.r-project.org/"><img alt="R" src="https://img.shields.io/badge/R-4.1%2B-276DC3?logo=r&logoColor=white"></a>
  <a href="https://github.com/tiagoslantunes/r-outlook-alerts-template/actions/workflows/quality.yml"><img alt="Quality checks" src="https://github.com/tiagoslantunes/r-outlook-alerts-template/actions/workflows/quality.yml/badge.svg"></a>
  <a href="LICENSE"><img alt="MIT License" src="https://img.shields.io/badge/license-MIT-green"></a>
  <img alt="Platform" src="https://img.shields.io/badge/platform-Windows%20%2B%20Outlook-0078D4?logo=microsoftoutlook&logoColor=white">
</p>

The script generates three HTML tables, evaluates configurable alert thresholds, and opens an Outlook draft for human review. It contains no real recipients, company references, credentials, or production data.

> This repository is a demonstration template. Review security, compliance, and Outlook automation policies before adapting it to an organization.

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

## Customization

Replace the mock frames with data from CSV/Excel, a governed database query, or an API. Keep extraction separate from `build_html_table()` and `build_alerts()` so presentation and alert logic remain easy to test.

For unattended delivery, replace draft display only after validating recipient controls, logging, retry behavior, Outlook security prompts, and institutional policy. The commented `mail$Send()` line is intentionally disabled.

## Validation

The automated workflow parses the R source on Linux without executing Outlook-specific code:

```bash
Rscript -e "parse(file='liquidity_alerts_email.R')"
```

End-to-end behavior must be tested on Windows with a configured Outlook profile.

## Troubleshooting

- If `COMCreate` fails, confirm Outlook and its profile are configured for the current Windows user.
- If `.env` values are missing, run from the repository root or load the file with an explicit path.
- If HTML differs across clients, keep styling simple and test desktop, web, and mobile rendering.
- Keep `mail$Display()` enabled while developing to prevent unintended sending.

## Author

Tiago Antunes

## License

Distributed under the [MIT License](LICENSE).
