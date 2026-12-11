# Outlook alerts email in R

An R script that builds an HTML alerts email from per-fund percentage changes and opens it in Outlook as a draft, so a person reviews it before it goes out. The email has three tables (negative outliers, top performers and lowest performers) and an alert line for each negative outlier whose absolute change is above a threshold. The script uses mock data and contains no real recipients, company names or credentials.

It needs Windows and desktop Outlook, because it drives Outlook through COM automation with `RDCOMClient`.

## Setup

You need R, desktop Outlook with a configured profile, and the `RDCOMClient` and `dotenv` packages. `dotenv` is on CRAN; where to get `RDCOMClient` depends on your R and Windows versions.

1. Copy `.env.example` to `.env` and set the recipients, and the thresholds if you want different ones.
2. From the repository root, run:

```r
source("liquidity_alerts_email.R")
send_email()
```

The email opens as a draft (`mail$Display()`). Automatic sending (`mail$Send()`) is commented out on purpose. Turn it on only after checking recipients, logging, retries, Outlook's security prompts and your organisation's rules.

## Configuration

| Variable | Default | Meaning |
|---|---:|---|
| `ALERT_TO` | `alerts@example.com` | Recipient |
| `ALERT_CC` | empty | CC recipients |
| `THRESHOLD_GENERAL` | `5` | Alert when the absolute change, in %, is above this |
| `THRESHOLD_SPECIAL` | `3` | Lower threshold, applied in the example to "Special Fund" |

`.env` is git-ignored, so real recipients stay out of the repository.

## Adapting it

Replace the three mock data frames at the top of `send_email()` with your own source: a CSV or Excel file, a database query or an API. Keep the data loading apart from `build_html_table()` and `build_alerts()`, so the formatting and the alert rule stay easy to test. Mail clients render HTML differently, so check the draft in desktop, web and mobile clients.

If `COMCreate` fails, check that Outlook and its profile are set up for the current Windows user. If the `.env` values are not picked up, make sure you are running from the repository root.

## Tests

CI ([quality.yml](.github/workflows/quality.yml)) parses the script on Linux and checks that `.env.example` has the expected keys. It cannot run the Outlook part, which has to be tried on Windows.

## Licence

[MIT](LICENSE).
