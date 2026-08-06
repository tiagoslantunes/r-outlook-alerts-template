# Contributing

Contributions should keep the repository generic, sanitized, and draft-first.

1. Create a branch from `main`.
2. Do not add real recipients, company names, credentials, or production data.
3. Keep automatic sending disabled in examples.
4. Run `Rscript -e "parse(file='liquidity_alerts_email.R')"`.
5. Document any new environment variables in `.env.example` and the README.

Windows/Outlook-specific behavior should be manually verified before opening a pull request.
