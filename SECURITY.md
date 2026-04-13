# Security Policy

## Scope

CalBlock is a self-hosted Google Apps Script that runs inside the user's own
Google account. It does not operate a CalBlock-managed backend service, shared
server, or persistent user-data store.

Security concerns for this project are typically limited to:

- accidental disclosure of live `CalBlock-*.gs` copies or API keys
- unsafe handling of Google account credentials or calendar access
- bugs in the latest script that could expose more calendar data than intended

## Supported Versions

Security fixes are provided for the latest `main` branch only.

## Reporting a Vulnerability

Please do not open public issues for suspected vulnerabilities.

- Open a GitHub Security Advisory: https://github.com/onderay/calblock/security/advisories/new
- Or email: onderay@users.noreply.github.com

Include reproduction steps, impact, and any relevant Apps Script logs. Reports
will be triaged through the advisory thread or email.
