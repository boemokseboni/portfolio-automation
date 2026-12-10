# Portfolio Automation

**Automated daily, weekly and monthly reports for a personal investment portfolio, built in PowerShell with an R optimization model, and designed with Identity & Access Management (IAM) practices from the start.**

> Status: **Phase 1 of 6 complete** (reporting, scheduling, email delivery). Phase 2 (IAM hardening) in progress.

**[View the live demo dashboard](https://boemokseboni.github.io/portfolio-dashboard-demo.html)**

![Dashboard preview](docs/dashboard-preview.png)

*Public preview: dollar amounts are placeholders. The real values are never written to the public file.*

---

## What it does

Every weekday afternoon a scheduled task builds a phone-friendly dashboard of my portfolio and delivers it to me:

- **Daily** (Mon-Thu): today's change, holdings, anything that needs attention.
- **Weekly** (Fri): the full dashboard, including a look-through **sector split** compared with the world market, US vs. international mix, market pulse and a watchlist.
- **Monthly** (first weekday): last month's results and a reminder to refresh the brokerage data. In Phase 3 it will also carry the R model's rebalance plan.

Each report:
- separates **Action items** (things I can act on) from **Good to know** (moves, and what they mean for me), judged against my own allocation rules
- is emailed to me as the email body, with a PDF attached
- is saved as HTML and PDF in a synced folder
- triggers a short push notification on my phone

## How it works

```mermaid
flowchart LR
    A[Fidelity transaction CSV] --> B[Run-PortfolioReport.ps1]
    C[Market prices and sector data] --> B
    S[settings.json: bands, thresholds] --> B
    B --> D[HTML dashboard + PDF]
    B --> E[Gmail API: send-only OAuth]
    B --> F[ntfy push]
    B --> G[Audit log]
    T[Windows Task Scheduler] -->|daily / weekly / monthly| B
    R[R optimization model] -.->|Phase 3| B
```

1. Reads the brokerage transaction history and rebuilds positions, cash and deposits, using the same logic as my R model (validated: both produce identical results).
2. Gets prices for holdings, a benchmark, broad-market funds and a watchlist.
3. Works out the period change and what each holding added or subtracted.
4. Checks rules: weight bands, near-the-edge warnings, big moves, idle cash, stale data.
5. Builds the dashboard (email-safe HTML) and a PDF.
6. Delivers it by email and push, and writes one audit-log line per run.

## Security design

This project doubles as hands-on IAM practice. The design choices:

| Area | What I did | Why |
|---|---|---|
| **Least privilege (email)** | Gmail access through **OAuth** with only the `gmail.send` scope | The script can send mail; it cannot read, search or delete it |
| **Secret storage** | OAuth refresh token encrypted with Windows DPAPI (`Export-Clixml`); the client secret file deleted after setup | The token only decrypts for my Windows account on my machine |
| **Revocation** | Access can be removed instantly from the Google account permissions page | Cutting off an app shouldn't require changing a password |
| **App registration** | Published OAuth app with public [home](https://boemokseboni.github.io/portfolio-reports.html) and [privacy](https://boemokseboni.github.io/portfolio-reports-privacy.html) pages; unverified (personal use) | How identity providers require apps to identify themselves |
| **Script trust** | Execution policy `RemoteSigned`, scoped to my user only | Downloaded scripts must be unblocked or signed |
| **Audit logging** | Every run records time, mode, account, machine, status, outputs and errors | Accountability and troubleshooting |
| **Access review** | Each report reads the project folder's ACL and flags broad groups (Everyone, Users) with access | Continuous check on who can read financial files |
| **Monitoring my own access** | If the Gmail token stops working, the push notification says so | Failures shouldn't be silent |
| **Privacy by design** | Push notifications carry percentages only; a `-Redact` mode replaces every dollar amount *before* writing public copies | Hiding data isn't the same as removing it |
| **Repository hygiene** | Real settings, tokens, logs, reports and brokerage data excluded via `.gitignore`; `settings.example.json` provided | Secrets and personal data never reach version control |

**Planned in Phase 2:** a dedicated **service account** to run the tasks, locked-down folder permissions, secrets moved into an encrypted vault (`SecretManagement`) with rotation, and **code-signed scripts** replacing the temporary `-ExecutionPolicy Bypass`.

## Project roadmap

| Phase | Scope | Status |
|---|---|---|
| 1 | Reports, alerts, push, PDF, email, scheduling, audit log | Done |
| 2 | IAM hardening: service account, permissions, vault, signing | In progress |
| 3 | R model hookup: rebalance plan and deposit split in the monthly report | Planned |
| 4 | News and sentiment with a plain-English "what happened" summary | Planned |
| 5 | Deposit watcher: run automatically when new cash is usable | Planned |
| 6 | Cloud move with Microsoft Entra ID; private web dashboard behind sign-in | Planned |

## Repository layout

```
portfolio-automation/
  Automation/
    Run-PortfolioReport.ps1    main script (Daily / Weekly / Monthly)
    Register-ReportTasks.ps1   creates the three scheduled tasks
    Setup-GmailOAuth.ps1       one-time Gmail connection (send-only)
    Gmail-Send.ps1             Gmail API helper
    settings.example.json      copy to settings.json and fill in
    sectors.csv                saved sector weights (auto-refreshed)
  docs/                        screenshots
  .gitignore
  README.md
```

The scripts expect to live in an `Automation` folder inside a project folder; the brokerage CSV path is set in `settings.json`, relative to the project folder.

## Running it

Requirements: Windows, Windows PowerShell 5.1 or PowerShell 7, Microsoft Edge (for PDFs), a Fidelity `Accounts_History.csv` export.

```powershell
cd .\Automation
Copy-Item settings.example.json settings.json   # then edit it
Get-ChildItem | Unblock-File

.\Run-PortfolioReport.ps1 -Mode Weekly -NoNotify -Open   # test run
.\Run-PortfolioReport.ps1 -Mode Weekly -Redact -Open     # public-safe copy
.\Register-ReportTasks.ps1                               # schedule all three
```

Optional delivery:
- **Push:** install the ntfy app, choose a long random topic, put it in `settings.json`.
- **Email:** create a Google Cloud OAuth client (Desktop app, `gmail.send` scope), then run `.\Setup-GmailOAuth.ps1` and set `"Enabled": true` under `Email`.

## What I learned

- PowerShell automation end to end: scheduled tasks, REST APIs, HTML generation, headless PDF printing, error handling and logging.
- OAuth 2.0 in practice: app registration, consent screens, scopes, PKCE, refresh tokens, publishing vs. testing modes.
- The difference between hiding data and removing it, between a file attribute and a permission, and between an Allow and a Deny rule.
- Validating a new pipeline against an existing one (PowerShell vs. R) before trusting it.

## Disclaimer

A personal learning project. It reports on my own portfolio against my own rules and is not financial advice.

---

Built by [Boemo Seboni](https://boemokseboni.github.io)
