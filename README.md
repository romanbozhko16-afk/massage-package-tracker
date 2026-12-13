# Massage Package Tracker

Zero-cost massage package tracking and automated SMS receipts powered by **Google Sheets**, **Google Apps Script**, a built-in **Mobile Web Panel**, and optional **Apple Shortcuts** automation.

Built for independent massage therapists who sell multi-session packages (such as couples packages with separate counters for body massages and facials) and want clean client accountability without paying for Twilio, Make, or heavy CRM tools.

> Пошаговая инструкция на русском: [docs/SETUP_RU.md](docs/SETUP_RU.md)

## Features

- **Built-in iPhone Web Panel (Add to Home Screen):** Clean mobile dashboard served directly from Google Apps Script. Log a session in one tap, see remaining balances with progress bars, view recent visits, and tap **Open in Messages (Send SMS)** to launch iMessage/SMS pre-filled with the client's phone number and formatted receipt.
- **Flexible package slots (up to 3 per package):** Default starter row is pre-configured for a couples package (8 Her Body Massages, 8 His Body Massages, 4 Facial Massages), and works equally well for individual packages by setting unused slots to `0`.
- **Full audit trail:** Every session is recorded in an append-only `Visit Log` with a sequential `Ref #` (`#001`, `#002`, ...) matching the text receipt sent to the client.
- **6-month expiration tracking:** Automatically calculates expiration dates from the package start date using calendar-safe date math (immune to DST and timezone drift).
- **2-month and 1-month expiration reminders:** Works either via a 1-click daily Google email check + mobile panel banner, or fully automated via a 6-block daily Apple Shortcuts Automation that sends SMS directly from the therapist's iPhone.
- **Mistake-proof controls:**
  - Duplicate tap lock (blocks logging the same service twice within 3 minutes, while still allowing different services back-to-back on the same visit).
  - Contextual `Undo` action marks the last visit `VOID` in the log, restores the balance, and prepares a short correction SMS.
  - Blocks logging against exhausted slots or expired packages.
- **One-click spreadsheet setup:** Running `Massage Tracker -> 1. Setup / Repair Sheet` creates all three tabs (`Packages`, `Visit Log`, `Settings`), formulas, dropdowns, formatting, secret token, and an auto-built iPhone Panel link.

## Repository Structure

```text
src/Code.gs          Google Apps Script backend, mobile Web App UI, and sheet setup menu
tests/test_script.js Local Node.js test suite (21 scenarios, zero dependencies)
docs/SETUP_RU.md     Complete Russian setup guide (5-minute walkthrough)
```

## Quick Start

1. Create a blank Google Sheet (`sheets.new`) and open **Extensions -> Apps Script**.
2. Paste [`src/Code.gs`](src/Code.gs) into `Code.gs` and save.
3. Reload the spreadsheet and run **Massage Tracker -> 1. Setup / Repair Sheet**.
4. In `Packages`, replace the placeholder phone number with your test number (then the client's real number) and check the start date.
5. In `Settings`, optionally set `Therapist / Studio Name` and `Email Copy For Reminders`.
6. In Apps Script, click **Deploy -> New deployment -> Web app** (`Execute as: Me`, `Who has access: Anyone`) and paste the `/exec` URL into `Settings!B10`.
7. Open the auto-generated `iPhone Panel Link` (`Settings!B11`) in Safari on iPhone and tap **Share -> Add to Home Screen**.

## Sample Client SMS

**After a logged session:**

```text
Hi Olga! Thank you for your visit today.

Session recorded: His Body Massage (#1 of 8)
Date: Dec 12, 2026 at 2:20 PM
Ref: #002

Remaining balance:
• Her Body Massage: 8 of 8 left
• His Body Massage: 7 of 8 left
• Facial Massage: 4 of 4 left

Package valid through: Jun 12, 2027

Warmly,
Elena
```

**Automatic 1-month expiration reminder:**

```text
Hi Olga! Friendly reminder that 1 month remains on your massage package (valid through Jun 12, 2027).

Remaining balance:
• Her Body Massage: 7 of 8 left
• His Body Massage: 7 of 8 left

Please reach out soon so we can reserve convenient times before your package expires!

Warmly,
Elena
```

## Running Tests

Requires Node.js 18+ (no external dependencies):

```bash
npm test
```

## License

MIT
