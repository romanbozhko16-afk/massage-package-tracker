# Massage Package Tracker

Zero-cost massage package tracking and automated SMS receipts powered by **Google Sheets**, **Google Apps Script**, and **Apple Shortcuts**.

Built for independent massage therapists who sell multi-session packages (such as couples packages with separate counters for body massages and facials) and want clean client accountability without paying for Twilio, Make, or heavy CRM tools.

> Подробная пошаговая инструкция на русском: [docs/SETUP_RU.md](docs/SETUP_RU.md)

## Features

- **Flexible package slots (up to 3 per package):** Default starter row is configured for a couples package (8 Her Body Massages, 8 His Body Massages, 4 Facial Massages), and works equally well for individual packages by setting unused slots to `0`.
- **SMS directly from the therapist's iPhone:** Uses Apple Shortcuts `Send Message` instead of paid SMS gateways, so clients receive texts in their normal iMessage/SMS thread.
- **Full audit trail:** Every session is recorded in an append-only `Visit Log` with a sequential `Ref #` (`#001`, `#002`, ...) matching the text receipt sent to the client.
- **6-month expiration tracking:** Automatically calculates expiration dates from the package start date using calendar-safe date math (immune to DST and timezone drift).
- **Automatic 2-month and 1-month expiration reminders:** A daily silent iPhone Automation checks due packages and sends polite reminder texts with the exact remaining balance (only if unused sessions remain).
- **Mistake-proof controls:**
  - Duplicate tap lock (blocks logging the same service twice within 3 minutes, while still allowing different services back-to-back on the same visit).
  - Contextual `Undo Last` action marks the last visit `VOID` in the log, restores the balance, and prepares a short correction SMS.
  - Blocks logging against exhausted slots or expired packages.
- **One-click spreadsheet setup:** Running `Massage Tracker -> 1. Setup / Repair Sheet` creates all three tabs (`Packages`, `Visit Log`, `Settings`), formulas, dropdowns, formatting, and a 24-character secret token automatically.

## Repository Structure

```text
src/Code.gs          Google Apps Script backend & sheet setup menu
tests/test_script.js Local Node.js test suite (20 scenarios, zero dependencies)
docs/SETUP_RU.md     Complete Russian setup guide (Google Sheets + iPhone Shortcuts)
```

## Quick Start

1. Create a blank Google Sheet and open **Extensions -> Apps Script**.
2. Paste the contents of [`src/Code.gs`](src/Code.gs) into `Code.gs` and save.
3. Reload the spreadsheet and run **Massage Tracker -> 1. Setup / Repair Sheet**.
4. In the `Settings` tab, copy your generated `Secret Token` and optionally set `Therapist / Studio Name`.
5. In the `Packages` tab, fill in the client name, phone number, start date, and session totals.
6. In Apps Script, click **Deploy -> New deployment -> Web app** (`Execute as: Me`, `Who has access: Anyone`) and copy the `/exec` URL.
7. Set up the two Apple Shortcuts on iPhone (main **Log Massage** home-screen button + daily **Time of Day** automation for reminders). See [docs/SETUP_RU.md](docs/SETUP_RU.md) for the exact block-by-block list.

## Sample Client SMS

**After a logged session:**

```text
Hi Sarah! Thank you for your visit today.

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
Hi Sarah! Friendly reminder that 1 month remains on your massage package (valid through Jun 12, 2027).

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
