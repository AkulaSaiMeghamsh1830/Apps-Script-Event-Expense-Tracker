# Apps-Script-Event-Expense-Tracker
# 🎉 Family Function Expense & Item Tracker

A cloud-hosted, mobile-friendly bill and expense tracker built on **Google Sheets**, **Google Drive**, and **Google Apps Script**. Designed to manage purchases, receipts, and budgets for family functions—with a full management interface for the organizer and a secure, view-only live report link for family members.

## 📋 Table of Contents

* [Overview](#-overview)
* [Screenshots](#-screenshots)
* [Key Features](#-key-features)
* [Project Architecture](#-project-architecture)
* [Getting Started](#-getting-started)
* [Running Local Tests](#-running-local-tests)
* [License](#-license)

## 🌟 Overview

Organizing a large family function involves tracking dozens of bills, managing multiple payers, and keeping family members informed in real time. This project turns Google Workspace into a reliable, zero-cost expense management system that runs entirely on Google's servers—complete with receipt photo uploads, verification workflows, audit logging, and automated nightly backups.

## 📸 Screenshots

> **Note for GitHub:** Create a `screenshots/` folder in your repository root and save your three screenshots with the filenames shown below (`dashboard.jpg`, `history.jpg`, `report.jpg`) so they render automatically.

| Live Expense Dashboard | Purchase History & Status Tracking |
| :---: | :---: |
| ![Live Expense Dashboard](screenshots/dashboard.jpg) | ![Purchase History](screenshots/history.jpg) |
| *Real-time totals, receipt counts, and category/date breakdowns* | *Searchable bill cards with payment method, payer, and verification badges* |

### View-Only Family Report & Exports
![Family Expense Report](screenshots/report.jpg)
*Shareable read-only report featuring clickable receipt links and one-tap **PDF**, **Excel**, and **CSV** exports.*

## ✨ Key Features

### For the Organizer (Owner App)
* **Multi-Item Bill Entry (`Index.html`):** Log purchases with multiple products per bill, instant live totals in INR (`₹`), and smart autocomplete suggestions for categories, sellers, and payers.
* **Receipt Capture & Drive Storage:** Snap bill photos or upload PDFs directly from a phone camera. Images are automatically compressed client-side and stored in a dedicated Google Drive `Receipts/` folder.
* **Bill Verification & Audit Trail:** Track bills through `Pending Review`, `Verified`, `Receipt Missing`, and `Needs Correction` statuses. Mistakes can be safely **Voided** (with reasons) rather than deleted, preserving a complete `AuditLog`.
* **Live Analytics Dashboard:** Visual breakdowns of total spending by category, date, payment method, and payer—both in the web app and via live `QUERY`/`SUMIFS` formulas in the Google Sheet.
* **Reliability & Automated Backups:** Uses unique submission IDs and script locks to prevent duplicate entries on double-taps or poor mobile connections, plus automatic nightly backups to Google Drive (retaining the latest 30 copies).

### For Family Members (View-Only Report)
* **Secret Link Access (`Report.html`):** Share a tokenized URL with family members so they can view live expense summaries and original Drive receipts without having edit access to the underlying data.
* **One-Tap Exports:** Download formatted **PDF**, **Excel (`.xlsx`)**, or **CSV** reports directly from the browser.

## 📂 Project Architecture

```text
expense-tracker/
├── Code.gs             # Server-side Apps Script APIs, Sheet/Drive logic, exports & backups
├── Index.html          # Main organizer web app UI (Add Purchase, History, Dashboard, Settings)
├── Report.html         # View-only family report UI with PDF/Excel/CSV export handlers
├── appsscript.json     # Apps Script manifest (V8 runtime, IST timezone, OAuth scopes)
├── SETUP.md            # Complete step-by-step deployment, recovery & troubleshooting guide
└── tests/
    ├── gas-mock.js     # In-memory mock of Google Apps Script services (Sheets, Drive, Locks)
    └── test.js         # Automated unit & integration test suite
```

## 🚀 Getting Started

For full instructions—including recovery steps, security details, and troubleshooting—see **[SETUP.md](./SETUP.md)**.

### Quick Deployment

1. **Create an Apps Script Project:** Go to [script.google.com](https://script.google.com) and create a **New project**.
2. **Add Project Files:**
   * Replace `Code.gs` with the contents of `Code.gs`.
   * Create two HTML files named **`Index`** and **`Report`** and paste the contents of `Index.html` and `Report.html`.
   * Enable `Show "appsscript.json" manifest file in editor` in **Project Settings** and paste `appsscript.json`.
3. **Run Initial Setup:** Select the **`setup`** function in the toolbar and click **Run**. This automatically creates your Drive folders (`Receipts/`, `Backups/`), sets up the protected Google Sheet tabs, and schedules the nightly backup trigger.
4. **Deploy as Web App:**
   * Click **Deploy** > **New deployment** > **Web app**.
   * Set **Execute as:** `Me` and **Who has access:** `Anyone with Google account`.
   * Open the generated `/exec` URL on your phone and add it to your home screen.

## 🧪 Running Local Tests

This project includes a Node.js test harness that simulates Google Sheets, Google Drive, and Apps Script locks in memory so you can validate business logic locally:

```bash
cd tests
node test.js
```

## 📄 License

Personal project built for family event expense tracking. Feel free to fork and adapt it for your own events!
