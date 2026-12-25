<div align="center">

# 📦 Alpino(D2C) – NimbusPost Logistics & Shipping Analytics Dashboard

**Automated, server-less e-commerce logistics pipeline & interactive web dashboard built on Google Sheets and Google Apps Script.**

[![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-4285F4?style=for-the-badge&logo=google&logoColor=white)](https://developers.google.com/apps-script)
[![Google Sheets](https://img.shields.io/badge/Google%20Sheets-34A853?style=for-the-badge&logo=google-sheets&logoColor=white)](https://www.google.com/sheets/about/)
[![Chart.js](https://img.shields.io/badge/Chart.js-4.4.1-FF6384?style=for-the-badge&logo=chartdotjs&logoColor=white)](https://www.chartjs.org/)
[![SheetJS](https://img.shields.io/badge/SheetJS-xlsx%200.18.5-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](https://sheetjs.com/)
[![NimbusPost API](https://img.shields.io/badge/NimbusPost-API%20Integrated-037A3F?style=for-the-badge)](#architecture)

*Built for **Alpino** to track orders, shipment lifecycles, courier performance, RTO rates, state-wise demand, and freight charges in real time — with ₹0 BI licensing cost.*

[Key Features](#-key-features) • [Why Apps Script](#-why-google-apps-script-instead-of-excel-or-power-bi) • [Architecture](#-architecture) • [Setup Guide](#-setup--deployment)

</div>

---

> [!TIP]
> **Two-Way Actionable Dashboard:** Unlike static Excel files or read-only Power BI reports, this web app lets operations teams trigger **Refresh New** (recent 3–5 days in ~20s) and **Deep Sync** (multi-stage 21-day lookback) directly from the browser UI.

---

## ✨ Key Features

### 🔄 1. Automated & Resumable API Sync (`NimbusPost sync.js`)
- **Custom Google Sheets Menu (`NimbusPost Sync`)**: One-click controls for full history syncs, incremental refreshes, deep status lookbacks, custom date ranges, and duplicate cleanup.
- **Resumable Execution**: Automatically pauses at `300s` (safely under Apps Script's `360s` limit) and schedules a one-shot resume trigger so large multi-month syncs never time out.
- **Status Diffing (~90% Fewer Writes)**: Compares incoming `Status`, `Event Time`, and `RTO Status` against existing rows and writes only changed or new records.
- **Thread-Safe & Rate-Limit Aware**: Uses `LockService` to prevent concurrent runs, date-chunks requests (`per_page = 250`, `350ms` politeness delay), and retries HTTP `401`/`429`/`500` errors.
- **Nightly 3:00 AM Automation**: Time-driven trigger keeps delivery and RTO lifecycles up to date automatically.

### ⚙️ 2. Web App Backend (`dashboard_server.js`)
- **Single-Call Data Delivery**: Serves `Dashboard.html` via `doGet()` and loads Orders, Shipments, Warehouses, and Charges in one `getRawData()` call.
- **Auto-Deduplication on Read**: Deduplicates Orders (`Order ID + Product + Qty + SKU`) and Shipments (`Shipment ID`) so KPIs and revenue never double-count.
- **Dynamic Freight / Charges Detection**: Auto-detects single or monthly Shipment Charges sheets using flexible header matching and AWB normalization.

### 📊 3. Interactive Analytics Dashboard (`Dashboard.html`)
- **Instant Load (Stale-While-Revalidate)**: Renders cached data immediately from `localStorage` (`alpino_dashboard_cache`) while syncing fresh data in the background, plus auto-refreshes after the 3 AM nightly sync.
- **Multi-Dimensional Filters**: Filter simultaneously by **Date Range**, **Courier**, **Payment Type** (Prepaid / COD), **Shipment Status**, and **Warehouse**.
- **12 Live KPI Cards**: Total Shipments, Pending Pickup, Picked Up, In Transit, Out for Delivery, Delivered, RTO, Cancelled, Delivery Exceptions, Total Orders, Order Revenue (₹), and Shipping Charges (₹).
- **6 Chart.js Visualizations**: Shipment Status breakdown, Payment Type split, Top 8 Couriers, Top 8 Customer States, Daily Order Trend, and Daily Order Revenue (₹).
- **Dynamic Pivot Table Builder**: Cross-analyze by Courier, Warehouse, Payment Type, Customer State, or Status — aggregating Shipments Count, Total Revenue, Average Order Value, or Total Shipping Charges.
- **Clean Excel Exports (`.xlsx`)**: Export filtered, deduplicated Shipments, Orders, or Pivot Tables via SheetJS.

---

## 🆚 Why Google Apps Script Instead of Excel or Power BI?

| Capability | Traditional Excel | Power BI | This Project (Sheets + Apps Script) |
| :--- | :--- | :--- | :--- |
| **Data Ingestion** | Manual CSV downloads & copy-paste | Requires gateway / Power Query setup | **100% automated** API sync with 3 AM nightly triggers |
| **Two-Way Control** | Static workbook | Read-only dashboard | **Interactive**: trigger **Refresh New** & **Deep Sync** from the UI |
| **Cost & Licensing** | Office license per user | Paid Power BI Pro/Premium to share | **₹0 extra cost** — hosted natively on Google Workspace |
| **Version Control** | Multiple `final_v2.xlsx` copies | Workspace publishing required | **Single source of truth** via one Web App URL |
| **Data Integrity** | AWBs break into scientific notation (`1.23E+11`) | Manual DAX/Power Query rules | **Built-in AWB normalization**, auto-dedupe & charge matching |

<details>
<summary><b>💡 Click to expand: 4 High-Impact Advantages of Google Apps Script Here</b></summary>

1. **Zero-Touch API Automation**: Eliminates daily manual CSV exports from NimbusPost by chunking date ranges, handling pagination (`MAX_PAGES = 50`), and retrying transient API errors automatically.
2. **Built-In Scale & Execution Safety**: Status diffing (`getExistingIdRowMap`) skips ~90% of unchanged rows, while `LockService` and resumable triggers prevent timeouts and race conditions on 40K+ row sheets.
3. **Actionable Web App Without BI Licenses**: `HtmlService` turns Google Sheets into a custom-branded web app with Chart.js visuals, `localStorage` caching, and `.xlsx` exports accessible to any team member.
4. **Solves Real E-Commerce Data Edge Cases**: Prevents AWB scientific-notation corruption, separates multi-item Order rows from unique Shipments, and automatically merges monthly freight billing sheets.

</details>

---

## 🏗 Architecture

```mermaid
flowchart LR
    API["NimbusPost Seller API"] -->|"Date-chunked fetch + retry"| SYNC["NimbusPost sync.js\n(Apps Script Sync Engine)"]
    SYNC -->|"Status diffing & UPSERT"| SHEETS[("Google Sheets\nOrders · Shipments · Couriers\nWarehouses · Charges · Settings")]
    SHEETS -->|"getRawData() + Dedupe\n+ AWB Normalization"| SERVER["dashboard_server.js\n(Apps Script Web App)"]
    SERVER -->|"HtmlService + JSON"| UI["Dashboard.html\n(Chart.js · Pivot · SheetJS)"]
    UI -->|"Refresh New / Deep Sync"| SYNC
```

---

## 📁 Project Structure

| File | Role | Highlights |
| :--- | :--- | :--- |
| [`NimbusPost sync.js`](NimbusPost%20sync.js) | Data Pipeline & Automation | Custom menu, `Settings` auto-setup, chunked API sync, status diffing, deduplication, 3 AM trigger |
| [`dashboard_server.js`](dashboard_server.js) | Web App Backend | `doGet()`, `getRawData()`, AWB normalization, dynamic charge-sheet parser, diagnostics |
| [`Dashboard.html`](Dashboard.html) | Frontend Web App | Alpino-themed UI, 12 KPIs, 6 Chart.js charts, searchable tables, pivot builder, `.xlsx` exports |

---

## 🚀 Setup & Deployment

<details>
<summary><b>📋 Step-by-Step Deployment Guide (Google Sheets + Apps Script)</b></summary>

1. **Create a Google Sheet** and open **Extensions → Apps Script**.
2. **Add the Script Files**:
   - Create two `.gs` files and paste the contents of `NimbusPost sync.js` and `dashboard_server.js`.
   - Create an HTML file named `Dashboard` and paste the contents of `Dashboard.html`.
3. **Configure API Credentials**:
   - In Apps Script, open **Project Settings → Script Properties** and add:
     - Key: `NimbusPostApiKey`
     - Value: *Your NimbusPost Seller Panel API Key*
   - *(Alternatively, run any sync once to auto-generate the `Settings` sheet and fill in your API key and start date.)*
4. **Run Initial Sync**:
   - Reload the Google Sheet and open **NimbusPost Sync → Sync All History (From 1st April)**.
   - Optionally enable **NimbusPost Sync → Enable Automatic Daily Sync (3 AM)**.
5. **Deploy as Web App**:
   - Click **Deploy → New deployment → Web app**, choose your access level, and open the deployed URL.

</details>

---

## 🔒 Security Note

- API keys are never hardcoded in the repository (`HARDCODED_API_KEY` is intentionally blank) and are loaded securely via Google Apps Script `PropertiesService` or the private `Settings` sheet.
