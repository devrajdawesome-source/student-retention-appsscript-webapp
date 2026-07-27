# 🎓 Student Retention & Case Management Web App

A lightweight, full-stack operational workflow application built on top of **Google Apps Script** using **Google Sheets as a serverless database**. 

This system replaces raw sheet editing with a clean web interface, ensuring data hygiene, concurrency safety, immutable audit logs, and role-based access control (RBAC).
https://script.google.com/macros/s/AKfycbwrLNe4WZe692ZsuqL49Z2W5uPGCaiRM3gCkEA9WEthpqS3GnvdQJo-CPHwcz1TmWPxZw/exec
---

## 📸 Key Features & Architecture

* **🛡️ Data Hygiene & Concurrency Handling:** Uses `LockService` in Apps Script to prevent row corruption and race conditions during simultaneous multi-user updates.
* **🔐 Role-Based Access Control (RBAC):** Restricts data views and case reassignment capabilities based on user roles (`Admin`, `Lead`, `POC`).
* **📜 Immutable Audit Log:** Maintains full history by appending interaction records to a dedicated log sheet while preserving raw source data integrity.
* **⚡ Automated Background Sync:** Runs periodic background triggers (15-minute sync engine) to keep web app state aligned with incoming raw dataset rows.
* **📱 Clean & Responsive UI:** Built with vanilla HTML5, CSS3 (CSS variables, Grid/Flexbox), and JavaScript with optimistic state management and Toast feedback.

---

## 🛠️ Tech Stack

* **Frontend:** HTML5, CSS3, JavaScript (ES6+)
* **Backend:** Google Apps Script (JavaScript V8 Engine)
* **Database / Storage:** Google Sheets (Read-Only Source + Operational State Tables)
* **Execution Environment:** Google Workspace Web App Hosting

---

## 🗂️ Sheet Schema / Database Structure

The system operates across four primary data sheets:

1. **`Working Data - CT`** *(Source Sheet - Read Only)*: Primary data feed containing candidate records, overdue metrics, and initial statuses.
2. **`CT_WebApp_Cases`** *(Application Table)*: Consolidated table storing active case states, latest manual notes, and updated assignment keys.
3. **`CT_Interaction_Log`** *(Audit Log)*: Append-only log recording every user call interaction, follow-up date, and note entry.
4. **`CT_WebApp_Config`** *(Configuration)*: Stores operational dropdown options and user privilege mappings.

---

## 🚀 Getting Started / Setup Guide

### 1. Database Setup
1. Create a new Google Sheet.
2. Add a tab named **`Working Data - CT`** (or use the provided mock data generator script).

### 2. Deploy Apps Script
1. Open Google Sheets $\rightarrow$ **Extensions** $\rightarrow$ **Apps Script**.
2. Create `Code.gs` and copy the backend code into it.
3. Create an HTML file named `Index.html` and copy the frontend UI code into it.

### 3. Initialize Application
1. In the Apps Script editor, run the `setupApp()` function.
2. Refresh the Google Sheet. Use the custom menu **CT Web App** $\rightarrow$ **1. Initial Setup**.
3. Deploy as a Web App:
   * **Deploy** $\rightarrow$ **New Deployment**
   * **Select type:** Web app
   * **Execute as:** `Me`
   * **Who has access:** `Anyone` or `Anyone within organization`

---

## 📊 Mock Data Generator

A Python script is included in this repository to generate synthetic, randomized dataset files (`Dummy_CT_Dropout_Data.xlsx`) matching the schema for local testing without exposing real company data.

---

## 📄 License

Distributed under the MIT License. See `LICENSE` for more information.
