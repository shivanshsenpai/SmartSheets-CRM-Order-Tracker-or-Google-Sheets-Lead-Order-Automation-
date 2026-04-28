# SmartSheets CRM & Order Tracker 📊🚀

A robust Google Apps Script solution designed to transform standard Google Sheets into an automated CRM, order tracking system, and sales incentive calculator. 

This script automates lead management, generates dynamic tracking links, sends context-aware WhatsApp notifications to customers, and calculates monthly employee incentives—all driven by a centralized, easy-to-update configuration file.

## ✨ Features

* **⚙️ Centralized Configuration:** Manage all spreadsheet IDs, sheet names, column indices, and business rules from a single `CONFIG` object. No need to hunt through code to make structural changes.
* **🚚 Automated Order Tracking:** Cross-references source data to generate accurate `17track` links based on specific courier codes and delivery regions.
* **💬 Dynamic WhatsApp Messaging:** Generates 1-click WhatsApp links with pre-filled messages that adapt to the current order status (e.g., Transit, Out for Delivery, Delivered, COD Confirmation, Returns).
* **🔄 Lead Flow Automation:** Seamlessly manages lead statuses (`Lead` ➡️ `Follow up` ➡️ `Closed`). Automatically archives closed leads to a History sheet while preventing duplicates.
* **💰 Incentive Calculator:** Automatically calculates multi-tier monthly sales commissions and bonuses based on delivered orders, outputting a formatted summary directly into the sheet.
* **🔒 Cell Locking & Data Validation:** Prevents accidental overwrites on specific status columns (like "Sent" or "Completed") and enforces required data fields before a lead can be marked as Closed.

## 🛠️ Setup & Installation

1. Open your Google Sheet and navigate to **Extensions > Apps Script**.
2. Clear the default code and paste the provided script.
3. Update the `CONFIG` object at the top of the file:
   * Replace `'YOUR_SOURCE_SPREADSHEET_ID_1'` with your actual Sheet IDs.
   * Update sheet names and column indices to match your layout.
   * Customize your business name, contact info, and WhatsApp message templates.
4. Save the project and run `runAllOperations()` once to grant the necessary Google Workspace permissions.

## 🚀 Usage

* **Automated Syncing:** Run the `runAllOperations()` function to pull fresh data, update tracking links, and refresh incentive calculations. (Tip: You can set this up on a time-driven trigger in Apps Script to run automatically every few hours).
* **Real-time Lead Updates:** The script uses an `onEdit(e)` trigger. Simply editing a status dropdown in your Lead or Follow-up sheets will instantly move data or update statuses according to your rules.

## ⚠️ Notes
* **Column Indices:** Remember that Apps Script arrays are `0-indexed` (Column A = 0), but spreadsheet formulas/methods are `1-indexed` (Column A = 1). The `CONFIG` object uses 0-indexed values for array processing.
* Ensure your source and target sheets have consistent data types (e.g., phone numbers are properly formatted) for the WhatsApp generation to work correctly.
