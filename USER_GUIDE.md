# 🛠️ User Guide: Outlook Email Management Dashboard

This guide explains how to set up and use the **Outlook Email Management Dashboard** for tracking and responding to emails efficiently.

## 🏁 Prerequisites
1.  **Browser**: Use **Microsoft Edge** or **Google Chrome** (required for folder connection).
2.  **Outlook**: Microsoft Outlook must be installed and logged in.
3.  **Project Folder**: All dashboard files must be kept in a single folder (e.g., `C:\OutlookDashboard`).

## 🚀 How to Start
1.  **Launch the Engine**: Double-click the `run.vbs` file.
    *   *Note: This starts the background sync. It will also automatically open the dashboard in your browser.*
2.  **Connect the Folder**: 
    *   Once the dashboard opens, click the 📂 **Connect Folder** button at the top.
    *   Select the folder where you saved the files.
    *   Click **"Allow"** or **"View Files"** in the browser popup (this gives the dashboard permission to talk to the Outlook engine).

## 📊 Key Features
### 1. Tracking & Editing
- Click **Edit** on any email to update its **Status**, **Priority**, or **Assignee**.
- If an email is "Unassigned", clicking Edit will automatically suggest your name.

### 2. Response Factory
- Click 🟪 **Respond** to reply to an email using a predefined template from your **Drafts folder**.
- If the draft contains placeholders like `[$USER_NAME]`, the dashboard will ask you to fill them in before generating the reply.

### 3. Settings (⚙️)
- **Mailbox Name**: Enter your primary email or a shared mailbox name (e.g., `Finance@company.com`).
- **Lists**: Customize your Status (e.g., `NEW, WIP, CLOSED`) and Priority options here.
- **Refresh**: Set how often the dashboard should sync (default is 60 seconds).
- **Audit Log Path**: Choose a folder where `OutlookAuditLogs.xlsx` will be stored.

## 📊 Audit Logging
Every action you take (Assigning, WIP, Replying, Closing) is automatically logged to an Excel file in your chosen path.
- **File Name**: `OutlookAuditLogs.xlsx`
- **Password**: The file is protected with password `AuditPass123` to prevent unauthorized manual editing.
- **Traceability**: Tracks exact timestamps for every stage of the email lifecycle.

## 🛑 Stopping the Engine
Since the background sync runs independently, you have two ways to stop it:
1.  **Dashboard Button**: Click the red 🛑 **Stop Engine** icon in the header. This tells the background script to exit safely.
2.  **Manual Stop**: 
    *   Press `Ctrl + Shift + Esc` to open **Task Manager**.
    *   Find `Microsoft ® Console Based Script Host` or `wscript.exe` in the list.
    *   Right-click it and select **End Task**.

## ❓ Troubleshooting
- **Dashboard not updating?** Ensure `run.vbs` is still running and you have clicked **Connect Folder** in the current session.
- **Chrome/Edge blocks the folder?** Click the "Connect Folder" button again to refresh permissions.
- **Engine Stopped unintentionally?** Simply double-click `run.vbs` again to restart the sync.
