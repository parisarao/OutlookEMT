# 🛡️ Technical Security Audit: Outlook Email Dashboard

This document details the security architecture and data privacy standards of the Outlook Email Management Dashboard for IT security review.

## 1. Data Processing & External Connectivity
- **Zero External Calls**: The application does NOT connect to the internet. There are no `fetch`, `XMLHttpRequest`, or external API calls in the source code.
- **Local Synchronization**: Communications between the browser-based UI and Microsoft Outlook are strictly local, handled via temporary JSON bridge files within the application directory.
- **No Cloud Storage**: All data stays within the user's controlled local filesystem or network drive.

## 2. Permissions & Authorization
- **Administrative Rights**: The tool requires **NO administrative privileges**. 
- **User Context**: The background engine (`run.vbs`) executes under the current logged-in user's context, utilizing the **Outlook COM Object Model**. It can only access data the user already has permission to see in Outlook.
- **Browser Sandboxing**: The UI (`dashboard.html`) uses the **File System Access API**, which requires an explicit user gesture (clicking "Connect Folder") and mandatory browser-level approval to read/write files in the specified directory.

## 3. Technology Stack & Dependencies
- **UI Layer**: Vanilla HTML5, CSS3, and JavaScript (ES6). No third-party frameworks or external libraries (CDN or NPM).
- **Automation Layer**: VBScript (WSH). VBScript is used to interface with the Outlook MAPI store.
- **Data Bridges**:
    - `data.js`: Local storage for email summaries.
    - `config.json`: User settings and log paths.
    - `OutlookAuditLogs.xlsx`: Password-protected audit trail of all actions.

## 4. Audit & Traceability
- **Secure Logging**: The application utilizes the **Excel COM Object Model** to silently record lifecycle events.
- **Tamper Resistance**: Log files are created with **Write Reservation Passwords** and **ReadOnlyRecommendation** flags to discourage direct manipulation outside the dashboard.
- **Identifiers**: Each entry is keyed by the unique Outlook `EntryID` for absolute non-repudiation within the organization.

## 5. Threat Analysis
- **Execution Policy**: Modern IT environments may require `run.vbs` to be signed or allowed via Group Policy.
- **Data Sensitivity**: As email subjects and snippets are stored in `data.js` within the local folder, it is recommended to host the tool on an encrypted local drive or a secure department-level network share.

## 6. Security Verdict
The tool acts as a **local UI wrapper** for standard Outlook operations. It introduces no new network vectors or privilege escalation risks.
