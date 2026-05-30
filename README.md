# RPA Supplier Document Upload Bot

An unattended UiPath RPA process that automates the bulk upload of product compliance documents (Declaration, EMC, RoHS, SCCP, Phthalates, etc.) to a supplier portal, verifies that each document moves to the APPROVED state, and reviews the External Tracking material-status grid afterwards.

---

## Table of Contents

- [Overview](#overview)
- [Prerequisites](#prerequisites)
- [Project Structure](#project-structure)
- [Configuration](#configuration)
- [Execution Flow](#execution-flow)
- [Document Categories](#document-categories)
- [Error Handling & Notifications](#error-handling--notifications)
- [Testing](#testing)
- [Deployment](#deployment)

---

## Overview

| Field | Value |
|---|---|
| Project Name | SupplierDocUploadRPA |
| Description | Automated upload of product compliance documents to a supplier portal |
| Version | 1.0.1 |
| UiPath Studio | 20.10.2+ |
| Target Framework | .NET Framework (Legacy) |
| Expression Language | C# |
| Entry Point | `Main.xaml` |
| Pattern | REFramework state machine |

The bot reads a pending product list from a configured Excel work file, logs into the supplier portal in Chrome, and for every product opens its **Documents** tracking list. For each required compliance document the bot clicks **Browse Files**, uploads the matching local file, and waits for the portal to flip the row to **APPROVED**. Failures are flagged in red but do not stop the run; per-row outcomes are written back to a result Excel. After the document loop, the bot switches to the **External Tracking** tab to read each regulatory standard's material-tracking status (Standard / Performance Tracking).

---

## Prerequisites

- **UiPath Studio** 20.10.x or later (Legacy project)
- **Microsoft Office** (Outlook + Excel) installed and configured on the robot machine
- **Google Chrome** with the UiPath Chrome Extension installed
- **Network access** to the supplier portal
- **SMTP server** credentials for outbound report email
- An Outlook account for inbound work items and outbound report mail

### Key UiPath Package Dependencies

| Package | Version |
|---|---|
| UiPath.System.Activities | 20.10.1 |
| UiPath.UIAutomation.Activities | 20.10.6 |
| UiPath.Mail.Activities | 1.9.3 |
| UiPath.Excel.Activities | 2.9.3 |
| UiPath.Credentials.Activities | 1.1.6479.13204 |
| UiPath.FTP.Activities | 1.0.7495.12930 |
| Microsoft.Activities.Extensions | 2.0.6.9 |
| SGS-CSTC.Activities.LocalLog | 1.0.0 |
| CompressDirectoryActivities | 1.0.0 |
| VVaidya.AutoCloseMessageBox.Activities | 1.0.4 |
| SharpZipLib | 1.3.3 |

All custom NuGet packages are included under `Project/Activity/`.

---

## Project Structure

```
SupplierDocUploadRPA/
├── README.md
└── SupplierDocUploadRPA/
    ├── Config.xlsx                            # top-level config snapshot
    └── Project/
        ├── Main.xaml                          # Entry point — REFramework state machine
        ├── project.json                       # UiPath project manifest & dependency list
        │
        ├── Config/
        │   └── Config.xlsx                    # Runtime settings, constants, credentials
        │
        ├── Framework/                         # Reusable utility workflows
        │   ├── InitAllSettings.xaml           # Loads Config.xlsx into a runtime Dictionary
        │   ├── GetAppCredentials.xaml         # Retrieves stored application credentials
        │   ├── DoConfig.xaml                  # Applies configuration values at runtime
        │   ├── CreatePath.xaml                # Creates required directory paths
        │   ├── CreateTransactionDataTable.xaml# Initializes the transaction data structure
        │   ├── InitFullNameMapping.xaml       # Builds the full-name mapping dictionary
        │   ├── getOutLookEmail.xaml           # Fetches inbound work items from Outlook
        │   ├── SendTemplateMail.xaml          # Sends templated email responses
        │   ├── WriteIntoResult.xaml           # Writes processing results to output files
        │   ├── TakeScreenshot.xaml            # Captures screenshots for audit/debug
        │   ├── QueueProcess.xaml              # Queue transaction management
        │   ├── QueueWriteLock.xaml            # Acquires a write lock on the queue
        │   ├── QueueUnLock.xaml               # Releases the queue write lock
        │   └── listOfDictToDT.xaml            # Converts a list of dictionaries to DataTable
        │
        ├── Process/                           # Business logic workflows
        │   ├── CleanupAndPrep.xaml            # Pre-run cleanup — kill Chrome/Excel etc.
        │   ├── CloseAllApplications.xaml      # Gracefully closes open applications
        │   ├── KillAllProcesses.xaml          # Force-terminates lingering processes
        │   ├── ProcessTransaction.xaml        # Per-transaction dispatcher
        │   │
        │   └── Portal/                        # Supplier-portal-specific automation
        │       ├── BeginRun.xaml              # Open browser & log in
        │       ├── ChromePortal.xaml          # Page navigation & element handling
        │       ├── GetExcelData.xaml          # Read the pending product list
        │       ├── CompressDirectory.xaml     # Zip a product's document folder
        │       ├── HandleProcess.xaml         # Main document upload + verify loop
        │       ├── HandleProcessSimplify.xaml # Simplified upload variant
        │       ├── EntryAdditionalHeaderInfor.xaml # Header field entry
        │       ├── EntryLineItemBaseInfo.xaml # Line-item field entry
        │       ├── SingleRelease.xaml         # Per-document release sub-flow
        │       └── SendDailyReport.xaml       # Daily summary email
        │
        ├── Activity/                          # Local NuGet package cache
        │   └── *.nupkg                        # Custom and third-party activity packages
        │
        ├── Data/In/                           # Input drop folder
        │
        └── Test/                              # Test workflows for development use
            ├── TestSequence.xaml
            └── TestSequence02.xaml
```

---

## Configuration

All runtime parameters are managed through Excel files in `Project/Config/`. **Do not hard-code values in workflows.**

### Config.xlsx

Holds runtime configuration:

| Key group | Purpose |
|---|---|
| `AppUrl` / `AppUser` / `AppPassword` | Portal URL and login credentials (Windows Credentials supported via the `ServiceAccount` flag) |
| `AppSmtpServer` / `AppSmtpPort` / `AppSmtpAccount` / `AppSmtpPassword` / `AppReceiver` | SMTP settings for the daily report mail |
| `WorkFolder` / `DoneFile` / `ExScreenshotsPath` / `DailyReport` | I/O folders |
| `MaxRetryNumber`, `timeout_short` / `timeout_normal` / `timeout_long` / `timeout_veryLong` | Retry and timeout settings |
| `FieldMappingList` / `AppFCodeEmailMappingList` | Paths to the field-mapping and FCode→email mapping Excel files |
| `Environment` (`PROD` / etc.) | Selects the target environment |

> Credential fields and any field named `Private:*` or containing `password` are excluded from UiPath logs automatically.

### Mapping files

| File | Purpose |
|---|---|
| `MappingList.xlsx` | Field-position mapping for the input Excel — decouples column ordering from workflow code |
| `EmailMappingList.xlsx` | Maps FCode → recipient email for the daily report |

### Local NuGet feed

The `Project/Activity/` directory serves as a local NuGet package source. Add it to UiPath Studio's package sources before opening the project:

**Manage Sources → Add → Point to** `<project_root>/Project/Activity/`

---

## Execution Flow

```
Main.xaml
  │
  ├─ 1. Cleanup & Init
  │     CleanupAndPrep       — kill Chrome/Excel/leftover processes
  │     InitAllSettings      — load Config.xlsx into Dictionary
  │     GetAppCredentials    — retrieve application credentials
  │
  ├─ 2. Transaction Setup
  │     getOutLookEmail      — pull pending work items from Outlook
  │     GetExcelData         — read the pending product list
  │     CreateTransactionDataTable — build the transaction queue
  │
  ├─ 3. Browser Setup
  │     BeginRun             — open Chrome, log in to the supplier portal
  │     ChromePortal         — page navigation, element handling
  │
  ├─ 4. Per-product Upload Loop
  │     ProcessTransaction
  │       └─ Portal/HandleProcess
  │             For each compliance document row:
  │               • CompressDirectory — zip the matching document folder
  │               • Click "Browse Files", upload the file
  │               • Wait for the row to flip to APPROVED (green)
  │               • Flag failures (red) in the result Excel
  │
  ├─ 5. External Tracking Review
  │     Switch to the External Tracking tab
  │     Read each regulatory standard's Standard / Performance Tracking status
  │
  ├─ 6. Result Logging & Notification
  │     WriteIntoResult      — write per-row outcome back to the result Excel
  │     SendDailyReport      — send the daily summary email
  │
  └─ 7. Cleanup
        CloseAllApplications
        KillAllProcesses
```

---

## Document Categories

For each product the bot loops over the required compliance documents in the portal's Documents grid. Categories observed in a typical run:

| Category | Sample document codes |
|---|---|
| Conformity / Declaration | Declaration, DoC, LETTER OF GUARANTEE |
| EMC | EMC, EN 55015, EN 61547 |
| Safety / LVD | LVD, EN 62471, IP 44 |
| Chemicals / Restricted Substances | RoHS, SCCP, PAHs, Phthalates, HBCDD |
| Labelling | Rating label, TS |
| Battery | CR2032 / CR2025, Battery |
| Packaging | 20P |

The exact list and order are driven by the portal's tracking grid for the product; the workflow is data-driven, not hard-coded per category.

---

## Error Handling & Notifications

| Scenario | Behaviour |
|---|---|
| Document upload failure (row stays in DRAFT or goes RED) | Logged in the result Excel; loop continues with the next document |
| Network / browser exception | Retry up to `MaxRetryNumber` per transaction (REFramework Get-Transaction → System / Business exception split) |
| Page-load timeout | Bounded by `timeout_*` values from `Config.xlsx` |
| Unhandled exception | Screenshot captured via `TakeScreenshot.xaml`, written to `ExScreenshotsPath` |
| End of run | `SendDailyReport.xaml` mails the summary to recipients defined by `EmailMappingList.xlsx` |

---

## Testing

| Workflow | Purpose |
|---|---|
| `Test/TestSequence.xaml` | General end-to-end smoke test |
| `Test/TestSequence02.xaml` | Secondary sequence variant |

To run a test, open the corresponding `.xaml` in UiPath Studio and use **Run File** (not **Run Project**).

---

## Deployment

1. Open the project in **UiPath Studio 20.10.x**.
2. Register `Project/Activity/` as a local NuGet package source.
3. Restore packages via **Manage Packages** if prompted.
4. Update `Project/Config/Config.xlsx` with the target environment's settings, credentials, and folder paths.
5. Provide the field-mapping and email-mapping Excel files referenced from `Config.xlsx`.
6. Publish the project to **UiPath Orchestrator** or run directly from Studio for testing.
7. Schedule or trigger the process per the business cadence.

> **Note:** The robot machine must have Outlook configured and logged in, Chrome installed with the UiPath extension, and network access to the supplier-portal URL before execution. Workspace folders configured in `Config.xlsx` must exist and hold the per-product document folders to upload.
