# Recurring Operations SLA, Single-Point Tracking & Escalation Engine

A fault-tolerant **Google Sheets + Google Apps Script** automation system designed for high-reliability recurring task tracking, quantitative SLA latency analytics, and zero-spam manager/leadership escalation.

---

## Core Engineering Highlights

| Capability | Implementation |
| :--- | :--- |
| **Single-Point Employee UX (`My_Pending_Tasks`)** | Employees use **1 tab only**: select name filter (`B3`), enter a Ticket ID (`Col J`) or tick `Daily_WA_Posted` (`Col K`), add an optional `Employee_Note / Late_Reason` (`Col M`), and check `Submit_Done` (`Col L`). Inputs reset automatically. |
| **Formula-Driven Recurrence (`Task_Master`)** | `Next_Due_Date` calculates dynamically via sheet formula (`Last_Completed_Date + Cycle_Days`, with automatic Sunday → Monday shift for working-day Daily tasks) without script overwrites. |
| **Sub-Second `onEdit` & Rollback (`Completion_Log`)** | `onEdit(e)` processes single-row edits in `<0.5s` (safely inside Google's `30s` simple-trigger limit) and saves a `Prev_Last_Completed` snapshot so accidental submissions can be cleanly marked `REVERTED` (preserving audit history while excluding mistakes from KPIs/charts). |
| **Zero-Duplicate Alert Engine (`LockService` + Cycle Keys)** | `runSLAAlertEngine()` executes batched array reads (`<2s` vs `6-min` ceiling), acquires `LockService.getScriptLock()`, and stamps lifetime monotonic **Cycle Idempotency Keys** (`TSK-04_C12_L1`, `TSK-05_C48_L2`) so repeat hourly checks send **0 duplicate emails**. |
| **Direct Gmail 1-Click Write-Back (`doGet`)** | Consolidated L1 Manager (`18:00` cutoff) & L2 Leadership (`24h` unacknowledged OR `>= 2d` overdue) HTML Dashboard Digest emails embed **`1-Click Acknowledge`** buttons backed by an Apps Script Web App (`doGet`) that stamps `Mgr_Ack`, timestamp, and actor remotely without opening the spreadsheet. |
| **Live 5-Min Quota & Heartbeat Telemetry** | Pre-flight checks protect `MailApp.getRemainingDailyQuota()` (`100/day` Gmail; `1,500/day` Workspace), while a lightweight `5-minute` trigger refreshes remaining quota and last sync heartbeat right onto `Manager_Dashboard`. |
| **Phase-2 Official Webhook (`doPost`)** | Pre-built JSON webhook handler (`#DAILY-OK`) ready for official Meta WhatsApp Business Cloud API integration without risky DOM scraping. |
| **Analytics & Executive Reporting** | Full-year Monthly Progress table, Per-Employee SLA & `Turnaround_Hours` Scorecard (`A–C` grading), Dual Native Pivot Tables (Monthly SLA & Per-Employee Latency), and 4 embedded charts. |

---

## Source Code

See [`Ops_SLA_Automation.gs`](./Ops_SLA_Automation.gs) for the complete commented Google Apps Script implementation.
