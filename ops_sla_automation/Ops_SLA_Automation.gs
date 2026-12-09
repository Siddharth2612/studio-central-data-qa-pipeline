/**
 * ============================================================================
 * OPS SLA ENGINE — RECURRING TASK TRACKING & ESCALATION AUTOMATION
 * Recurring Task Tracking, Single-Point Completion & SLA Escalation Engine
 * Author: Siddharth Sharma | Architecture: Studio-Central Ops Guardrails
 * ============================================================================
 *
 * RELIABILITY & QUOTA TELEMETRY FEATURES:
 * 1. Sub-Second Row-Scoped onEdit(e): Keeps edits ~300-500ms (safe vs 30s limit).
 * 2. Live Auto-Refreshing Email Quota Guard: Updates SLA_Config!B12:B14 and
 *    Manager_Dashboard Telemetry Strip every 5 minutes + on every SLA run.
 * 3. Turnaround Latency Tracking: Logs Turnaround_Hours (Col M) in Completion_Log
 *    for combined monthly & per-employee Data Analytics scorecards & charts.
 * 4. Batched HTML Dashboard Digest + 1-Click Write-Back (doGet) + Idempotency (Test 8).
 */

const SHEETS = {
  DASHBOARD: "Manager_Dashboard",
  PENDING: "My_Pending_Tasks",
  MASTER: "Task_Master",
  COMPLETION_LOG: "Completion_Log",
  ESCALATION_LOG: "Escalation_Log",
  CONFIG: "SLA_Config"
};

/**
 * Adds custom operational & telemetry menu when spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Ops SLA Automation")
    .addItem("1. Run SLA Alert & Escalation Engine (Tests 4, 6, 7, 8)", "runSLAAlertEngine")
    .addItem("2. Refresh Live Email Quota & Telemetry Now", "refreshTelemetryBanner")
    .addSeparator()
    .addItem("3. Demo Test 1 & 2: Complete 7-Day Portal Task (TSK-02)", "demoCompletePortalTask")
    .addItem("4. Demo Test 3: Complete Daily WhatsApp Task (TSK-01)", "demoCompleteDailyWhatsApp")
    .addItem("5. Demo Test 5: Simulate Manager Ack (TSK-04)", "demoManagerAck")
    .addSeparator()
    .addItem("6. Install Auto Triggers (Hourly SLA + 5-Min Telemetry)", "setupHourlyTrigger")
    .addItem("7. Reset L1/L2 Keys for TSK-04 & TSK-05 (Re-Test Alert Emails)", "resetDemoAlertKeys")
    .addItem("8. Undo / Revert Accidental Submission (Rollback Cycle)", "revertCompletionByLogId")
    .addToUi();
}

/**
 * Simple onEdit trigger: Single-Point Employee Completion + Manager Dashboard Sync.
 * Never calls MailApp/Session-restricted services (simple trigger constraint).
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  // Case A: Employee ticked "Submit_Done" (Col L = 12) on My_Pending_Tasks (rows 6..25)
  if (sheetName === SHEETS.PENDING && row >= 6 && row <= 25 && col === 12) {
    if (e.range.getValue() !== true) return;
    handleSinglePointCompletion_(sheet, row);
    return;
  }

  // Case B: Manager ticked/unticked "Mgr_Ack" (Col K = 11) on Manager_Dashboard (rows 8..27)
  if (sheetName === SHEETS.DASHBOARD && row >= 8 && row <= 27 && col === 11) {
    const taskId = String(sheet.getRange(row, 1).getValue() || "").trim();
    const ackVal = Boolean(e.range.getValue());
    if (taskId) {
      let actor = "Manager_Dashboard_Checkbox";
      try {
        actor = Session.getActiveUser().getEmail() || actor;
      } catch (ignore) {}
      syncManagerAck_(taskId, ackVal, actor);
    }
    return;
  }

  // Case C: Manager / Senior typed a contextual note (Col M = 13) on Manager_Dashboard (rows 8..27)
  if (sheetName === SHEETS.DASHBOARD && row >= 8 && row <= 27 && col === 13) {
    const taskId = String(sheet.getRange(row, 1).getValue() || "").trim();
    const noteText = String(e.range.getValue() || "").trim();
    if (taskId) {
      syncManagerNote_(taskId, noteText);
    }
  }
}

/**
 * Processes single-point task completion from My_Pending_Tasks (Tests 1, 2, 3).
 * @private
 */
function handleSinglePointCompletion_(pendingSheet, pendingRow) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = getSafeTimeZone_(ss);
    const rowVals = pendingSheet.getRange(pendingRow, 1, 1, 13).getValues()[0];
    const taskId = String(rowVals[0] || "").trim();      // Col A
    const ticketInput = String(rowVals[9] || "").trim(); // Col J: Enter_Ticket_ID_or_Ref
    const dailyWaChecked = rowVals[10] === true;         // Col K: Daily_WA_Posted
    const employeeNote = String(rowVals[12] || "").trim(); // Col M: Employee_Note / Late_Reason

    if (!taskId) {
      pendingSheet.getRange(pendingRow, 12).setValue(false);
      return;
    }

    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    const masterRowIdx = findTaskRowIndex_(masterSheet, taskId);
    if (masterRowIdx === -1) {
      pendingSheet.getRange(pendingRow, 12).setValue(false);
      return;
    }

    const masterVals = masterSheet.getRange(masterRowIdx, 1, 1, 18).getValues()[0];
    const taskName = masterVals[1];
    const assignedTo = masterVals[2];
    const freqLabel = masterVals[3];
    const cycleDays = Number(masterVals[4]) || 1;
    const currentCycle = Number(masterVals[5]) || 1;
    const prevLastCompleted = masterVals[6]
      ? (masterVals[6] instanceof Date ? Utilities.formatDate(masterVals[6], tz, "yyyy-MM-dd") : String(masterVals[6]))
      : "";
    const currentDue = parseDateSafe_(masterVals[7]);
    const proofRequired = String(masterVals[8] || "");

    // Validation: Portal tasks require Ticket ID; Daily tasks allow WA checkbox OR ref text
    let proofRef = ticketInput;
    if (proofRequired.toLowerCase().indexOf("ticket") !== -1) {
      if (!proofRef) {
        pendingSheet.getRange(pendingRow, 12).setValue(false);
        ss.toast("Please enter a valid Ticket ID in Column J before submitting " + taskId + ".", "Ticket ID Required", 5);
        return;
      }
    } else {
      if (!dailyWaChecked && !proofRef) {
        pendingSheet.getRange(pendingRow, 12).setValue(false);
        ss.toast("For Daily task " + taskId + ", tick Daily_WA_Posted (Col K) or enter WhatsApp ref in Col J.", "Proof Required", 5);
        return;
      }
      if (!proofRef) {
        proofRef = "WA-CHK-" + Utilities.formatDate(new Date(), tz, "yyyyMMdd-HHmm");
      }
    }

    const now = new Date();
    const todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");
    const completedAtStr = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");
    const monthKey = Utilities.formatDate(now, tz, "yyyy-MM");

    const delayDays = currentDue ? Math.max(0, daysBetween_(currentDue, stripTime_(now))) : 0;
    const slaResult = delayDays > 0 ? "Late" : "On-Time";

    // Compute realistic turnaround hours since 09:00 on Due Date (min 0.5h)
    const startShift = currentDue
      ? new Date(currentDue.getFullYear(), currentDue.getMonth(), currentDue.getDate(), 9, 0, 0)
      : new Date(now.getFullYear(), now.getMonth(), now.getDate(), 9, 0, 0);
    const turnaroundHrs = Math.max(0.5, Number(((now.getTime() - startShift.getTime()) / 3600000).toFixed(1)));

    // 1. Append immutable audit record to Completion_Log (16 cols A:P)
    const logSheet = ss.getSheetByName(SHEETS.COMPLETION_LOG);
    const nextLogNum = logSheet.getLastRow();
    const logId = "LOG-" + String(nextLogNum).padStart(3, "0");
    logSheet.appendRow([
      logId,
      completedAtStr,
      monthKey,
      taskId,
      taskName,
      assignedTo,
      freqLabel,
      currentCycle,
      currentDue ? Utilities.formatDate(currentDue, tz, "yyyy-MM-dd") : todayStr,
      proofRef,
      slaResult,
      delayDays,
      turnaroundHrs,
      prevLastCompleted,
      "ACTIVE",
      employeeNote
    ]);

    // 2. Roll over Last_Completed_Date & Current_Cycle (Next_Due_Date H col auto-calculates via sheet formula!)
    masterSheet.getRange(masterRowIdx, 6).setValue(currentCycle + 1); // F: Current_Cycle
    masterSheet.getRange(masterRowIdx, 7).setValue(todayStr);         // G: Last_Completed_Date
    masterSheet.getRange(masterRowIdx, 14).setValue("");              // N: Clear L1_Alert_Sent_Cycle
    masterSheet.getRange(masterRowIdx, 15).setValue("");              // O: Clear L2_Esc_Sent_Cycle
    masterSheet.getRange(masterRowIdx, 16).setValue(false);           // P: Reset Mgr_Ack
    masterSheet.getRange(masterRowIdx, 17).setValue("");              // Q: Clear Mgr_Ack_At
    masterSheet.getRange(masterRowIdx, 18).setValue("");              // R: Clear Mgr_Ack_By

    SpreadsheetApp.flush();
    const calcNextDue = parseDateSafe_(masterSheet.getRange(masterRowIdx, 8).getValue());
    const nextDueStr = calcNextDue ? Utilities.formatDate(calcNextDue, tz, "yyyy-MM-dd") : "Updated";

    syncDashboardAckCell_(ss, taskId, false);
    markEscalationResolved_(ss, taskId, currentCycle, "Completed via Single-Point UI (" + proofRef + ")");

    // 3. Reset Employee input zone (Cols J:M) in My_Pending_Tasks
    pendingSheet.getRange(pendingRow, 10, 1, 4).setValues([["", false, false, ""]]);

    ss.toast(
      taskId + " Cycle " + currentCycle + " logged (" + proofRef + ", " + turnaroundHrs + "h). Next due: " + nextDueStr + ".",
      "Cycle Rolled Over",
      6
    );
  } finally {
    lock.releaseLock();
  }
}

/**
 * SLA Alert & Escalation Engine (Tests 4, 6, 7, 8).
 * Scheduled hourly via trigger OR executed manually from menu.
 */
function runSLAAlertEngine() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = getSafeTimeZone_(ss);
    const now = new Date();
    const currentHour = Number(Utilities.formatDate(now, tz, "H"));
    const todayMid = stripTime_(now);
    const nowStr = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");

    const cfg = getConfigMap_(ss);
    const mgrEmail = String(cfg.MANAGER_EMAIL || Session.getEffectiveUser().getEmail() || "").trim();
    const execEmail = String(cfg.LEADERSHIP_EMAIL || mgrEmail).trim();
    const l1CutoffHour = Number(cfg.L1_SAME_DAY_CUTOFF_HOUR || 18);
    const ackWindowHours = Number(cfg.MGR_ACK_WINDOW_HOURS || 24);
    const l2OverdueDays = Number(cfg.L2_ESCALATION_DAYS_OVERDUE || 2);
    const webAppUrl = String(cfg.WEBAPP_WRITEBACK_URL || "").trim();
    const secretToken = String(cfg.WRITEBACK_SECRET_TOKEN || "CHANGE-ME-SHARED-SECRET").trim();

    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
    const l1SentTimes = getL1SentTimestamps_(escSheet);
    const lastRow = masterSheet.getLastRow();
    if (lastRow < 2) return;

    const tasks = masterSheet.getRange(2, 1, lastRow - 1, 19).getValues();
    const l1Candidates = [];
    const l2Candidates = [];

    for (let i = 0; i < tasks.length; i++) {
      const r = tasks[i];
      const taskId = String(r[0] || "").trim();
      if (!taskId) continue;

      const taskName = r[1];
      const assignedTo = r[2];
      const freqLabel = r[3];
      const cycleNum = Number(r[5]) || 1;
      const dueDate = parseDateSafe_(r[7]);
      if (!dueDate) continue;

      const overdueDays = daysBetween_(dueDate, todayMid);
      const l1SentKey = String(r[13] || "").trim();
      const l2SentKey = String(r[14] || "").trim();
      const mgrAck = r[15] === true;
      const mgrNote = String(r[18] || "").trim();

      const expectedL1Key = taskId + "_C" + cycleNum + "_L1";
      const expectedL2Key = taskId + "_C" + cycleNum + "_L2";

      const isDueTodayPastCutoff = overdueDays === 0 && currentHour >= l1CutoffHour;
      const isOverdue = overdueDays >= 1;

      if ((isDueTodayPastCutoff || isOverdue) && l1SentKey !== expectedL1Key) {
        l1Candidates.push({
          sheetRow: i + 2,
          dashRow: findDashboardRowIndex_(ss, taskId),
          taskId: taskId,
          taskName: taskName,
          assignedTo: assignedTo,
          freqLabel: freqLabel,
          cycleNum: cycleNum,
          dueStr: Utilities.formatDate(dueDate, tz, "yyyy-MM-dd"),
          overdueDays: Math.max(0, overdueDays),
          mgrNote: mgrNote,
          key: expectedL1Key
        });
      }

      const l1SentAt = l1SentTimes[expectedL1Key] || null;
      const hoursSinceL1 = l1SentAt ? ((now.getTime() - l1SentAt.getTime()) / 3600000) : 0;
      const ackWindowBreached = !mgrAck && l1SentKey === expectedL1Key && l1SentAt && hoursSinceL1 >= ackWindowHours;

      if ((overdueDays >= l2OverdueDays || ackWindowBreached) && l2SentKey !== expectedL2Key) {
        l2Candidates.push({
          sheetRow: i + 2,
          dashRow: findDashboardRowIndex_(ss, taskId),
          taskId: taskId,
          taskName: taskName,
          assignedTo: assignedTo,
          freqLabel: freqLabel,
          cycleNum: cycleNum,
          dueStr: Utilities.formatDate(dueDate, tz, "yyyy-MM-dd"),
          overdueDays: overdueDays,
          mgrAck: mgrAck,
          mgrNote: mgrNote,
          key: expectedL2Key
        });
      }
    }

    if (l1Candidates.length === 0 && l2Candidates.length === 0) {
      updateTelemetryCells_(ss, tz, "IDEMPOTENT OK (0 dupes)");
      ss.toast("All due/overdue cycles already notified (Test 8 Idempotency Guard active). 0 duplicate emails sent.", "SLA Check Complete", 5);
      return;
    }

    const quotaLeft = MailApp.getRemainingDailyQuota();
    if (quotaLeft < 2) {
      updateTelemetryCells_(ss, tz, "PAUSED: QUOTA LOW (" + quotaLeft + ")");
      throw new Error("Low daily MailApp quota remaining (" + quotaLeft + "). Aborting batch email dispatch.");
    }

    const sheetUrl = ss.getUrl();
    let emailsSent = 0;

    if (l1Candidates.length > 0 && mgrEmail) {
      const subjectL1 = "[Allo Ops Alert - L1] " + l1Candidates.length + " Pending/Overdue Recurring Task(s) Requiring Action";
      const htmlL1 = buildDashboardEmailHtml_("L1_MANAGER", l1Candidates, sheetUrl, webAppUrl, secretToken, nowStr);
      MailApp.sendEmail({ to: mgrEmail, subject: subjectL1, htmlBody: htmlL1 });
      emailsSent++;

      l1Candidates.forEach(function (item) {
        masterSheet.getRange(item.sheetRow, 14).setValue(item.key);
        appendEscalationLog_(escSheet, nowStr, "L1_Manager", item, mgrEmail, "Same-day/Overdue L1 Manager HTML Digest emailed");
      });
    }

    if (l2Candidates.length > 0 && execEmail) {
      const subjectL2 = "[ESCALATION - L2 Leadership] " + l2Candidates.length + " Unresolved Task(s) Breached SLA (+" + l2OverdueDays + "d)";
      const htmlL2 = buildDashboardEmailHtml_("L2_LEADERSHIP", l2Candidates, sheetUrl, webAppUrl, secretToken, nowStr);
      MailApp.sendEmail({ to: execEmail, subject: subjectL2, htmlBody: htmlL2 });
      emailsSent++;

      l2Candidates.forEach(function (item) {
        masterSheet.getRange(item.sheetRow, 15).setValue(item.key);
        appendEscalationLog_(escSheet, nowStr, "L2_Leadership", item, execEmail, "Escalated to Leadership: SLA breach >= " + l2OverdueDays + " days");
      });
    }

    const afterQuota = updateTelemetryCells_(ss, tz, "SENT " + l1Candidates.length + " L1, " + l2Candidates.length + " L2");
    ss.toast(
      "Dispatched " + emailsSent + " batched HTML digest email(s) (" + l1Candidates.length + " L1, " + l2Candidates.length + " L2). Quota left: " + afterQuota,
      "SLA Engine Executed",
      6
    );
  } catch (err) {
    SpreadsheetApp.getUi().alert("SLA Engine Error: " + err.message + "\n" + err.stack);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Lightweight 5-minute Telemetry & Email Quota auto-refresh (<200ms runtime).
 * Updates SLA_Config!B12:B14 (mirrored live onto Manager_Dashboard).
 */
function refreshTelemetryBanner() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = getSafeTimeZone_(ss);
  const quotaLeft = updateTelemetryCells_(ss, tz, "HEALTHY - TELEMETRY SYNCED");
  try {
    ss.toast("Live Email Quota Left: " + quotaLeft + " | Timezone: " + tz, "Telemetry Refreshed", 4);
  } catch (ignore) {}
}

function updateTelemetryCells_(ss, tz, statusText) {
  const cfgSheet = ss.getSheetByName(SHEETS.CONFIG);
  let quotaLeft = 0;
  try {
    quotaLeft = MailApp.getRemainingDailyQuota();
  } catch (ignore) {}
  const stamp = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss") + " IST";
  cfgSheet.getRange("B12:B14").setValues([[quotaLeft], [stamp], [statusText]]);
  return quotaLeft;
}

/**
 * Web App GET Handler for 1-Click Manager Acknowledgement straight from Email (Test 5 Write-Back).
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = params.action || "";
  const taskId = String(params.taskId || "").trim();
  const token = String(params.token || "").trim();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfigMap_(ss);
  const expectedToken = String(cfg.WRITEBACK_SECRET_TOKEN || "CHANGE-ME-SHARED-SECRET").trim();

  if (action !== "ack" || !taskId || token !== expectedToken) {
    return HtmlService.createHtmlOutput(
      "<div style='font-family:Arial,sans-serif;max-width:520px;margin:40px auto;padding:24px;border:1px solid #e2e8f0;border-radius:10px;'>" +
      "<h2 style='color:#dc2626;margin-top:0;'>Invalid or Unauthorized Write-Back Link</h2>" +
      "<p>Please verify the acknowledgement token or update directly in Manager_Dashboard.</p>" +
      "</div>"
    );
  }

  let actor = "Email_1Click_WriteBack";
  try {
    actor = Session.getActiveUser().getEmail() || actor;
  } catch (ignore) {}
  syncManagerAck_(taskId, true, actor);

  return HtmlService.createHtmlOutput(
    "<div style='font-family:Segoe UI,Arial,sans-serif;max-width:560px;margin:40px auto;padding:28px;border:1px solid #bbf7d0;background:#f0fdf4;border-radius:12px;'>" +
    "<h2 style='color:#15803d;margin-top:0;'>Acknowledgement Recorded</h2>" +
    "<p style='color:#1e293b;font-size:15px;'>Task <strong>" + escapeHtml_(taskId) + "</strong> has been marked <strong>Manager Acknowledged</strong> in <code>Task_Master</code>, <code>Manager_Dashboard</code>, and <code>Escalation_Log</code>.</p>" +
    "<p style='color:#475569;font-size:13px;'>Recorded by: " + escapeHtml_(actor) + " at " + new Date().toLocaleString() + "</p>" +
    "<a href='" + ss.getUrl() + "' style='display:inline-block;margin-top:12px;padding:10px 18px;background:#0f172a;color:#ffffff;text-decoration:none;border-radius:6px;font-weight:bold;'>Open Manager Dashboard</a>" +
    "</div>"
  );
}

/**
 * Phase-2 Optional Webhook Handler (WhatsApp Business Cloud API / Meta Webhook).
 * Automatically logs Daily Operations check-ins when Employee posts "#DAILY-OK" in WhatsApp.
 */
function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const msgText = String((payload.text || (payload.entry && payload.entry[0] && payload.entry[0].changes[0].value.messages[0].text.body) || "")).trim();
    const waMsgId = String(payload.messageId || ("WA-API-" + Date.now()));

    if (msgText.toUpperCase().indexOf("#DAILY-OK") !== -1) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const pendingSheet = ss.getSheetByName(SHEETS.PENDING);
      pendingSheet.getRange(6, 10).setValue(waMsgId);
      pendingSheet.getRange(6, 11).setValue(true);
      handleSinglePointCompletion_(pendingSheet, 6);
      return ContentService.createTextOutput(JSON.stringify({ status: "logged", ref: waMsgId })).setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "ignored" })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

/* ============================================================================
 * INTERNAL HELPERS & DEMO RUNNERS
 * ============================================================================ */

function syncManagerAck_(taskId, isAcked, actor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = getSafeTimeZone_(ss);
  const nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");
  const masterSheet = ss.getSheetByName(SHEETS.MASTER);
  const rowIdx = findTaskRowIndex_(masterSheet, taskId);
  if (rowIdx === -1) return;

  masterSheet.getRange(rowIdx, 16).setValue(isAcked);
  masterSheet.getRange(rowIdx, 17).setValue(isAcked ? nowStr : "");
  masterSheet.getRange(rowIdx, 18).setValue(isAcked ? actor : "");

  syncDashboardAckCell_(ss, taskId, isAcked);

  const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
  const escLast = escSheet.getLastRow();
  if (escLast >= 2) {
    const escVals = escSheet.getRange(2, 1, escLast - 1, 10).getValues();
    for (let i = 0; i < escVals.length; i++) {
      if (String(escVals[i][3]).trim() === taskId && String(escVals[i][7]) === "Pending") {
        escSheet.getRange(i + 2, 8).setValue(isAcked ? "Acknowledged" : "Pending");
        escSheet.getRange(i + 2, 9).setValue(isAcked ? nowStr : "");
        escSheet.getRange(i + 2, 10).setValue(isAcked ? ("Manager Acknowledged via " + actor) : "");
      }
    }
  }
}

function syncDashboardAckCell_(ss, taskId, isAcked) {
  const rowNum = findDashboardRowIndex_(ss, taskId);
  if (rowNum > 0) {
    ss.getSheetByName(SHEETS.DASHBOARD).getRange(rowNum, 11).setValue(isAcked);
  }
}

function syncManagerNote_(taskId, noteText) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ss.getSheetByName(SHEETS.MASTER);
  const rowIdx = findTaskRowIndex_(masterSheet, taskId);
  if (rowIdx !== -1) {
    masterSheet.getRange(rowIdx, 19).setValue(noteText);
  }
  const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
  const escLast = escSheet.getLastRow();
  if (escLast >= 2) {
    const escVals = escSheet.getRange(2, 1, escLast - 1, 10).getValues();
    for (let i = escVals.length - 1; i >= 0; i--) {
      if (String(escVals[i][3]).trim() === taskId) {
        escSheet.getRange(i + 2, 10).setValue("Mgr/Senior Note: " + noteText);
        break;
      }
    }
  }
  ss.toast("Saved note for " + taskId + " across Task_Master & Escalation_Log.", "Note Synced", 4);
}

function findDashboardRowIndex_(ss, taskId) {
  const dash = ss.getSheetByName(SHEETS.DASHBOARD);
  const ids = dash.getRange(8, 1, 20, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === taskId) return i + 8;
  }
  return 8;
}

function markEscalationResolved_(ss, taskId, cycleNum, note) {
  const escSheet = ss.getSheetByName(SHEETS.ESCALATION_LOG);
  const escLast = escSheet.getLastRow();
  if (escLast < 2) return;
  const escVals = escSheet.getRange(2, 1, escLast - 1, 10).getValues();
  for (let i = 0; i < escVals.length; i++) {
    if (String(escVals[i][3]).trim() === taskId && Number(escVals[i][4]) === Number(cycleNum)) {
      escSheet.getRange(i + 2, 8).setValue("Resolved");
      escSheet.getRange(i + 2, 10).setValue(note);
    }
  }
}

function appendEscalationLog_(escSheet, sentAtStr, level, item, recipient, note) {
  const nextIdNum = escSheet.getLastRow();
  const alertId = "ALT-" + String(nextIdNum).padStart(3, "0");
  escSheet.appendRow([
    alertId,
    sentAtStr,
    level,
    item.taskId,
    item.cycleNum,
    item.key,
    recipient,
    "Pending",
    "",
    note
  ]);
}

function buildDashboardEmailHtml_(level, items, sheetUrl, webAppUrl, secretToken, generatedAt) {
  const isL2 = level === "L2_LEADERSHIP";
  const headerBg = isL2 ? "#7f1d1d" : "#0f172a";
  const badgeColor = isL2 ? "#dc2626" : "#d97706";
  const badgeText = isL2 ? "L2 LEADERSHIP ESCALATION" : "L1 SAME-DAY MANAGER ALERT";

  let rowsHtml = "";
  items.forEach(function (it) {
    const ackUrl = webAppUrl
      ? (webAppUrl + "?action=ack&taskId=" + encodeURIComponent(it.taskId) + "&cycle=" + encodeURIComponent(it.key) + "&token=" + encodeURIComponent(secretToken))
      : (sheetUrl + "#gid=0&range=K" + (it.dashRow || 8));
    const btnLabel = webAppUrl ? "1-Click Acknowledge" : ("Jump to Ack Box (K" + (it.dashRow || 8) + ")");

    const noteSnippet = it.mgrNote ? ("<br><span style='font-size:11px;color:#475569;'><em>Mgr Note: " + escapeHtml_(it.mgrNote) + "</em></span>") : "";

    rowsHtml +=
      "<tr style='border-bottom:1px solid #e2e8f0;'>" +
      "<td style='padding:10px 12px;font-weight:bold;color:#0f172a;'>" + escapeHtml_(it.taskId) + "</td>" +
      "<td style='padding:10px 12px;color:#1e293b;'>" + escapeHtml_(it.taskName) + "<br><span style='font-size:11px;color:#64748b;'>" + escapeHtml_(it.freqLabel) + " (Cycle #" + it.cycleNum + ")</span>" + noteSnippet + "</td>" +
      "<td style='padding:10px 12px;color:#334155;'>" + escapeHtml_(it.assignedTo) + "</td>" +
      "<td style='padding:10px 12px;color:#334155;'>" + escapeHtml_(it.dueStr) + "</td>" +
      "<td style='padding:10px 12px;font-weight:bold;color:" + (it.overdueDays > 0 ? "#dc2626" : "#d97706") + ";'>" + (it.overdueDays > 0 ? (it.overdueDays + " day(s) overdue") : "Due Today") + "</td>" +
      "<td style='padding:10px 12px;text-align:center;'><a href='" + ackUrl + "' style='display:inline-block;padding:7px 12px;background:#2563eb;color:#ffffff;text-decoration:none;border-radius:6px;font-size:12px;font-weight:bold;'>" + btnLabel + "</a></td>" +
      "</tr>";
  });

  return (
    "<div style='font-family:Segoe UI,Arial,sans-serif;max-width:740px;margin:0 auto;background:#f8fafc;padding:20px;'>" +
    "  <div style='background:" + headerBg + ";color:#ffffff;padding:22px 24px;border-radius:10px 10px 0 0;'>" +
    "    <span style='display:inline-block;background:" + badgeColor + ";color:#ffffff;font-size:11px;font-weight:bold;padding:4px 10px;border-radius:99px;letter-spacing:0.5px;'>" + badgeText + "</span>" +
    "    <h2 style='margin:10px 0 4px 0;font-size:20px;'>Operations SLA Engine — Recurring Task Digest</h2>" +
    "    <p style='margin:0;color:#cbd5e1;font-size:13px;'>Generated at " + escapeHtml_(generatedAt) + " IST | Consolidated Batch Notification (Zero-Spam Guardrail)</p>" +
    "  </div>" +
    "  <div style='background:#ffffff;padding:20px 24px;border:1px solid #e2e8f0;border-top:none;border-radius:0 0 10px 10px;'>" +
    "    <table style='width:100%;border-collapse:collapse;margin-bottom:18px;'>" +
    "      <tr>" +
    "        <td style='width:33%;background:#f1f5f9;padding:12px;border-radius:8px;text-align:center;'><div style='font-size:11px;color:#64748b;text-transform:uppercase;'>Flagged Tasks</div><div style='font-size:22px;font-weight:bold;color:#0f172a;'>" + items.length + "</div></td>" +
    "        <td style='width:8px;'></td>" +
    "        <td style='width:33%;background:#fef2f2;padding:12px;border-radius:8px;text-align:center;'><div style='font-size:11px;color:#991b1b;text-transform:uppercase;'>Escalation Tier</div><div style='font-size:16px;font-weight:bold;color:#dc2626;'>" + (isL2 ? "L2 Leadership" : "L1 Manager") + "</div></td>" +
    "        <td style='width:8px;'></td>" +
    "        <td style='width:33%;background:#eff6ff;padding:12px;border-radius:8px;text-align:center;'><div style='font-size:11px;color:#1e40af;text-transform:uppercase;'>SLA Action Needed</div><div style='font-size:14px;font-weight:bold;color:#1d4ed8;'>Review &amp; Acknowledge</div></td>" +
    "      </tr>" +
    "    </table>" +
    "    <table style='width:100%;border-collapse:collapse;font-size:13px;'>" +
    "      <thead><tr style='background:#f1f5f9;color:#334155;text-align:left;'>" +
    "        <th style='padding:10px 12px;'>ID</th><th style='padding:10px 12px;'>Task</th><th style='padding:10px 12px;'>Owner</th><th style='padding:10px 12px;'>Due Date</th><th style='padding:10px 12px;'>SLA State</th><th style='padding:10px 12px;text-align:center;'>Write-Back Action</th>" +
    "      </tr></thead>" +
    "      <tbody>" + rowsHtml + "</tbody>" +
    "    </table>" +
    "    <div style='margin-top:20px;padding-top:14px;border-top:1px solid #e2e8f0;display:flex;justify-content:space-between;align-items:center;'>" +
    "      <a href='" + sheetUrl + "' style='display:inline-block;padding:10px 18px;background:#0f172a;color:#ffffff;text-decoration:none;border-radius:6px;font-size:13px;font-weight:bold;'>Open Manager Command Center</a>" +
    "      <span style='font-size:11px;color:#64748b;'>Idempotent Cycle Tracking Active — No duplicate alerts will fire for these cycles.</span>" +
    "    </div>" +
    "  </div>" +
    "</div>"
  );
}

function demoCompletePortalTask() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const pendingSheet = ss.getSheetByName(SHEETS.PENDING);
    pendingSheet.getRange(7, 10).setValue("TKT-DEMO-7042"); // TSK-02
    handleSinglePointCompletion_(pendingSheet, 7);
  } catch (err) {
    SpreadsheetApp.getUi().alert("Demo Error: " + err.message + "\n" + err.stack);
  }
}

function demoCompleteDailyWhatsApp() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const pendingSheet = ss.getSheetByName(SHEETS.PENDING);
    pendingSheet.getRange(6, 11).setValue(true); // TSK-01 Daily_WA_Posted
    handleSinglePointCompletion_(pendingSheet, 6);
  } catch (err) {
    SpreadsheetApp.getUi().alert("Demo Error: " + err.message + "\n" + err.stack);
  }
}

function demoManagerAck() {
  try {
    syncManagerAck_("TSK-04", true, "Manager_Demo_Menu");
    SpreadsheetApp.getActiveSpreadsheet().toast("TSK-04 marked Manager Acknowledged across Dashboard, Task_Master & Escalation_Log.", "Test 5 Complete", 5);
  } catch (err) {
    SpreadsheetApp.getUi().alert("Demo Error: " + err.message + "\n" + err.stack);
  }
}

function resetDemoAlertKeys() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    masterSheet.getRange("N5:O6").clearContent();
    ss.toast("Cleared L1/L2 keys on TSK-04 & TSK-05. Run #1 now to receive live HTML Alert emails!", "Demo Ready", 5);
  } catch (err) {
    SpreadsheetApp.getUi().alert("Reset Error: " + err.message);
  }
}

/**
 * Audit-Safe Undo / Revert: Marks an accidental completion log entry as REVERTED
 * (preserving audit trail & excluding from KPIs) and restores Task_Master's prior
 * Cycle_# and Last_Completed_Date so Next_Due_Date formula snaps back & task reappears!
 */
function revertCompletionByLogId() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(SHEETS.COMPLETION_LOG);
  const lastRow = logSheet.getLastRow();
  if (lastRow < 2) {
    ui.alert("No completion records found to revert.");
    return;
  }

  const logs = logSheet.getRange(2, 1, lastRow - 1, 15).getValues();
  let defaultLogId = "";
  for (let i = logs.length - 1; i >= 0; i--) {
    if (String(logs[i][14] || "ACTIVE").trim() !== "REVERTED") {
      defaultLogId = String(logs[i][0]).trim();
      break;
    }
  }

  const resp = ui.prompt(
    "Undo / Revert Accidental Submission",
    "Enter the Log_ID to revert back to Pending (latest active = " + defaultLogId + "):",
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const targetId = String(resp.getResponseText() || defaultLogId).trim().toUpperCase();

  let foundIdx = -1;
  for (let i = 0; i < logs.length; i++) {
    if (String(logs[i][0]).trim().toUpperCase() === targetId) {
      foundIdx = i;
      break;
    }
  }
  if (foundIdx === -1) {
    ui.alert("Log_ID '" + targetId + "' not found in Completion_Log.");
    return;
  }

  const rowData = logs[foundIdx];
  if (String(rowData[14] || "") === "REVERTED") {
    ui.alert(targetId + " is already marked REVERTED.");
    return;
  }

  const taskId = String(rowData[3]).trim();
  const prevCycle = Number(rowData[7]) || 1;
  const prevLastCompleted = rowData[13];
  if (!prevLastCompleted) {
    ui.alert("Cannot auto-revert historical baseline row " + targetId + " (no Prev_Last_Completed saved). Only new/test submissions have rollback snapshots.");
    return;
  }

  const masterSheet = ss.getSheetByName(SHEETS.MASTER);
  const masterRowIdx = findTaskRowIndex_(masterSheet, taskId);
  if (masterRowIdx === -1) return;

  // Restore Cycle_# and Last_Completed_Date -> Next_Due_Date formula snaps back automatically!
  masterSheet.getRange(masterRowIdx, 6).setValue(prevCycle);
  masterSheet.getRange(masterRowIdx, 7).setValue(prevLastCompleted);
  logSheet.getRange(foundIdx + 2, 15).setValue("REVERTED");

  SpreadsheetApp.flush();
  ss.toast(targetId + " reverted! " + taskId + " Cycle " + prevCycle + " restored and visible in My_Pending_Tasks again.", "Rollback Complete", 6);
}

function setupHourlyTrigger() {
  try {
    ScriptApp.getProjectTriggers().forEach(function (tr) {
      const fn = tr.getHandlerFunction();
      if (fn === "runSLAAlertEngine" || fn === "refreshTelemetryBanner") {
        ScriptApp.deleteTrigger(tr);
      }
    });
    ScriptApp.newTrigger("runSLAAlertEngine").timeBased().everyHours(1).create();
    ScriptApp.newTrigger("refreshTelemetryBanner").timeBased().everyMinutes(5).create();
    refreshTelemetryBanner();
    SpreadsheetApp.getActiveSpreadsheet().toast("Hourly SLA monitor + 5-min Email Quota Telemetry triggers installed!", "Triggers Active", 6);
  } catch (err) {
    SpreadsheetApp.getUi().alert("Trigger Setup Error: " + err.message + "\n" + err.stack);
  }
}

/* --- Low-level utility helpers --- */

function getSafeTimeZone_(ss) {
  try {
    const tz = ss && typeof ss.getSpreadsheetTimeZone === "function" ? ss.getSpreadsheetTimeZone() : "";
    if (typeof tz === "string" && tz.trim().length > 0) return tz.trim();
  } catch (ignore) {}
  try {
    const stz = Session.getScriptTimeZone();
    if (typeof stz === "string" && stz.trim().length > 0) return stz.trim();
  } catch (ignore) {}
  return "Asia/Kolkata";
}

function getConfigMap_(ss) {
  const sheet = ss.getSheetByName(SHEETS.CONFIG);
  const vals = sheet.getRange(3, 1, 12, 2).getValues();
  const map = {};
  vals.forEach(function (row) {
    if (row[0]) map[String(row[0]).trim()] = row[1];
  });
  return map;
}

function findTaskRowIndex_(masterSheet, taskId) {
  const lastRow = masterSheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = masterSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === taskId) return i + 2;
  }
  return -1;
}

function computeNextDueDate_(baseDate, cycleDays, freqLabel, skipSundays) {
  const d = new Date(baseDate.getTime());
  d.setDate(d.getDate() + cycleDays);
  if (skipSundays && String(freqLabel).toLowerCase().indexOf("daily") !== -1 && d.getDay() === 0) {
    d.setDate(d.getDate() + 1);
  }
  return d;
}

function parseDateSafe_(val) {
  if (!val) return null;
  if (val instanceof Date) return stripTime_(val);
  const parsed = new Date(val);
  return isNaN(parsed.getTime()) ? null : stripTime_(parsed);
}

function stripTime_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function daysBetween_(startMid, endMid) {
  return Math.round((endMid.getTime() - startMid.getTime()) / (1000 * 60 * 60 * 24));
}

function escapeHtml_(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function getL1SentTimestamps_(escSheet) {
  const map = {};
  const lastRow = escSheet.getLastRow();
  if (lastRow < 2) return map;
  const rows = escSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  rows.forEach(function (r) {
    const level = String(r[2] || "").trim();
    const key = String(r[5] || "").trim();
    const sentAt = r[1] ? new Date(r[1]) : null;
    if (level === "L1_Manager" && key && sentAt && !isNaN(sentAt.getTime())) {
      map[key] = sentAt;
    }
  });
  return map;
}
