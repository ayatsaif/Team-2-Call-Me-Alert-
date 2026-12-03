// ============================================================================
// MAIN ORCHESTRATOR (STAGE 1, 2 & 3 WORKFLOWS) - V5 (GUARANTEED 5m, 2m, 1m)
// ============================================================================

function _openDatabase() {
  var sheetId = "1bItkUGnTO8ERffdgedc-3cwTFPoR88owqt47RhO120k";
  try {
    return SpreadsheetApp.openById(sheetId);
  } catch (e) {
    throw new Error("Unable to open the Google Sheet. Please make sure the ID is correct and that you have permission to access it: " + e.message);
  }
}

function setupTwoMinuteAutoSyncTrigger() {
  var handlerName = "runEmailDetectionWorkflow";
  var triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(handlerName)
    .timeBased()
    .everyMinutes(2)
    .create();

  return "2-minute auto-sync trigger configured for " + handlerName + ".";
}

function _parseTargetDate(rawDeadline, fallbackBaseDate) {
  if (rawDeadline instanceof Date && !isNaN(rawDeadline.getTime())) {
    return new Date(rawDeadline.getTime());
  }

  if (rawDeadline !== null && rawDeadline !== undefined) {
    var str = String(rawDeadline).trim();
    if (str) {
      var parsed = new Date(str);
      if (!isNaN(parsed.getTime())) {
        return parsed;
      }

      var isoParsed = new Date(str.replace(" ", "T"));
      if (!isNaN(isoParsed.getTime())) {
        return isoParsed;
      }

      var timeMatch = str.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
      if (timeMatch) {
        var hours = parseInt(timeMatch[1], 10);
        var mins = parseInt(timeMatch[2], 10);
        var secs = timeMatch[3] ? parseInt(timeMatch[3], 10) : 0;
        var meridiem = timeMatch[4] ? timeMatch[4].toUpperCase() : null;
        if (meridiem === "PM" && hours < 12) hours += 12;
        if (meridiem === "AM" && hours === 12) hours = 0;
        var base = (fallbackBaseDate instanceof Date && !isNaN(fallbackBaseDate.getTime()))
          ? fallbackBaseDate
          : new Date();
        return new Date(base.getFullYear(), base.getMonth(), base.getDate(), hours, mins, secs);
      }
    }
  }

  var def = (fallbackBaseDate instanceof Date && !isNaN(fallbackBaseDate.getTime()))
    ? new Date(fallbackBaseDate.getTime())
    : new Date();
  def.setMinutes(def.getMinutes() + 15);
  return def;
}

function _enforceCalendarEventReminders(event) {
  if (!event) return;
  try {
    event.removeAllReminders();
    event.addPopupReminder(5);
    event.addPopupReminder(2);
    event.addPopupReminder(1);
    event.addEmailReminder(5);
    event.addEmailReminder(2);
    event.addEmailReminder(1);
  } catch (e) {
    Logger.log("Reminder error: " + e.toString());
  }
}

function scheduleCustomerAndAgentCalendarInvite(caseId, customerEmail, agentEmail, targetDeadline, commitmentQuote, existingMeetData) {
  var now = new Date();
  var startTime = _parseTargetDate(targetDeadline, now);
  if (isNaN(startTime.getTime()) || startTime.getTime() <= now.getTime() + 30000) {
    startTime = new Date(now.getTime() + 6 * 60 * 1000);
  }
  var endTime = new Date(startTime.getTime() + 30 * 60 * 1000);

  if (existingMeetData && existingMeetData.eventId) {
    try {
      var existingEvt = CalendarApp.getDefaultCalendar().getEventById(existingMeetData.eventId);
      if (existingEvt) {
        _enforceCalendarEventReminders(existingEvt);
      }
    } catch (exErr) {
      Logger.log("Existing event reminder refresh note: " + exErr.toString());
    }
    return {
      eventId: existingMeetData.eventId,
      meetLink: existingMeetData.meetLink || "",
      startTime: startTime,
      endTime: endTime
    };
  }

  if (typeof CalendarService !== "undefined" && CalendarService && typeof CalendarService.scheduleMeetingWithInvites === "function") {
    var resCustom = CalendarService.scheduleMeetingWithInvites({
      caseId: caseId,
      customerEmail: customerEmail,
      agentEmail: agentEmail,
      startTime: startTime,
      endTime: endTime,
      quote: commitmentQuote
    });
    if (resCustom && resCustom.eventId) {
      return {
        eventId: resCustom.eventId,
        meetLink: resCustom.meetLink || "",
        startTime: startTime,
        endTime: endTime
      };
    }
  }

  var attendees = [];
  if (customerEmail && String(customerEmail).indexOf("@") !== -1) {
    attendees.push(String(customerEmail).trim());
  }
  if (agentEmail && String(agentEmail).indexOf("@") !== -1 && attendees.indexOf(String(agentEmail).trim()) === -1) {
    attendees.push(String(agentEmail).trim());
  }

  var calendar = CalendarApp.getDefaultCalendar();
  var title = "Callback Meeting [" + caseId + "] — " + (customerEmail || "Customer");
  var description =
    "Case ID: " + caseId + "\n" +
    "Customer: " + (customerEmail || "-") + "\n" +
    "Agent: " + (agentEmail || "-") + "\n" +
    "Commitment: " + (commitmentQuote || "Scheduled Callback") + "\n" +
    "Calendar Notifications: 5 min, 2 min & 1 min before start time.";

  var event = calendar.createEvent(title, startTime, endTime, {
    guests: attendees.join(","),
    sendInvites: true,
    description: description
  });

  _enforceCalendarEventReminders(event);

  return {
    eventId: event.getId(),
    meetLink: "",
    startTime: startTime,
    endTime: endTime
  };
}

function runEmailDetectionWorkflow() {
  var ss = _openDatabase();
  var ledgerSheet = ss.getSheetByName("Callback_Ledger");
  var policySheet = ss.getSheetByName("SLA_Policy");
  var dirSheet = ss.getSheetByName("Team_Directory");

  if (!ledgerSheet) throw new Error("'Callback_Ledger' ટેબ શીટમાં મળ્યું નથી!");

  var policyText = policySheet ? JSON.stringify(policySheet.getDataRange().getDisplayValues()) : "[]";
  var dirText = dirSheet ? JSON.stringify(dirSheet.getDataRange().getDisplayValues()) : "[]";

  var existingData = ledgerSheet.getDataRange().getDisplayValues();
  var loggedCases = existingData.map(function(row) { return row[0]; });

  var emails = GmailService.fetchSupportThreads();
  var newCount = 0;

  emails.forEach(function(email) {
    var aiData = GeminiService.analyzeSupportThread(email, policyText, dirText);
    if (!aiData || !aiData.case_id) return;

    if (aiData.is_cancelled) {
      updateLedgerRow(ledgerSheet, aiData.case_id, 'Cancelled', "", "");
      return;
    }

    if (aiData.is_angry_escalation) {
      ChatAndAuditService.sendManagerEscalationBrief(aiData, "Angry Client Follow-Up Override");
      updateLedgerRow(ledgerSheet, aiData.case_id, "Escalated", "", "");
      return;
    }

    if (!aiData.is_callback) return;

    if (loggedCases.indexOf(aiData.case_id) === -1) {
      var calCheck = CalendarService.findExistingMeeting(aiData.customer_email, email.date, aiData.target_deadline);
      var formattedDetected = Utilities.formatDate(new Date(email.date), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
      var formattedNow = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
      var parsedDeadline = _parseTargetDate(aiData.target_deadline, new Date(email.date));
      var formattedDeadline = Utilities.formatDate(parsedDeadline, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

      if (calCheck.exists) {
        try {
          var existingCalEvt = CalendarApp.getDefaultCalendar().getEventById(calCheck.eventId);
          _enforceCalendarEventReminders(existingCalEvt);
        } catch (e) {}
        ledgerSheet.appendRow([
          aiData.case_id, aiData.severity, aiData.customer_email, aiData.agent_email,
          aiData.direction, aiData.commitment_quote, formattedDetected, formattedDeadline,
          "Resolved", calCheck.eventId, calCheck.meetLink, formattedNow
        ]);
      } else {
        var inviteResult = scheduleCustomerAndAgentCalendarInvite(
          aiData.case_id,
          aiData.customer_email,
          aiData.agent_email,
          parsedDeadline,
          aiData.commitment_quote,
          null
        );
        var finalDeadlineStr = inviteResult.startTime
          ? Utilities.formatDate(inviteResult.startTime, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
          : formattedDeadline;

        ledgerSheet.appendRow([
          aiData.case_id, aiData.severity, aiData.customer_email, aiData.agent_email,
          aiData.direction, aiData.commitment_quote, formattedDetected, finalDeadlineStr,
          "Open", inviteResult.eventId || "", inviteResult.meetLink || "", formattedNow
        ]);
        ChatAndAuditService.sendAgentHITLAlert(aiData);
        newCount++;
      }
    }
  });

  return "Scan complete! " + newCount + " new callback alert(s) triggered.";
}

function runReconciliationAndEscalation() {
  var ss = _openDatabase();
  var ledgerSheet = ss.getSheetByName("Callback_Ledger");
  var dirSheet = ss.getSheetByName("Team_Directory");

  if (!ledgerSheet) throw new Error("'Callback_Ledger' ટેબ શીટમાં મળ્યું નથી!");

  var dirData = dirSheet ? dirSheet.getDataRange().getDisplayValues() : [];
  var data = ledgerSheet.getDataRange().getDisplayValues();
  var now = new Date();
  var resolvedCount = 0, escalatedCount = 0;

  for (var i = 1; i < data.length; i++) {
    if (data[i][8] === "Open") {
      var caseId = data[i][0];
      var customerEmail = data[i][2];
      var agentEmail = data[i][3];
      var detectedTime = data[i][6];
      var deadline = _parseTargetDate(data[i][7], now);

      var calCheck = CalendarService.findExistingMeeting(customerEmail, detectedTime, new Date(now.getTime() + 86400000));
      if (calCheck.exists) {
        try {
          var ev = CalendarApp.getDefaultCalendar().getEventById(calCheck.eventId);
          _enforceCalendarEventReminders(ev);
        } catch (e) {}
        updateLedgerRow(ledgerSheet, caseId, "Resolved", calCheck.eventId, calCheck.meetLink);
        resolvedCount++;
        continue;
      }

      if (!isNaN(deadline.getTime()) && now > deadline) {
        var managerEmail = "";
        for (var j = 1; j < dirData.length; j++) {
          if (dirData[j][2] === agentEmail) managerEmail = dirData[j][4];
        }
        ChatAndAuditService.sendManagerEscalationBrief({
          case_id: caseId, severity: data[i][1], agent_email: agentEmail,
          customer_email: customerEmail, commitment_quote: data[i][5],
          target_deadline: data[i][7], manager_email: managerEmail
        }, "SLA Target Deadline Breached");
        updateLedgerRow(ledgerSheet, caseId, "Escalated", "", "");
        escalatedCount++;
      }
    }
  }

  return "Reconciled: " + resolvedCount + " resolved, " + escalatedCount + " escalated.";
}

function handleOneClickApproval(caseId) {
  var ss = _openDatabase();
  var sheet = ss.getSheetByName("Callback_Ledger");
  var data = sheet.getDataRange().getDisplayValues();

  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === caseId && data[i][8] === 'Open') {
      var existingEventId = data[i][9] || "";
      var existingMeetLink = data[i][10] || "";
      var meetData = scheduleCustomerAndAgentCalendarInvite(
        caseId,
        data[i][2],
        data[i][3],
        data[i][7],
        data[i][5],
        existingEventId ? { eventId: existingEventId, meetLink: existingMeetLink } : null
      );
      updateLedgerRow(sheet, caseId, "Resolved", meetData.eventId, meetData.meetLink);
      return {
        success: true,
        html: '<div style="font-family:sans-serif; padding:30px; text-align:center;">' +
              '<h2 style="color:#059669;">✅ Google Meet Scheduled for ' + caseId + '</h2>' +
              '<p>Calendar invite sent to customer & agent with 5m, 2m & 1m reminders:</p>' +
              '<p><a href="' + meetData.meetLink + '" target="_blank" style="font-size:16px; color:#1a73e8;">' + meetData.meetLink + '</a></p>' +
              '<p style="color:#6b7280;">Callback Ledger status has been automatically flipped to <b>Resolved</b>.</p>' +
              '</div>'
      };
    }
  }

  return { success: false, html: '<h3>⚠️ Case ' + caseId + ' is already resolved or not found.</h3>' };
}

function updateLedgerRow(sheet, caseId, status, eventId, meetLink) {
  var data = sheet.getDataRange().getDisplayValues();
  var formattedNow = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === caseId) {
      sheet.getRange(i + 1, 9).setValue(status);
      if (eventId) sheet.getRange(i + 1, 10).setValue(eventId);
      if (meetLink) sheet.getRange(i + 1, 11).setValue(meetLink);
      sheet.getRange(i + 1, 12).setValue(formattedNow);
      break;
    }
  }
}

function getAllDashboardData() {
  try {
    var ss = _openDatabase();
    var ledgerSheet = ss.getSheetByName("Callback_Ledger");
    var matrixSheet = ss.getSheetByName("Edge_Case_Matrix");

    if (!ledgerSheet) {
      return { error: "Error: તમારી Google Sheet માં 'Callback_Ledger' નામનું ટેબ મળ્યું નથી! નીચેના ટેબનું નામ ચેક કરો." };
    }

    var ledgerData = ledgerSheet.getDataRange().getDisplayValues();
    var matrixData = matrixSheet
      ? matrixSheet.getDataRange().getDisplayValues()
      : [["Scenario_ID", "Input_Signal_Example", "Gemini_Extraction_Logic", "SLA_Timer_Rule", "Calendar_Reconciliation", "Expected_System_Action"],
         ["No Matrix Tab", "Edge_Case_Matrix ટેબ હજુ બન્યું નથી.", "-", "-", "-", "-"]];

    return {
      ledger: ledgerData,
      matrix: matrixData
    };
  } catch (e) {
    return { error: e.message };
  }
}