// ============================================================================
// GOOGLE CALENDAR & MEET SERVICE MODULE - V2 (INVITES + 5m, 2m, 1m REMINDERS)
// ============================================================================

const CalendarService = {
  _parseDateSafe: function(val, fallbackDate) {
    if (val instanceof Date && !isNaN(val.getTime())) {
      return new Date(val.getTime());
    }
    if (val !== null && val !== undefined) {
      var str = String(val).trim();
      if (str) {
        var parsed = new Date(str);
        if (!isNaN(parsed.getTime())) return parsed;

        var isoParsed = new Date(str.replace(" ", "T"));
        if (!isNaN(isoParsed.getTime())) return isoParsed;

        var timeMatch = str.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
        if (timeMatch) {
          var hours = parseInt(timeMatch[1], 10);
          var mins = parseInt(timeMatch[2], 10);
          var secs = timeMatch[3] ? parseInt(timeMatch[3], 10) : 0;
          var meridiem = timeMatch[4] ? timeMatch[4].toUpperCase() : null;
          if (meridiem === "PM" && hours < 12) hours += 12;
          if (meridiem === "AM" && hours === 12) hours = 0;
          var base = (fallbackDate instanceof Date && !isNaN(fallbackDate.getTime()))
            ? fallbackDate
            : new Date();
          return new Date(base.getFullYear(), base.getMonth(), base.getDate(), hours, mins, secs);
        }
      }
    }
    var def = (fallbackDate instanceof Date && !isNaN(fallbackDate.getTime()))
      ? new Date(fallbackDate.getTime())
      : new Date();
    def.setMinutes(def.getMinutes() + 15);
    return def;
  },

  _applyRemindersToEvent: function(event) {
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
      Logger.log("Reminder setup warning: " + e.toString());
    }
  },

  findExistingMeeting: function(customerEmail, startMin, endMax) {
    try {
      const start = new Date(startMin);
      const end = new Date(endMax);
      const searchEnd = end > new Date() ? end : new Date(new Date().getTime() + 86400000);

      const events = CalendarApp.getDefaultCalendar().getEvents(start, searchEnd, { search: customerEmail });
      if (events.length > 0) {
        return {
          exists: true,
          eventId: events[0].getId(),
          meetLink: "https://meet.google.com/synced-calendar-event"
        };
      }
    } catch (e) {
      Logger.log("Calendar Search Error: " + e.toString());
    }
    return { exists: false };
  },

  scheduleMeetingWithInvites: function(params) {
    const caseId = params.caseId || "CASE";
    const customerEmail = params.customerEmail ? String(params.customerEmail).trim() : "";
    const agentEmail = params.agentEmail ? String(params.agentEmail).trim() : "";
    const quote = params.quote || "Scheduled Customer Callback";

    const startTime = this._parseDateSafe(params.startTime || params.targetDeadline, new Date());
    const endTime = params.endTime instanceof Date && !isNaN(params.endTime.getTime())
      ? new Date(params.endTime.getTime())
      : new Date(startTime.getTime() + 30 * 60000);

    const attendees = [];
    if (customerEmail && customerEmail.indexOf("@") !== -1) {
      attendees.push({ email: customerEmail });
    }
    if (agentEmail && agentEmail.indexOf("@") !== -1 && agentEmail !== customerEmail) {
      attendees.push({ email: agentEmail });
    }

    const summary = "Callback Meeting [" + caseId + "] — " + (customerEmail || "Customer");
    const description =
      "Case ID: " + caseId + "\n" +
      "Customer: " + (customerEmail || "-") + "\n" +
      "Agent: " + (agentEmail || "-") + "\n" +
      "Commitment: " + quote + "\n" +
      "Calendar Notifications: 5 min, 2 min & 1 min before start time.";

    try {
      if (typeof Calendar !== "undefined" && Calendar.Events) {
        const eventResource = {
          summary: summary,
          description: description,
          start: { dateTime: startTime.toISOString() },
          end: { dateTime: endTime.toISOString() },
          attendees: attendees,
          guestsCanInviteOthers: true,
          guestsCanModify: false,
          conferenceData: {
            createRequest: {
              requestId: "meet-" + caseId + "-" + new Date().getTime(),
              conferenceSolutionKey: { type: "hangoutsMeet" }
            }
          },
          reminders: {
            useDefault: false,
            overrides: [
              { method: "popup", minutes: 5 },
              { method: "popup", minutes: 2 },
              { method: "popup", minutes: 1 },
              { method: "email", minutes: 5 },
              { method: "email", minutes: 2 },
              { method: "email", minutes: 1 }
            ]
          }
        };

        const createdEvent = Calendar.Events.insert(eventResource, "primary", {
          conferenceDataVersion: 1,
          sendUpdates: "all"
        });

        try {
          const calEvent = CalendarApp.getDefaultCalendar().getEventById(createdEvent.id);
          if (calEvent) {
            this._applyRemindersToEvent(calEvent);
          }
        } catch (remErr) {
          Logger.log("Post-insert reminder sync note: " + remErr.toString());
        }

        return {
          success: true,
          eventId: createdEvent.id,
          meetLink: createdEvent.hangoutLink || ""
        };
      }
    } catch (e) {
      Logger.log("Calendar.Events.insert fallback: " + e.toString());
    }

    const guestEmails = attendees.map(function(a) { return a.email; }).join(",");
    const fallbackEvt = CalendarApp.getDefaultCalendar().createEvent(summary, startTime, endTime, {
      guests: guestEmails,
      sendInvites: true,
      description: description
    });

    this._applyRemindersToEvent(fallbackEvt);

    return {
      success: true,
      eventId: fallbackEvt.getId(),
      meetLink: "https://meet.google.com/new"
    };
  },

  createGoogleMeetEvent: function(caseId, customerEmail, agentEmail, targetDeadline, commitmentQuote) {
    return this.scheduleMeetingWithInvites({
      caseId: caseId,
      customerEmail: customerEmail,
      agentEmail: agentEmail,
      targetDeadline: targetDeadline,
      quote: commitmentQuote
    });
  }
};