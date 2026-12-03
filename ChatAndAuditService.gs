// ============================================================================
// GOOGLE CHAT & ESCALATION SERVICE MODULE
// ============================================================================
const ChatAndAuditService = {
  sendAgentHITLAlert: function(data) {
    const webAppUrl = ScriptApp.getService().getUrl() + `?action=approve&caseId=${encodeURIComponent(data.case_id)}`;

    const cardPayload = {
      cardsV2: [{
        cardId: "call-me-alert-" + data.case_id,
        card: {
          header: {
            title: `🚨 Call Me Alert: ${data.case_id} (${data.severity})`,
            subtitle: `Unscheduled ${data.direction} · Action Required`
          },
          sections: [{
            widgets: [
              {
                textParagraph: {
                  text: `<b>Customer:</b> ${data.customer_email}<br>` +
                        `<b>Commitment:</b> "<i>${data.commitment_quote}</i>"<br>` +
                        `<b>Target SLA Deadline:</b> ${data.target_deadline}`
                }
              },
              {
                buttonList: {
                  buttons: [{
                    text: "✅ Approve & Schedule Google Meet",
                    onClick: { openLink: { url: webAppUrl } }
                  }]
                }
              }
            ]
          }]
        }
      }]
    };

    this._dispatchToChatOrFallback(
      cardPayload,
      data.agent_email,
      `Call Me Alert: ${data.case_id}`,
      `Customer: ${data.customer_email}\nQuote: "${data.commitment_quote}"\nDeadline: ${data.target_deadline}\n\nClick to Approve & Schedule Google Meet: ${webAppUrl}`
    );
  },

  sendManagerEscalationBrief: function(data, reason) {
    const subject = `⚠️ SLA ESCALATION BRIEF: ${data.case_id} (${data.severity}) - ${reason}`;
    const briefText =
      `MANAGER ESCALATION REPORT\n` +
      `-------------------------\n` +
      `Case ID: ${data.case_id} (Severity: ${data.severity})\n` +
      `Escalation Trigger: ${reason}\n` +
      `Assigned Agent: ${data.agent_email}\n` +
      `Customer Contact: ${data.customer_email}\n` +
      `Missed Commitment: "${data.commitment_quote}"\n` +
      `Target Deadline: ${data.target_deadline}\n` +
      `Recommended Action: Follow up with assigned agent immediately or reassign callback.`;

    GmailService.sendEscalationEmail(data.manager_email, subject, briefText);
    this._dispatchToChatOrFallback({ text: `*${subject}*\n\`\`\`${briefText}\`\`\`` }, data.manager_email, subject, briefText);
  },

  _dispatchToChatOrFallback: function(chatPayload, emailFallback, emailSubject, emailBody) {
    if (CONFIG.CHAT_WEBHOOK_URL && CONFIG.CHAT_WEBHOOK_URL.startsWith("https://chat.googleapis.com")) {
      try {
        UrlFetchApp.fetch(CONFIG.CHAT_WEBHOOK_URL, {
          method: "post",
          contentType: "application/json",
          payload: JSON.stringify(chatPayload)
        });
        return;
      } catch (e) {
      }
    }
  }
};