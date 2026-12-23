/**
 * Send email functionality
 *
 * One tool covers the three ways a new message can leave: straight out through sendMail, parked in
 * Drafts, or held by Exchange until a deferred send time. Reply and forward take the same options,
 * so "when it goes out" is never a separate tool.
 */
const { callGraphAPI } = require('../utils/graph-api');
const { ensureAuthenticated } = require('../auth');
const { formatRecipients, describeRecipients } = require('./recipient-utils');
const { parseSendTime, DEFERRED_SEND_TIME_PROPERTY } = require('./schedule');
const { renderDocument } = require('./body-format');
const { resolveSignature } = require('./signature');
const { readAttachments, attachFiles, describeAttachments } = require('./attachments');

function textResponse(text) {
  return { content: [{ type: "text", text }] };
}

/**
 * Send email handler: sends now, saves a draft, or schedules a deferred send
 * @param {object} args - Tool arguments
 * @returns {object} - MCP response
 */
async function handleSendEmail(args) {
  const {
    to, cc, bcc, subject, body, importance = 'normal',
    saveToSentItems = true, isHtml, sendAt, saveAsDraft = false, signature, attachments
  } = args || {};

  if (!to) {
    return textResponse("Recipient (to) is required.");
  }

  if (!subject) {
    return textResponse("Subject is required.");
  }

  if (!body) {
    return textResponse("Body content is required.");
  }

  if (sendAt && saveAsDraft) {
    return textResponse("Use either sendAt or saveAsDraft, not both: a saved draft is never sent, a scheduled one always is.");
  }

  let sendTime = null;
  if (sendAt) {
    sendTime = parseSendTime(sendAt);
    if (sendTime.error) {
      return textResponse(sendTime.error);
    }
  }

  const { files, error: attachmentError } = readAttachments(attachments);
  if (attachmentError) {
    return textResponse(attachmentError);
  }

  if (files.length > 0 && !saveToSentItems && !sendAt && !saveAsDraft) {
    return textResponse("saveToSentItems=false cannot be combined with attachments.");
  }

  try {
    const signed = resolveSignature(signature, true);
    if (signed.error) {
      return textResponse(signed.error);
    }

    const accessToken = await ensureAuthenticated();

    const toRecipients = formatRecipients(to);
    const ccRecipients = formatRecipients(cc);
    const bccRecipients = formatRecipients(bcc);

    if (toRecipients.length === 0) {
      return textResponse("No valid recipient addresses were found in 'to'. A recipient is required.");
    }

    const message = {
      subject,
      body: { contentType: 'html', content: renderDocument(body, isHtml, signed.html) },
      toRecipients,
      ccRecipients: ccRecipients.length > 0 ? ccRecipients : undefined,
      bccRecipients: bccRecipients.length > 0 ? bccRecipients : undefined,
      importance
    };

    const summary = `Subject: ${subject}\nRecipients: ${describeRecipients(toRecipients, ccRecipients, bccRecipients)}` +
                    describeAttachments(files) + (signed.note ? `\n${signed.note}` : '');

    // sendMail returns no id, so point the caller at the only way to thread a follow-up onto this.
    const sentResponse = () => textResponse(
      `Email sent successfully!\n\n${summary}\nMessage Length: ${body.length} characters\n\n` +
      `To follow up on this thread later, find it with 'list-emails' (folder: 'sent') and pass its ID to 'reply-email'.`
    );

    if (!sendTime && !saveAsDraft && files.length === 0) {
      await callGraphAPI(accessToken, 'POST', 'me/sendMail', { message, saveToSentItems });
      return sentResponse();
    }

    if (sendTime) {
      message.singleValueExtendedProperties = [{ id: DEFERRED_SEND_TIME_PROPERTY, value: sendTime.utc }];
    }

    const draft = await callGraphAPI(accessToken, 'POST', 'me/messages', message);

    if (!draft || !draft.id) {
      return textResponse(`Draft creation returned no message id, so the email was not ${sendTime ? 'scheduled' : saveAsDraft ? 'saved' : 'sent'}.`);
    }

    await attachFiles(accessToken, draft.id, files);

    if (saveAsDraft) {
      return textResponse(
        `Draft created successfully!\n\n${summary}\nDraft ID: ${draft.id}\n\n` +
        `It sits in Drafts until you send it from Outlook.`
      );
    }

    // Sending a deferred draft queues it; Exchange releases it at the deferred time.
    await callGraphAPI(accessToken, 'POST', `me/messages/${draft.id}/send`);

    if (!sendTime) {
      return sentResponse();
    }

    return textResponse(
      `Email scheduled successfully!\n\n${summary}\n` +
      `Sends at: ${sendTime.date.toISOString()} (UTC)\nMessage ID: ${draft.id}\n\n` +
      `It stays in Drafts until then. Use 'cancel-scheduled-email' with that ID to stop it; once sent, the ` +
      `copy in Sent Items has a different ID.`
    );
  } catch (error) {
    if (error.message === 'Authentication required') {
      return textResponse("Authentication required. Please use the 'authenticate' tool first.");
    }

    if (error.message && error.message.includes('status 403')) {
      return textResponse(
        "Microsoft Graph denied the request (403). The token likely lacks Mail.ReadWrite scope. " +
        "Re-authenticate with force=true to refresh consent, then try again."
      );
    }

    return textResponse(`Error sending email: ${error.message}`);
  }
}

module.exports = handleSendEmail;
