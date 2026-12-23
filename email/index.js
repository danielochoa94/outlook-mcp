/**
 * Email module for Outlook MCP server
 */
const handleListEmails = require('./list');
const handleSearchEmails = require('./search');
const handleReadEmail = require('./read');
const handleSendEmail = require('./send');
const { handleReplyEmail, handleForwardEmail } = require('./reply');
const handleMarkAsRead = require('./mark-as-read');
const handleDeleteEmail = require('./delete');
const { handleListScheduledEmails, handleCancelScheduledEmail } = require('./schedule');

// Email tool definitions
const emailTools = [
  {
    name: "list-emails",
    description: "Lists recent emails from a mail folder, most recent first. Defaults to the inbox; pass folder: 'sent' to find a message you sent, for example to get its ID to reply to.",
    inputSchema: {
      type: "object",
      properties: {
        folder: {
          type: "string",
          description: "Email folder to list (e.g., 'inbox', 'sent', 'drafts', default: 'inbox')"
        },
        count: {
          type: "number",
          description: "Number of emails to retrieve (default: 10, max: 50 per page)"
        },
        skip: {
          type: "number",
          description: "Number of emails to skip for pagination (default: 0). Use with count to page through results."
        }
      },
      required: []
    },
    handler: handleListEmails
  },
  {
    name: "search-emails",
    description: "Search for emails using various criteria",
    inputSchema: {
      type: "object",
      properties: {
        query: {
          type: "string",
          description: "Search query text to find in emails"
        },
        folder: {
          type: "string",
          description: "Email folder to search in. Omit to search across all folders."
        },
        from: {
          type: "string",
          description: "Filter by sender email address or name"
        },
        to: {
          type: "string",
          description: "Filter by recipient email address or name"
        },
        subject: {
          type: "string",
          description: "Filter by email subject"
        },
        hasAttachments: {
          type: "boolean",
          description: "Filter to only emails with attachments"
        },
        unreadOnly: {
          type: "boolean",
          description: "Filter to only unread emails"
        },
        count: {
          type: "number",
          description: "Number of results to return (default: 10, max: 50 per page)"
        },
        skip: {
          type: "number",
          description: "Number of emails to skip for pagination (default: 0). Use with count to page through results."
        }
      },
      required: []
    },
    handler: handleSearchEmails
  },
  {
    name: "read-email",
    description: "Reads the content of a specific email. HTML emails are sanitized to plain text.",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the email to read"
        },
        maxChars: {
          type: "number",
          description: "Maximum characters of body to return (default: 5000, use 0 for unlimited)"
        }
      },
      required: ["id"]
    },
    handler: handleReadEmail
  },
  {
    name: "send-email",
    description: "Composes and sends a NEW email, starting its own conversation thread. Sends immediately by default; use sendAt to schedule it or saveAsDraft to leave it in Drafts. To answer or pass along a message that already exists, use reply-email or forward-email instead so it stays threaded.",
    inputSchema: {
      type: "object",
      properties: {
        to: {
          type: "string",
          description: "Comma-separated list of recipient email addresses"
        },
        cc: {
          type: "string",
          description: "Comma-separated list of CC recipient email addresses"
        },
        bcc: {
          type: "string",
          description: "Comma-separated list of BCC recipient email addresses"
        },
        subject: {
          type: "string",
          description: "Email subject"
        },
        body: {
          type: "string",
          description: "Email body, as plain text or HTML. Plain text is formatted for Outlook: lines starting with '- ' or '1. ' become real lists. Use HTML (<p>, <ul>, <b>, <a>) for bold or links. End with the sign-off (e.g. 'Best,' and a first name): the saved signature already carries contact details."
        },
        isHtml: {
          type: "boolean",
          description: "Whether body is HTML (true) or plain text (false). Detected from the markup when omitted."
        },
        attachments: {
          type: "array",
          items: { type: "string" },
          description: "Absolute paths of local files to attach, up to 150 MB each. Attach every file the body mentions."
        },
        signature: {
          type: "boolean",
          description: "Whether to add the saved signature below the body. Default: true"
        },
        importance: {
          type: "string",
          description: "Email importance (normal, high, low)",
          enum: ["normal", "high", "low"]
        },
        saveToSentItems: {
          type: "boolean",
          description: "Whether to save the email to sent items. Only applies when sending immediately. Cannot be false when there are attachments. Default: true"
        },
        sendAt: {
          type: "string",
          description: "Schedule the email instead of sending now, as ISO 8601 with an explicit timezone (e.g. '2025-01-31T09:00:00-05:00'). Must be in the future. Cancel with 'cancel-scheduled-email'."
        },
        saveAsDraft: {
          type: "boolean",
          description: "Save the email to Drafts instead of sending it. Cannot be combined with sendAt. Default: false"
        }
      },
      required: ["to", "subject", "body"]
    },
    handler: handleSendEmail
  },
  {
    name: "reply-email",
    description: "Replies to an existing email, keeping it in the same Outlook conversation thread. Sends immediately by default; use sendAt to schedule it or saveAsDraft to leave it in Drafts. Replying to a message you sent addresses the people you sent it to, so a follow-up nudge lands on the thread rather than back in your own inbox.",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the email to reply to"
        },
        body: {
          type: "string",
          description: "Your reply text, placed above the quoted original. Plain text is formatted for Outlook: lines starting with '- ' or '1. ' become real lists. Use HTML (<p>, <ul>, <b>, <a>) for bold or links. End with just a first name: no signature is added by default."
        },
        replyAll: {
          type: "boolean",
          description: "Reply to every recipient of the original instead of just the sender. Default: false"
        },
        to: {
          type: "string",
          description: "Comma-separated addresses to add to the recipients the reply is already addressed to"
        },
        cc: {
          type: "string",
          description: "Comma-separated addresses to add to CC"
        },
        bcc: {
          type: "string",
          description: "Comma-separated addresses to add to BCC"
        },
        isHtml: {
          type: "boolean",
          description: "Whether body is HTML (true) or plain text (false). Detected from the markup when omitted."
        },
        attachments: {
          type: "array",
          items: { type: "string" },
          description: "Absolute paths of local files to attach, up to 150 MB each. Attach every file the body mentions."
        },
        signature: {
          type: "boolean",
          description: "Whether to add the saved signature below the reply. Default: false"
        },
        importance: {
          type: "string",
          description: "Email importance (normal, high, low)",
          enum: ["normal", "high", "low"]
        },
        sendAt: {
          type: "string",
          description: "Schedule the reply instead of sending now, as ISO 8601 with an explicit timezone (e.g. '2025-01-31T09:00:00-05:00'). Must be in the future. Cancel with 'cancel-scheduled-email'."
        },
        saveAsDraft: {
          type: "boolean",
          description: "Save the reply to Drafts instead of sending it. Cannot be combined with sendAt. Default: false"
        }
      },
      required: ["id", "body"]
    },
    handler: handleReplyEmail
  },
  {
    name: "forward-email",
    description: "Forwards an existing email, keeping it in the same Outlook conversation thread. Sends immediately by default; use sendAt to schedule it or saveAsDraft to leave it in Drafts.",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the email to forward"
        },
        to: {
          type: "string",
          description: "Comma-separated list of recipient email addresses"
        },
        body: {
          type: "string",
          description: "Your comment, placed above the forwarded message. Plain text is formatted for Outlook: lines starting with '- ' or '1. ' become real lists. Use HTML (<p>, <ul>, <b>, <a>) for bold or links. End with just a first name: no signature is added by default."
        },
        cc: {
          type: "string",
          description: "Comma-separated list of CC recipient email addresses"
        },
        bcc: {
          type: "string",
          description: "Comma-separated list of BCC recipient email addresses"
        },
        isHtml: {
          type: "boolean",
          description: "Whether body is HTML (true) or plain text (false). Detected from the markup when omitted."
        },
        attachments: {
          type: "array",
          items: { type: "string" },
          description: "Absolute paths of local files to attach, up to 150 MB each. Attach every file the body mentions."
        },
        signature: {
          type: "boolean",
          description: "Whether to add the saved signature below the comment. Default: false"
        },
        importance: {
          type: "string",
          description: "Email importance (normal, high, low)",
          enum: ["normal", "high", "low"]
        },
        sendAt: {
          type: "string",
          description: "Schedule the forward instead of sending now, as ISO 8601 with an explicit timezone (e.g. '2025-01-31T09:00:00-05:00'). Must be in the future. Cancel with 'cancel-scheduled-email'."
        },
        saveAsDraft: {
          type: "boolean",
          description: "Save the forward to Drafts instead of sending it. Cannot be combined with sendAt. Default: false"
        }
      },
      required: ["id", "to"]
    },
    handler: handleForwardEmail
  },
  {
    name: "list-scheduled-emails",
    description: "Lists emails that are queued for a future send time, with their IDs and send times",
    inputSchema: {
      type: "object",
      properties: {
        count: {
          type: "number",
          description: "Maximum number of messages to inspect per folder (default: 25, max: 50)"
        }
      },
      required: []
    },
    handler: handleListScheduledEmails
  },
  {
    name: "cancel-scheduled-email",
    description: "Cancels a scheduled email before it is sent by deleting the queued message (moves it to Deleted Items)",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the scheduled message, from 'list-scheduled-emails'"
        }
      },
      required: ["id"]
    },
    handler: handleCancelScheduledEmail
  },
  {
    name: "mark-as-read",
    description: "Marks an email as read or unread",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the email to mark as read/unread"
        },
        isRead: {
          type: "boolean",
          description: "Whether to mark as read (true) or unread (false). Default: true"
        }
      },
      required: ["id"]
    },
    handler: handleMarkAsRead
  },
  {
    name: "delete-email",
    description: "Deletes an email by moving it to Deleted Items (trash). Use permanent=true to hard delete.",
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "ID of the email to delete"
        },
        permanent: {
          type: "boolean",
          description: "If true, permanently delete the email instead of moving to Deleted Items. Default: false"
        }
      },
      required: ["id"]
    },
    handler: handleDeleteEmail
  }
];

module.exports = {
  emailTools,
  handleListEmails,
  handleSearchEmails,
  handleReadEmail,
  handleSendEmail,
  handleReplyEmail,
  handleForwardEmail,
  handleListScheduledEmails,
  handleCancelScheduledEmail,
  handleMarkAsRead,
  handleDeleteEmail
};
