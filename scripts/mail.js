// Reading the open message through Office.js - the Outlook counterpart of the
// browser.messages / messageDisplay calls in thunderbird-todoist's common.js.

function asyncCall(fn) {
  return new Promise((resolve, reject) =>
    fn((result) =>
      result.status === Office.AsyncResultStatus.Succeeded
        ? resolve(result.value)
        : reject(new Error(result.error.message))
    )
  );
}

// Link that opens the message in Outlook on the web. Outlook item ids can change when a
// message moves folder, so a link made before filing the email may stop working.
function messageUrl(item) {
  try {
    const restId = Office.context.mailbox.convertToRestId(
      item.itemId,
      Office.MailboxEnums.RestVersion.v2_0
    );
    return "https://outlook.office.com/mail/deeplink/read/" + encodeURIComponent(restId);
  } catch (e) {
    console.warn("Could not build message link", e);
    return "";
  }
}

function messageInfo(item) {
  const from = item.from || item.sender || {};
  const date = item.dateTimeCreated ? new Date(item.dateTimeCreated) : new Date();
  return {
    author: from.displayName || from.emailAddress || "",
    authorEmail: from.emailAddress || "",
    subject: item.subject || "",
    date: date,
    msgid: item.internetMessageId || "",
    msgurl: messageUrl(item),
  };
}

async function getBodyText(item) {
  const text = await asyncCall((cb) => item.body.getAsync(Office.CoercionType.Text, cb));
  return tidyText(text || "");
}

// The body laid out like the email (Markdown, which Todoist displays), for the description.
// Falls back to plain text if the HTML can't be read or converted.
async function getBodyMarkdown(item) {
  try {
    const html = await asyncCall((cb) => item.body.getAsync(Office.CoercionType.Html, cb));
    const markdown = htmlToMarkdown(html || "");
    if (markdown) return markdown;
  } catch (e) {
    console.warn("Could not format the email body - using plain text", e);
  }
  return getBodyText(item);
}

// Normalise whitespace: nbsp to space, trim each line, collapse blank runs.
function tidyText(text) {
  return text
    .replace(/\r\n?/g, "\n")
    .replace(/ /g, " ")
    .split("\n")
    .map((line) => line.replace(/[ \t]+/g, " ").trim())
    .join("\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function twoDigits(n) {
  return n < 10 ? "0" + n : String(n);
}

// Same %placeholders% as the Thunderbird add-on, plus %email%. Replaces every occurrence.
// readBody supplies %body%: plain text for a task title, Markdown for a description.
async function formatWithMessage(format, item, readBody = getBodyText) {
  const m = messageInfo(item);
  const d = m.date;
  const values = {
    "%author%": m.author,
    "%email%": m.authorEmail,
    "%subject%": m.subject,
    "%msgid%": m.msgid,
    "%msgurl%": m.msgurl,
    "%date-YYYY%": d.getFullYear(),
    "%date-MM%": twoDigits(d.getMonth() + 1),
    "%date-DD%": twoDigits(d.getDate()),
    "%date-hh%": twoDigits(d.getHours()),
    "%date-mm%": twoDigits(d.getMinutes()),
    "%date-ss%": twoDigits(d.getSeconds()),
    "%date-Y%": d.getFullYear(),
    "%date-M%": d.getMonth() + 1,
    "%date-D%": d.getDate(),
    "%date-h%": d.getHours(),
    "%date-m%": d.getMinutes(),
    "%date-s%": d.getSeconds(),
  };
  let out = format;
  Object.keys(values).forEach((key) => {
    out = out.split(key).join(String(values[key]));
  });
  if (out.includes("%body%")) {
    out = out.split("%body%").join(await readBody(item));
  }
  return out;
}

// Real attachments only: Outlook flags signature logos and other body images as inline.
function listRealAttachments(item) {
  return (item.attachments || []).filter((a) => !a.isInline);
}

function formatSize(bytes) {
  if (bytes >= 1024 * 1024) return (bytes / (1024 * 1024)).toFixed(1) + " MB";
  return Math.max(1, Math.round(bytes / 1024)) + " KB";
}

function base64ToBytes(b64) {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

// Returns { file } for something to upload, or { url } for a cloud (OneDrive/SharePoint) link.
async function attachmentToUpload(item, att) {
  const content = await asyncCall((cb) => item.getAttachmentContentAsync(att.id, cb));
  const F = Office.MailboxEnums.AttachmentContentFormat;
  switch (content.format) {
    case F.Base64:
      return {
        file: new File([base64ToBytes(content.content)], att.name, {
          type: att.contentType || "application/octet-stream",
        }),
      };
    case F.Eml: {
      const name = /\.eml$/i.test(att.name) ? att.name : att.name + ".eml";
      return { file: new File([content.content], name, { type: "message/rfc822" }) };
    }
    case F.ICalendar: {
      const name = /\.ics$/i.test(att.name) ? att.name : att.name + ".ics";
      return { file: new File([content.content], name, { type: "text/calendar" }) };
    }
    case F.Url:
      return { url: content.content };
    default:
      throw new Error("Unsupported attachment format " + content.format);
  }
}

// Each attachment becomes a comment on the task. Returns failure messages.
async function uploadAttachments(item, taskId, projectId, onProgress) {
  const failures = [];
  const attachments = listRealAttachments(item);
  for (let i = 0; i < attachments.length; i++) {
    const att = attachments[i];
    onProgress && onProgress(i + 1, attachments.length, att.name);
    if (att.size > TODOIST_LIMIT_PAID) {
      failures.push(att.name + " (" + formatSize(att.size) + ") exceeds the Paid limit");
      continue;
    }
    try {
      const up = await attachmentToUpload(item, att);
      if (up.url) {
        await addComment(taskId, "[" + att.name + "](" + up.url + ")");
      } else {
        const upload = await uploadFile(up.file, projectId);
        await addComment(taskId, upload.file_name, upload);
      }
    } catch (e) {
      console.error("Attachment failed: " + att.name, e);
      failures.push(att.name);
    }
  }
  return failures;
}
