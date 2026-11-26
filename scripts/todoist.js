// Todoist API v1 calls, ported from thunderbird-todoist's api_utils.js.
// Todoist allows cross-origin browser calls (checked 24 Nov 2026), so the pane calls it directly.

const TODOIST_API = "https://api.todoist.com/api/v1/";

// Per-file upload limits for comment attachments (Todoist usage-limits page).
const TODOIST_LIMIT_FREE = 5 * 1024 * 1024;
const TODOIST_LIMIT_PAID = 100 * 1024 * 1024;

async function todoistFetch(endpoint, options) {
  const token = await loadToken();
  if (!token) throw new Error("No Todoist API token - open Settings.");
  options.headers = Object.assign({ Authorization: "Bearer " + token }, options.headers || {});
  const res = await fetch(TODOIST_API + endpoint, options);
  if (!res.ok) {
    const text = await res.text().catch(() => "");
    throw new Error("Todoist " + endpoint + " failed: " + res.status + " " + text);
  }
  return res.json();
}

function todoistGet(endpoint) {
  return todoistFetch(endpoint, { method: "GET" });
}

function todoistPost(endpoint, data) {
  return todoistFetch(endpoint, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(data),
  });
}

async function todoistGetAll(endpoint) {
  let results = [];
  let cursor = null;
  do {
    const sep = endpoint.includes("?") ? "&" : "?";
    const page = await todoistGet(endpoint + (cursor ? sep + "cursor=" + encodeURIComponent(cursor) : ""));
    results = results.concat(page.results);
    cursor = page.next_cursor;
  } while (cursor);
  return results;
}

// Projects as a tree: roots, each with .children.
async function getProjectTree() {
  const all = await todoistGetAll("projects");
  const byId = {};
  const roots = [];
  all.forEach((p) => {
    byId[p.id] = p;
    p.children = [];
  });
  all.forEach((p) => {
    if (p.parent_id && byId[p.parent_id]) byId[p.parent_id].children.push(p);
    else roots.push(p);
  });
  return roots;
}

function getProjectCollaborators(projectId) {
  return todoistGetAll("projects/" + projectId + "/collaborators");
}

// "@word" in the title becomes a label, as in the Thunderbird add-on.
function addTask(content, due, projectId, assigneeId, description) {
  const labels = [];
  content = content.replace(/(\s)@(\S+)/g, (match, space, label) => {
    labels.push(label);
    return space;
  });
  const args = {
    content: content.trim(),
    description: description,
    due_string: due,
    labels: labels,
  };
  if (projectId) args.project_id = projectId; // none = Todoist puts it in the Inbox
  if (assigneeId) args.assignee_id = assigneeId;
  return todoistPost("tasks", args);
}

// Multipart upload; returns the upload object a comment's `attachment` field takes.
function uploadFile(file, projectId) {
  const form = new FormData();
  form.append("file", file, file.name);
  form.append("file_name", file.name);
  if (projectId) form.append("project_id", projectId);
  return todoistFetch("uploads", { method: "POST", body: form });
}

function addComment(taskId, content, attachment) {
  const args = { task_id: taskId, content: content };
  if (attachment) args.attachment = attachment;
  return todoistPost("comments", args);
}

function taskUrl(task) {
  return task.url || "https://app.todoist.com/app/task/" + task.id;
}
