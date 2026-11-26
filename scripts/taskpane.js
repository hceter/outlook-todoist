// Task pane controller. The pane can be pinned, so it reloads its form whenever the
// selected email changes (ItemChanged) instead of closing after each task like the
// Thunderbird popup did.

const $ = (id) => document.getElementById(id);

// Todoist rejects over-long descriptions; keep well inside its limit.
const MAX_DESCRIPTION = 15000;

let loadSeq = 0; // discards a slow item load that a newer selection has overtaken

function setStatus(el, text, kind) {
  el.textContent = text;
  el.className = "status" + (kind ? " " + kind : "");
}

function showView(name) {
  $("loading").hidden = true;
  $("task-view").hidden = name !== "task";
  $("no-item").hidden = name !== "no-item";
  $("settings-view").hidden = name !== "settings";
  $("view-title").textContent = name === "settings" ? "Todoist settings" : "Add to Todoist";
}

function selectedValue(select) {
  const opt = select.options[select.selectedIndex];
  return opt ? opt.value : "";
}

// ---- projects -------------------------------------------------------------

function renderProjects(select, roots, selectedId) {
  select.innerHTML = "";
  (function add(list, depth) {
    list.forEach((p) => {
      const opt = document.createElement("option");
      opt.value = p.id;
      opt.textContent = "   ".repeat(depth) + p.name;
      if (String(p.id) === String(selectedId)) opt.selected = true;
      select.add(opt);
      add(p.children || [], depth + 1);
    });
  })(roots, 0);
  if (select.selectedIndex < 0 && select.options.length) select.selectedIndex = 0;
}

// Show the cached list at once, then refresh it from Todoist.
async function fillProjects(select, selectedId) {
  const cached = cacheGet("projects");
  if (cached) {
    try {
      renderProjects(select, JSON.parse(cached), selectedId);
    } catch (e) {
      // corrupt cache - ignore it
    }
  }
  try {
    const roots = await getProjectTree();
    const json = JSON.stringify(roots);
    if (json !== cached) {
      cacheSet("projects", json);
      const keep = selectedValue(select) || selectedId;
      renderProjects(select, roots, keep);
    }
  } catch (e) {
    console.error("Getting projects failed", e);
    if (!select.options.length) {
      const opt = document.createElement("option");
      opt.value = "";
      opt.textContent = "Could not connect to Todoist - check the token";
      select.add(opt);
    }
  }
}

async function fillAssignees(projectId) {
  const wrapper = $("assignee_wrapper");
  const select = $("task_assignee");
  wrapper.hidden = true;
  select.innerHTML = "";
  if (!projectId) return;
  try {
    const people = await getProjectCollaborators(projectId);
    if (people.length < 2) return;
    const none = document.createElement("option");
    none.value = "";
    none.textContent = "Unassigned";
    select.add(none);
    people.forEach((p) => {
      const opt = document.createElement("option");
      opt.value = p.id;
      opt.textContent = p.name;
      select.add(opt);
    });
    wrapper.hidden = false;
  } catch (e) {
    // personal projects have no collaborators endpoint result - leave it hidden
  }
}

// ---- task view ------------------------------------------------------------

function showAttachmentInfo(item) {
  const checkbox = $("include_attachments");
  const label = $("attachments_label");
  const warning = $("attachments_warning");
  const atts = listRealAttachments(item);
  warning.hidden = true;
  label.title = "";
  checkbox.checked = false;
  if (!atts.length) {
    checkbox.disabled = true;
    label.textContent = "No attachments";
    return;
  }
  checkbox.disabled = false;
  const total = atts.reduce((sum, a) => sum + (a.size || 0), 0);
  label.textContent = "Add attachments (" + atts.length + ", " + formatSize(total) + ")";
  label.title = atts.map((a) => a.name + " - " + formatSize(a.size || 0)).join("\n");
  const overFree = atts.filter((a) => a.size > TODOIST_LIMIT_FREE);
  const overPaid = atts.filter((a) => a.size > TODOIST_LIMIT_PAID);
  if (overFree.length) {
    warning.hidden = false;
    warning.title = overFree.map((a) => a.name + " - " + formatSize(a.size)).join("\n");
    $("attachments_tag_free").hidden = false;
    $("attachments_tag_paid").hidden = !overPaid.length;
  }
}

async function loadItem() {
  const seq = ++loadSeq;
  const item = Office.context.mailbox.item;
  if (!(await loadToken())) {
    if (seq === loadSeq) openSettings();
    return;
  }
  if (seq !== loadSeq) return;
  if (!item) {
    showView("no-item");
    return;
  }
  showView("task");
  setStatus($("status"), "");
  $("task_add").disabled = false;
  $("task_due").value = "";
  $("task_due").placeholder = getSetting("defaultdue");
  $("include_message_body").checked = !!getSetting("includebody");
  showAttachmentInfo(item);

  const defaultProject = getSetting("defaultproject");
  fillProjects($("task_project"), defaultProject).then(() => fillAssignees(selectedValue($("task_project"))));

  try {
    const [title, description] = await Promise.all([
      formatWithMessage(getSetting("titleformat"), item),
      formatWithMessage(getSetting("descriptionformat"), item, getBodyMarkdown),
    ]);
    if (seq !== loadSeq) return;
    $("task_content").value = title;
    $("task_description").value = description;
  } catch (e) {
    if (seq === loadSeq) setStatus($("status"), "Could not read the email: " + e.message, "error");
  }
}

async function onAddTask(event) {
  event.preventDefault();
  const item = Office.context.mailbox.item;
  const status = $("status");
  const button = $("task_add");
  const content = $("task_content").value.trim();
  if (!content) {
    setStatus(status, "Enter a task name.", "error");
    return;
  }
  const projectId = selectedValue($("task_project"));
  const assigneeId = $("assignee_wrapper").hidden ? "" : selectedValue($("task_assignee"));
  const due = $("task_due").value.trim() || $("task_due").placeholder;

  button.disabled = true;
  setStatus(status, "Adding task...");
  try {
    let description = $("task_description").value;
    if ($("include_message_body").checked && item) {
      const body = await getBodyMarkdown(item);
      description = description ? description + "\n\n" + body : body;
    }
    if (description.length > MAX_DESCRIPTION) {
      description = description.slice(0, MAX_DESCRIPTION) + "\n\n[... truncated]";
    }

    const task = await addTask(content, due, projectId, assigneeId, description);

    let failures = [];
    if ($("include_attachments").checked && item) {
      failures = await uploadAttachments(item, task.id, projectId, (i, n, name) =>
        setStatus(status, "Task added. Uploading attachment " + i + " of " + n + ": " + name)
      );
    }

    status.className = "status " + (failures.length ? "error" : "ok");
    status.textContent = failures.length
      ? "Task added, but these attachments failed: " + failures.join(", ") + ". "
      : "Task added. ";
    const link = document.createElement("a");
    link.href = taskUrl(task);
    link.target = "_blank";
    link.rel = "noopener";
    link.textContent = "Open in Todoist";
    status.appendChild(link);
  } catch (e) {
    console.error("Adding task failed", e);
    setStatus(status, "Adding task failed: " + e.message, "error");
  } finally {
    button.disabled = false;
  }
}

// ---- settings view --------------------------------------------------------

function presetFor(title, description) {
  if (!description && title === FORMAT_DEFAULT) return "default";
  if (!description && title === FORMAT_MAILLINK) return "maillink";
  return "custom";
}

function updateCustomFormat() {
  $("custom_format").hidden = $("formatpreset").value !== "custom";
}

// The stored token is never shown or put back into the field - only whether one exists.
async function showTokenState() {
  const token = await loadToken();
  $("token_state").textContent = !token
    ? "No token stored on this device."
    : tokenIsSessionOnly()
    ? "Secure storage is unavailable here, so the token is held for this session only."
    : "A token is stored encrypted on this device. Enter a new one to replace it.";
  $("forget_token").hidden = !token;
  return token;
}

// Encrypts and stores a newly typed token, then clears the field.
async function storeTypedToken() {
  const typed = $("apitoken").value.trim();
  if (typed) {
    await storeToken(typed);
    $("apitoken").value = "";
  }
  return showTokenState();
}

async function openSettings() {
  showView("settings");
  setStatus($("settings_status"), "");
  $("apitoken").value = "";
  const token = await showTokenState();
  $("defaultdue").value = getSetting("defaultdue");
  const title = getSetting("titleformat");
  const description = getSetting("descriptionformat");
  $("formatpreset").value = presetFor(title, description);
  $("titleformat").value = title;
  $("descriptionformat").value = description;
  $("includebody").checked = !!getSetting("includebody");
  updateCustomFormat();
  if (token) fillProjects($("defaultproject"), getSetting("defaultproject"));
}

async function onLoadProjects() {
  const status = $("settings_status");
  try {
    if (!(await storeTypedToken())) {
      setStatus(status, "Enter your API token first.", "error");
      return;
    }
    setStatus(status, "Loading projects...");
    await fillProjects($("defaultproject"), getSetting("defaultproject"));
    setStatus(status, $("defaultproject").options.length ? "" : "No projects found.");
  } catch (e) {
    setStatus(status, e.message, "error");
  }
}

async function onSaveSettings(event) {
  event.preventDefault();
  const status = $("settings_status");
  const preset = $("formatpreset").value;
  let title = FORMAT_DEFAULT;
  let description = "";
  if (preset === "maillink") title = FORMAT_MAILLINK;
  if (preset === "custom") {
    title = $("titleformat").value || FORMAT_DEFAULT;
    description = $("descriptionformat").value;
  }
  try {
    const token = await storeTypedToken();
    await saveSettings({
      defaultproject: selectedValue($("defaultproject")),
      defaultdue: $("defaultdue").value,
      titleformat: title,
      descriptionformat: description,
      includebody: $("includebody").checked,
    });
    if (token) loadItem();
    else setStatus(status, "Saved. Enter your API token to start adding tasks.", "ok");
  } catch (e) {
    setStatus(status, e.message, "error");
  }
}

async function onForgetToken() {
  await clearToken();
  await showTokenState();
  setStatus($("settings_status"), "Token removed from this device.", "ok");
}

// ---- start ----------------------------------------------------------------

Office.onReady(() => {
  $("task-view").addEventListener("submit", onAddTask);
  $("task_project").addEventListener("change", () => fillAssignees(selectedValue($("task_project"))));
  $("settings-view").addEventListener("submit", onSaveSettings);
  $("load_projects").addEventListener("click", onLoadProjects);
  $("forget_token").addEventListener("click", onForgetToken);
  $("formatpreset").addEventListener("change", updateCustomFormat);
  $("settings-toggle").addEventListener("click", () => {
    if ($("settings-view").hidden) openSettings();
    else loadItem();
  });

  try {
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, loadItem);
  } catch (e) {
    console.warn("ItemChanged not supported - pane will not follow the selection", e);
  }
  loadItem();
});
