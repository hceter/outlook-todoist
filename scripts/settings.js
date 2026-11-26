// Settings live in Office roamingSettings: stored in the mailbox, so they follow the user
// across Outlook on the web, new Outlook and classic Outlook. The project list is only a
// display cache, so it goes in localStorage, which can be missing or throw.
// The API token is NOT a setting - it is a secret, kept encrypted on the device by secret.js.
// Never add it here: roamingSettings are plain text in the mailbox.

const FORMAT_DEFAULT = "Mail by %author%: %subject%";
const FORMAT_MAILLINK = "[Mail by %author%: %subject%](%msgurl%)";

const SETTING_DEFAULTS = {
  defaultproject: "",
  defaultdue: "Today",
  titleformat: FORMAT_DEFAULT,
  descriptionformat: "",
  includebody: false,
};

function getSetting(key) {
  const value = Office.context.roamingSettings.get(key);
  return value === undefined || value === null ? SETTING_DEFAULTS[key] : value;
}

function saveSettings(values) {
  const rs = Office.context.roamingSettings;
  Object.keys(values).forEach((key) => rs.set(key, values[key]));
  return new Promise((resolve, reject) =>
    rs.saveAsync((result) =>
      result.status === Office.AsyncResultStatus.Succeeded
        ? resolve()
        : reject(new Error("Saving settings failed: " + result.error.message))
    )
  );
}

function cacheGet(key) {
  try {
    return localStorage.getItem("outlook-todoist." + key);
  } catch (e) {
    return null;
  }
}

function cacheSet(key, value) {
  try {
    localStorage.setItem("outlook-todoist." + key, value);
  } catch (e) {
    // no storage (private window, blocked site data) - the cache is optional
  }
}
