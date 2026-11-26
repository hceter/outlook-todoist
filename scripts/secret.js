// Secure storage for the Todoist API token.
//
// The token is encrypted with AES-GCM under a key generated in this browser/Outlook with
// extractable = false: the browser's crypto engine holds it and no script, including this one,
// can read its bytes - it can only be USED to encrypt and decrypt, here, on this origin.
// Key and ciphertext both live in this origin's IndexedDB, so the token:
//   - never goes to roamingSettings, so it is not in the mailbox (admins, EWS, Graph apps)
//   - is not readable from a copied browser profile without that profile's key store
//   - must be entered once per device/browser (each has its own key) - by design
// If IndexedDB is unavailable (private window, blocked site data) the token is kept in memory
// for this pane session only; it is never written anywhere in plain text.

const SECRET_DB = "outlook-todoist";
const SECRET_STORE = "secrets";
const KEY_ID = "tokenKey";
const TOKEN_ID = "apitoken";

let tokenCache = null; // decrypted token for this pane session
let memoryOnly = false; // true when IndexedDB is unavailable

function idbOpen() {
  return new Promise((resolve, reject) => {
    let req;
    try {
      req = indexedDB.open(SECRET_DB, 1);
    } catch (e) {
      reject(e);
      return;
    }
    req.onupgradeneeded = () => req.result.createObjectStore(SECRET_STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function idbRun(mode, fn) {
  const db = await idbOpen();
  try {
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(SECRET_STORE, mode);
      const req = fn(tx.objectStore(SECRET_STORE));
      tx.oncomplete = () => resolve(req && req.result);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  } finally {
    db.close();
  }
}

const idbGet = (id) => idbRun("readonly", (s) => s.get(id));
const idbPut = (id, value) => idbRun("readwrite", (s) => s.put(value, id));
const idbDelete = (id) => idbRun("readwrite", (s) => s.delete(id));

async function getOrCreateKey() {
  let key = await idbGet(KEY_ID);
  if (!key) {
    key = await crypto.subtle.generateKey({ name: "AES-GCM", length: 256 }, false, [
      "encrypt",
      "decrypt",
    ]);
    await idbPut(KEY_ID, key);
  }
  return key;
}

async function storeToken(token) {
  token = (token || "").trim();
  tokenCache = token;
  try {
    const key = await getOrCreateKey();
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const data = await crypto.subtle.encrypt(
      { name: "AES-GCM", iv },
      key,
      new TextEncoder().encode(token)
    );
    await idbPut(TOKEN_ID, { iv, data });
    memoryOnly = false;
  } catch (e) {
    console.warn("Secure storage unavailable - token kept for this session only", e);
    memoryOnly = true;
  }
  await removeLegacyToken();
}

async function loadToken() {
  if (tokenCache !== null) return tokenCache;
  await migrateLegacyToken();
  if (tokenCache !== null) return tokenCache;
  try {
    const record = await idbGet(TOKEN_ID);
    const key = record && (await idbGet(KEY_ID));
    if (!record || !key) {
      tokenCache = "";
      return "";
    }
    const plain = await crypto.subtle.decrypt({ name: "AES-GCM", iv: record.iv }, key, record.data);
    tokenCache = new TextDecoder().decode(plain);
  } catch (e) {
    // no storage, or the key was cleared - the user has to enter the token again
    console.warn("Could not read the stored token", e);
    memoryOnly = true;
    tokenCache = "";
  }
  return tokenCache;
}

async function clearToken() {
  tokenCache = "";
  try {
    await idbDelete(TOKEN_ID);
  } catch (e) {
    // nothing stored
  }
  await removeLegacyToken();
}

function tokenIsSessionOnly() {
  return memoryOnly;
}

// Version 1.0 kept the token in roamingSettings (the mailbox). Move it into secure storage
// and remove the mailbox copy.
async function migrateLegacyToken() {
  const legacy = Office.context.roamingSettings.get("apitoken");
  if (legacy) await storeToken(legacy);
}

async function removeLegacyToken() {
  const rs = Office.context.roamingSettings;
  if (rs.get("apitoken") === undefined || rs.get("apitoken") === null) return;
  rs.remove("apitoken");
  await new Promise((resolve) => rs.saveAsync(() => resolve()));
}
