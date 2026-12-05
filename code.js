const SS = SpreadsheetApp.getActiveSpreadsheet();
const PLAYER_HEADERS = ["id", "name", "score", "streak", "inventory", "irs_target", "locked_out", "dunce", "super_prize", "theme_url", "trojan_word", "sale_seconds"];
const QUESTION_HEADERS = ["id", "category", "question", "options_json", "answer_index", "points"];
const WORD_HEADERS = ["word"];
const ADMIN_HEADERS = ["username", "password"];

const DEFAULT_WORDS = [
  "bamboozled", "shenanigans", "kerfuffle", "flabbergasted",
  "hullabaloo", "cattywampus", "lollygagging", "brouhaha",
  "gobbledygook", "persnickety", "malarkey", "discombobulated"
];

const ALL_SHEETS = ["Players", "Questions", "Trojan_Words", "Admins", "Live_State", "Backup", "Admin_Session"];

function setupSheets(force) {
  if (!force && ALL_SHEETS.every(n => SS.getSheetByName(n))) return;
  let p = SS.getSheetByName("Players");
  if (!p) {
    p = SS.insertSheet("Players");
    p.appendRow(PLAYER_HEADERS);
  } else {
    p.getRange(1, 1, 1, PLAYER_HEADERS.length).setValues([PLAYER_HEADERS]);
  }

  let q = SS.getSheetByName("Questions");
  if (!q) {
    q = SS.insertSheet("Questions");
    q.appendRow(QUESTION_HEADERS);
  } else {
    q.getRange(1, 1, 1, QUESTION_HEADERS.length).setValues([QUESTION_HEADERS]);
  }

  let w = SS.getSheetByName("Trojan_Words");
  if (!w) {
    w = SS.insertSheet("Trojan_Words");
    const grid = [WORD_HEADERS].concat(DEFAULT_WORDS.map(word => [word]));
    w.getRange(1, 1, grid.length, 1).setValues(grid);
  } else {
    w.getRange(1, 1, 1, 1).setValues([WORD_HEADERS]);
    if (w.getLastRow() < 2) {
      const grid = DEFAULT_WORDS.map(word => [word]);
      w.getRange(2, 1, grid.length, 1).setValues(grid);
    }
  }

  let a = SS.getSheetByName("Admins");
  if (!a) {
    a = SS.insertSheet("Admins");
    a.appendRow(ADMIN_HEADERS);
  }

  if (!SS.getSheetByName("Admin_Session")) {
    SS.insertSheet("Admin_Session").appendRow(["logged_in_user", "session_id", "last_seen_ms", "last_seen"]);
  }

  if (!SS.getSheetByName("Backup")) {
    SS.insertSheet("Backup").appendRow(["time", "sheet", "json"]);
  }

  let s = SS.getSheetByName("Live_State");
  if (!s) {
    s = SS.insertSheet("Live_State");
    s.appendRow(["key", "value"]);
    s.appendRow(["state_json", JSON.stringify(getDefaultLiveState())]);
  } else if (!s.getRange("B2").getValue()) {
    s.getRange("A1:B1").setValues([["key", "value"]]);
    s.getRange("A2:B2").setValues([["state_json", JSON.stringify(getDefaultLiveState())]]);
  }
}

function hashPass(pw) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pw), Utilities.Charset.UTF_8)
    .map(b => ((b < 0 ? b + 256 : b)).toString(16).padStart(2, "0")).join("");
}

function getWriteKey() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty("WRITE_KEY");
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); props.setProperty("WRITE_KEY", k); }
  return k;
}

const SESSION_TTL_MS = 120000;
const SERVER_VERSION = "2026-12-05k";

function readSession() {
  const sh = SS.getSheetByName("Admin_Session");
  if (!sh || sh.getLastRow() < 2) return null;
  const r = sh.getRange(2, 1, 1, 3).getValues()[0];
  if (!r[1] || String(r[0]) === "LOGGED OUT") return null;
  return { user: String(r[0]), sid: String(r[1]), lastSeen: Number(r[2]) || 0 };
}

function writeSession(sid, user) {
  SS.getSheetByName("Admin_Session").getRange(2, 1, 1, 4).setValues([[user, sid, Date.now(), new Date().toLocaleString()]]);
}

function clearSession() {
  const sh = SS.getSheetByName("Admin_Session");
  if (sh) sh.getRange(2, 1, 1, 4).setValues([["LOGGED OUT", "LOGGED OUT", "LOGGED OUT", "LOGGED OUT"]]);
}

function sessionFresh(s) {
  return Boolean(s) && Date.now() - Number(s.lastSeen || 0) < SESSION_TTL_MS;
}

// Session ids that were deliberately logged out. They can never re-claim a seat,
// so a late ping or queued save from a closed session can't resurrect it.
function markReleased(sid) {
  try { CacheService.getScriptCache().put("released_" + sid, "1", 21600); } catch (err) {}
}

function wasReleased(sid) {
  try { return CacheService.getScriptCache().get("released_" + sid) === "1"; } catch (err) { return false; }
}

// Gives up the seat for a session id. final=true (explicit Log out click) also blocks that id from reclaiming it.
function releaseSid(sid, final) {
  if (!sid) return true;
  if (final) markReleased(sid);
  const lk = LockService.getScriptLock();
  let locked = false;
  try { lk.waitLock(10000); locked = true; } catch (err) { /* clear anyway: a stuck seat is worse than a tiny race */ }
  try {
    const s = readSession();
    if (s && s.sid === sid) clearSession();
    const after = readSession();
    return !(after && after.sid === sid);
  } finally {
    if (locked) lk.releaseLock();
  }
}

// Heartbeat: keeps your seat, or re-claims it if it is empty or expired.
function touchSession(sid, user) {
  if (!sid) return { valid: false, holder: "" };
  if (wasReleased(sid)) return { valid: false, holder: "", released: true };
  const s = readSession();
  if (s && s.sid === sid) { writeSession(sid, s.user); return { valid: true, holder: s.user }; }
  if (!sessionFresh(s)) { writeSession(sid, user || (s && s.user) || "admin"); return { valid: true, holder: user || "admin" }; }
  return { valid: false, holder: s.user };
}

// The TV page may advance the question on its own, but only when auto mode is on and the timer is really up.
function tvAdvanceAllowed(payload) {
  try {
    const raw = SS.getSheetByName("Live_State").getRange("B2").getValue();
    const st = raw ? JSON.parse(raw) : {};
    const next = payload.liveState || {};
    const intervalMs = Math.max(10, Number(st.autoAdvanceSec) || 60) * 1000;
    return Boolean(st.autoMode && st.autoStartedAt && next.autoMode === true &&
      Number(next.autoStartedAt) > Number(st.autoStartedAt) &&
      Date.now() - Number(st.autoStartedAt) >= intervalMs - 3000);
  } catch (err) { return false; }
}

function dedupeWords(list) {
  const seen = {};
  return list.map(w => String(w).trim()).filter(w => {
    const k = w.toLowerCase();
    if (!w || seen[k]) return false;
    seen[k] = true;
    return true;
  });
}

function backupSheet(name, rows) {
  try {
    const props = PropertiesService.getScriptProperties();
    const key = "LAST_BACKUP_" + name;
    const now = Date.now();
    if (now - Number(props.getProperty(key) || 0) < 10 * 60 * 1000) return;
    props.setProperty(key, String(now));
    const b = SS.getSheetByName("Backup");
    const json = JSON.stringify(rows);
    const CHUNK = 45000;
    const parts = Math.max(1, Math.ceil(json.length / CHUNK));
    const stamp = new Date().toISOString();
    for (let i = 0; i < parts; i++) {
      b.appendRow([stamp, parts > 1 ? name + " (" + (i + 1) + "/" + parts + ")" : name, json.slice(i * CHUNK, (i + 1) * CHUNK)]);
    }
    const extra = b.getLastRow() - 61;
    if (extra > 0) b.deleteRows(2, extra);
  } catch (err) {
    // A failed backup must never stop the real save.
  }
}

function getDefaultLiveState() {
  return {
    activeQuestionId: null,
    hiddenOptions: [],
    lockedPlayerId: null,
    alreadyLocked: false,
    revealStatus: "idle",
    wheelResult: "",
    wheelAngle: 30,
    repoCards: [],
    repoStopAngle: 30,
    repoCardLabel: "",
    slotResult: "",
    bannerText: "READY FOR TRIVIA",
    standingByText: "Eyes on the board! Next question coming up...",
    suddenDeath: false,
    autoMode: false,
    saleSongPlayer: "",
    saleSongUrl: "",
    saleSongDuration: 8,
    themeKillAt: 0,
    pendingVeto: null,
    clashAttacker: "",
    clashDefender: "",
    updatedAt: Date.now()
  };
}

function doGet(e) {
  try {
    return doGetInner(e);
  } catch (err) {
    // Session actions report the error as JSON so the page can show it. A failed STATE read must keep
    // failing (not return JSON without players), or the pages would treat it as "no players" and could
    // save that empty state over the sheet.
    const act = e && e.parameter && e.parameter.action;
    if (["login", "logout", "ping", "seat"].indexOf(act) === -1) throw err;
    return ContentService.createTextOutput(JSON.stringify({
      ok: false, valid: false, err: String(err && err.stack ? err.stack : err).slice(0, 400), v: SERVER_VERSION
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGetInner(e) {
  // Cheap health check: touches no sheets, so it tells you which code version is really live.
  if (e && e.parameter && e.parameter.action === "version") {
    return ContentService.createTextOutput(JSON.stringify({ v: SERVER_VERSION })).setMimeType(ContentService.MimeType.JSON);
  }
  setupSheets();

  if (e && e.parameter && e.parameter.action === "login") {
    const u = String(e.parameter.user || "").trim().toLowerCase();
    const pw = String(e.parameter.pass || "").trim();
    const admins = sheetToObjects(SS.getSheetByName("Admins"));
    const h = hashPass(pw);
    const adminSheet = SS.getSheetByName("Admins");
    let matchRow = -1;
    admins.forEach(function(adm, i) {
      if (matchRow !== -1 || String(adm.username).trim().toLowerCase() !== u) return;
      const stored = String(adm.password).trim();
      if (stored === h) matchRow = i;
      else if (stored === pw) { matchRow = i; adminSheet.getRange(i + 2, 2).setValue(h); }
    });
    let out = { ok: false, user: "", key: "", sid: "" };
    if (matchRow !== -1) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const cur = readSession();
        const force = String(e.parameter.force || "") === "1";
        if (sessionFresh(cur) && !force) {
          out = { ok: false, capped: true, holder: String(cur.user), user: "", key: "", sid: "" };
        } else {
          const sid = Utilities.getUuid();
          const name = String(admins[matchRow].username);
          writeSession(sid, name);
          out = { ok: true, user: name, key: getWriteKey(), sid: sid };
        }
      } finally {
        lock.releaseLock();
      }
    }
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }

  if (e && e.parameter && e.parameter.action === "seat") {
    const cur = readSession();
    return ContentService.createTextOutput(JSON.stringify({ held: cur ? cur.user : "", v: SERVER_VERSION })).setMimeType(ContentService.MimeType.JSON);
  }

  if (e && e.parameter && e.parameter.action === "logout") {
    const freed = releaseSid(String(e.parameter.session || e.parameter.sid || ""), String(e.parameter.final || "") === "1");
    return ContentService.createTextOutput(JSON.stringify({ ok: true, cleared: freed, v: SERVER_VERSION })).setMimeType(ContentService.MimeType.JSON);
  }

  if (e && e.parameter && e.parameter.action === "ping") {
    const r = touchSession(String(e.parameter.session || e.parameter.sid || ""), String(e.parameter.user || ""));
    r.v = SERVER_VERSION;
    return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
  }

  const cache = CacheService.getScriptCache();
  const cached = cache.get("state_v1");
  if (cached) return ContentService.createTextOutput(cached).setMimeType(ContentService.MimeType.JSON);

  const players = sheetToObjects(SS.getSheetByName("Players"));
  const questions = sheetToObjects(SS.getSheetByName("Questions"));
  const wordSheet = SS.getSheetByName("Trojan_Words");
  const lastWordRow = wordSheet.getLastRow();
  const trojanWords = lastWordRow >= 2
    ? wordSheet.getRange(2, 1, lastWordRow - 1, 1).getValues().map(r => String(r[0] || "").trim()).filter(Boolean)
    : [];
  const stateRow = SS.getSheetByName("Live_State").getRange("B2").getValue();

  const out = JSON.stringify({
    players: players,
    questions: questions,
    trojanWords: trojanWords,
    liveState: stateRow ? JSON.parse(stateRow) : getDefaultLiveState()
  });
  try { cache.put("state_v1", out, 5); } catch (err) {}
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const deny = function(why) {
    return ContentService.createTextOutput(JSON.stringify({ status: why })).setMimeType(ContentService.MimeType.JSON);
  };
  let payload;
  try { payload = JSON.parse(e.postData.contents); } catch (err) { return deny("bad_json"); }
  if (payload && payload.action === "logout") {
    releaseSid(String(payload.sid || ""), payload.final === true);
    return deny("ok");
  }
  if (!payload) return deny("denied");
  if (payload.releaseSeat === true && payload.key === getWriteKey()) {
    releaseSid(String(payload.sid || ""), true);
    return deny("ok");
  }
  if (payload.key === getWriteKey()) {
    if (!touchSession(String(payload.sid || ""), "").valid) return deny("kicked");
  } else if (tvAdvanceAllowed(payload)) {
    delete payload.questions;
    delete payload.trojanWords;
    if (payload.players) {
      const have = sheetToObjects(SS.getSheetByName("Players")).map(function(p) { return String(p.id); }).sort().join("|");
      const got = payload.players.map(function(p) { return String(p.id); }).sort().join("|");
      if (!payload.players.length || have !== got) delete payload.players;
    }
  } else {
    return deny("denied");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    setupSheets();
    if (payload.players) {
      backupSheet("Players", payload.players);
      overwriteSheet(SS.getSheetByName("Players"), PLAYER_HEADERS, payload.players);
    }
    if (payload.questions) {
      backupSheet("Questions", payload.questions);
      overwriteSheet(SS.getSheetByName("Questions"), QUESTION_HEADERS, payload.questions);
    }
    if (Array.isArray(payload.trojanWords)) {
      const rows = dedupeWords(payload.trojanWords).map(w => ({ word: w }));
      overwriteSheet(SS.getSheetByName("Trojan_Words"), WORD_HEADERS, rows);
    }
    if (payload.liveState) {
      payload.liveState.updatedAt = Date.now();
      SS.getSheetByName("Live_State").getRange("B2").setValue(JSON.stringify(payload.liveState));
    }
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove("state_v1");
  } finally {
    lock.releaseLock();
  }

  return ContentService.createTextOutput(JSON.stringify({
    status: "ok",
    updatedAt: Date.now()
  })).setMimeType(ContentService.MimeType.JSON);
}

function sheetToObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data.slice(1).map(function(row) {
    const obj = {};
    headers.forEach(function(h, i) { obj[h] = row[i]; });
    return obj;
  });
}

function overwriteSheet(sheet, headers, rows) {
  const grid = [headers];
  rows.forEach(function(r) {
    grid.push(headers.map(function(h) { return r[h] !== undefined ? r[h] : ""; }));
  });
  // Write the new data first, then clear whatever is left over. (Clearing first leaves the sheet empty for a
  // moment, and anyone reading at that instant would see zero players/questions.)
  sheet.getRange(1, 1, grid.length, headers.length).setValues(grid);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow > grid.length) sheet.getRange(grid.length + 1, 1, lastRow - grid.length, Math.max(lastCol, headers.length)).clearContent();
  if (lastCol > headers.length) sheet.getRange(1, headers.length + 1, Math.min(lastRow, grid.length), lastCol - headers.length).clearContent();
}
