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

const ALL_SHEETS = ["Players", "Questions", "Trojan_Words", "Admins", "Live_State", "Backup", "Admin_Session", "Sales", "Inventory"];

const PRODUCTS = ["TSUS", "POSUS", "MAUS", "PMUS", "FSSUS", "MSUS", "PEOUS", "DMUS", "VTUS", "FCUS", "ASUS", "BLUS"];
const ALTERS = ["HTK", "NS", "RP"];
const HTK_PRODUCTS = ["TSUS", "POSUS", "MAUS"];   // only these products have an HTK alter
function altersFor(p) { return ALTERS.filter(function(a) { return a !== "HTK" || HTK_PRODUCTS.indexOf(p) >= 0; }); }
const SALES_HEADERS = ["id", "rep", "product1", "alter1", "product2", "alter2", "product3", "alter3", "qty", "amount", "date", "time"];
// Inventory tracks two stock lines per product: HTK, and SALES (regular sales = NS + RP together).
// Sales themselves still record NS / RP / HTK separately.
const INV_ALTERS = ["HTK", "SALES"];
function invAltersFor(p) { return INV_ALTERS.filter(function(a) { return a !== "HTK" || HTK_PRODUCTS.indexOf(p) >= 0; }); }
function invKey(a) { return a === "HTK" ? "HTK" : "SALES"; }   // NS and RP both count against SALES
const INV_HEADERS = ["id", "product", "alter", "expected", "price", "sold", "left", "adjust"];
const NEW_SHEETS = { Sales: SALES_HEADERS, Inventory: INV_HEADERS };

function setupSheets(force) {
  if (!force && ALL_SHEETS.every(n => SS.getSheetByName(n))) return;
  Object.keys(NEW_SHEETS).forEach(function(n) {
    if (SS.getSheetByName(n)) return;
    const sh = SS.insertSheet(n);
    sh.appendRow(NEW_SHEETS[n]);
    if (n === "Sales") sh.getRange("K:L").setNumberFormat("@");
  });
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
const SERVER_VERSION = "2026-12-07-htk-sales-inventory";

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

function salesData() {
  const tz = SS.getSpreadsheetTimeZone();
  const up = function(v) { return String(v == null ? "" : v).trim().toUpperCase(); };
  const stored = sheetToObjects(SS.getSheetByName("Inventory"));
  const priceBy = {}, priceProd = {};
  stored.forEach(function(r) {
    const p = up(r.product), a = up(r.alter), pr = Number(r.price) || 0;
    if (PRODUCTS.indexOf(p) < 0) return;
    priceBy[p + "|" + a] = pr;
    if (pr && a !== "HTK" && !priceProd[p]) priceProd[p] = pr;   // base price comes from SALES (or legacy NS/RP), HTK is set separately
  });
  const priceFor = function(p, a) { const v = priceBy[p + "|" + invKey(a)]; return v ? v : (a !== "HTK" ? (priceProd[p] || 0) : 0); };
  const sales = sheetToObjects(SS.getSheetByName("Sales")).map(function(r) {
    if (r.date instanceof Date) r.date = Utilities.formatDate(r.date, tz, "yyyy-MM-dd");
    if (r.time instanceof Date) r.time = Utilities.formatDate(r.time, tz, "HH:mm");
    let qty = 0, sum = 0;
    [1, 2, 3].forEach(function(n) {
      let p = up(r["product" + n]), a = up(r["alter" + n]);
      if (PRODUCTS.indexOf(p) < 0) { p = ""; a = ""; }
      if (altersFor(p).indexOf(a) < 0) a = "";
      r["product" + n] = p; r["alter" + n] = a;
      if (p) { qty++; sum += priceFor(p, a); }
    });
    r.qty = qty;
    if (r.amount === "" || r.amount == null) r.amount = sum;
    return r;
  });
  const sold = {};
  sales.forEach(function(x) { [1, 2, 3].forEach(function(n) { if (x["product" + n] && x["alter" + n]) { const k = x["product" + n] + "|" + invKey(x["alter" + n]); sold[k] = (sold[k] || 0) + 1; } }); });
  const inventory = [];
  PRODUCTS.forEach(function(p) {
    invAltersFor(p).forEach(function(a) {
      let row = stored.filter(function(r) { return up(r.product) === p && up(r.alter) === a; })[0] || {};
      if (a === "SALES" && !stored.some(function(r) { return up(r.product) === p && up(r.alter) === "SALES"; })) {
        // Not migrated yet: combine the old NS and RP stock rows so nothing is lost.
        const old = stored.filter(function(r) { return up(r.product) === p && (up(r.alter) === "NS" || up(r.alter) === "RP"); });
        row = { expected: old.reduce(function(s, r) { return s + (Number(r.expected) || 0); }, 0), adjust: old.reduce(function(s, r) { return s + (Number(r.adjust) || 0); }, 0) };
      }
      const expected = Number(row.expected) || 0, counted = sold[p + "|" + a] || 0, adj = Number(row.adjust) || 0, so = counted + adj;   // sold = auto count + manual adjustment (for data from before this system)
      inventory.push({ id: p + "-" + a, product: p, alter: a, expected: expected, price: priceFor(p, a), sold: so, counted: counted, adjust: adj, left: expected - so });
    });
  });
  let invText = "";
  try { const raw = SS.getSheetByName("Live_State").getRange("B2").getValue(); const ls = raw ? JSON.parse(raw) : {}; invText = String((ls.idle && ls.idle.invText) || ""); } catch (e) {}
  return { sales: sales, inventory: inventory, invText: invText };
}

// ONE-TIME (safe to re-run): moves the old NS / RP inventory rows into the new SALES row and saves the sheet.
// SALES = NS + RP combined (expected, adjustments and units sold carry over, so "left" is unchanged). HTK rows are untouched.
// A copy of the old sheet goes to the Backup tab first. Run it once from the Apps Script editor.
function migrateInventoryToSales() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    setupSheets();
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty("LAST_BACKUP_InventoryBeforeMigration");
    backupSheet("InventoryBeforeMigration", sheetToObjects(SS.getSheetByName("Inventory")));
    const cur = salesData().inventory;
    overwriteSheet(SS.getSheetByName("Inventory"), INV_HEADERS, cur);
    SpreadsheetApp.flush();
    Logger.log("Inventory migrated: " + cur.length + " rows (HTK + SALES).");
  } finally {
    lock.releaseLock();
  }
}

// Report: ?action=report&type=sales|inventory[&format=csv|json][&date=YYYY-MM-DD | &from=..&to=..]
function reportOut(p) {
  const d = salesData();
  const isInv = String(p.type) === "inventory";
  const headers = isInv ? INV_HEADERS : SALES_HEADERS;
  let rows = isInv ? d.inventory : d.sales;
  if (!isInv) {
    const from = String(p.date || p.from || ""), to = String(p.date || p.to || "");
    rows = rows.filter(function(r) { return (!from || String(r.date) >= from) && (!to || String(r.date) <= to); });
  }
  if (String(p.format) === "json") {
    return ContentService.createTextOutput(JSON.stringify(rows)).setMimeType(ContentService.MimeType.JSON);
  }
  const esc = function(v) { v = String(v === undefined || v === null ? "" : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
  const csv = [headers.join(",")].concat(rows.map(function(r) { return headers.map(function(h) { return esc(r[h]); }).join(","); })).join("\n");
  return ContentService.createTextOutput(csv).setMimeType(ContentService.MimeType.CSV);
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
  const page = e && e.parameter && String(e.parameter.page || "").toLowerCase();
  if (page === "display" || page === "operations") {
    return HtmlService.createHtmlOutputFromFile(page)
      .setTitle(page === "display" ? "TFLI Floor Trivia — TV Display" : "TFLI Host Cockpit")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // Cheap health check: touches no sheets, so it tells you which code version is really live.
  if (e && e.parameter && e.parameter.action === "version") {
    return ContentService.createTextOutput(JSON.stringify({ v: SERVER_VERSION })).setMimeType(ContentService.MimeType.JSON);
  }
  setupSheets();

  if (e && e.parameter && e.parameter.action === "sales_data") {
    return ContentService.createTextOutput(JSON.stringify(salesData())).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.action === "report") return reportOut(e.parameter);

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
    if (Array.isArray(payload.inventory)) {
      const inv = payload.inventory.filter(function(r) { return PRODUCTS.indexOf(String(r.product)) >= 0 && invAltersFor(String(r.product)).indexOf(String(r.alter)) >= 0; }).map(function(r) {
        return { id: r.product + "-" + r.alter, product: r.product, alter: r.alter, expected: Number(r.expected) || 0, price: Number(r.price) || 0, sold: 0, left: 0, adjust: Number(r.adjust) || 0 };
      });
      backupSheet("Inventory", inv);
      overwriteSheet(SS.getSheetByName("Inventory"), INV_HEADERS, inv);
      // sold and left are formulas-by-calculation in salesData(); keep the sheet columns in step for the report
      const cur = salesData().inventory, sh2 = SS.getSheetByName("Inventory");
      overwriteSheet(sh2, INV_HEADERS, cur);
    }
    if (Array.isArray(payload.sales)) {
      const price = salesData().inventory;
      const priceFor = function(p, a) { const e = price.filter(function(r) { return r.product === p && r.alter === invKey(a); })[0]; return e ? e.price : 0; };
      const rows = payload.sales.map(function(r) {
        const out = { id: r.id, rep: r.rep, date: r.date, time: r.time };
        let qty = 0, sum = 0;
        [1, 2, 3].forEach(function(n) {
          let p = String(r["product" + n] || "").trim().toUpperCase(), a = String(r["alter" + n] || "").trim().toUpperCase();
          if (PRODUCTS.indexOf(p) < 0) { p = ""; a = ""; }
          if (altersFor(p).indexOf(a) < 0) a = "";
          out["product" + n] = p; out["alter" + n] = a;
          if (p) { qty++; sum += priceFor(p, a); }
        });
        out.qty = qty;
        out.amount = (r.amount === "" || r.amount == null) ? sum : (Number(r.amount) || 0);
        return out;
      });
      backupSheet("Sales", rows);
      const sh = SS.getSheetByName("Sales");
      sh.getRange("A:L").setNumberFormat("General");
      sh.getRange("K:L").setNumberFormat("@");
      overwriteSheet(sh, SALES_HEADERS, rows);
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