const SS = SpreadsheetApp.getActiveSpreadsheet();
const PLAYER_HEADERS = ["id", "name", "score", "streak", "inventory", "irs_target", "locked_out", "dunce", "super_prize", "theme_url", "trojan_word"];
const QUESTION_HEADERS = ["id", "category", "question", "options_json", "answer_index", "points"];
const WORD_HEADERS = ["word"];
const ADMIN_HEADERS = ["username", "password"];

const DEFAULT_WORDS = [
  "bamboozled", "shenanigans", "kerfuffle", "flabbergasted",
  "hullabaloo", "cattywampus", "lollygagging", "brouhaha",
  "gobbledygook", "persnickety", "malarkey", "discombobulated"
];

function setupSheets() {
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
    a.appendRow(["Q", "tfli2026"]);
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
  setupSheets();

  if (e && e.parameter && e.parameter.action === "login") {
    const u = String(e.parameter.user || "").trim().toLowerCase();
    const pw = String(e.parameter.pass || "").trim();
    const admins = sheetToObjects(SS.getSheetByName("Admins"));
    const match = admins.find(adm => String(adm.username).trim().toLowerCase() === u && String(adm.password).trim() === pw);
    return ContentService.createTextOutput(JSON.stringify({
      ok: Boolean(match),
      user: match ? String(match.username) : ""
    })).setMimeType(ContentService.MimeType.JSON);
  }

  const players = sheetToObjects(SS.getSheetByName("Players"));
  const questions = sheetToObjects(SS.getSheetByName("Questions"));
  const wordSheet = SS.getSheetByName("Trojan_Words");
  const lastWordRow = wordSheet.getLastRow();
  const trojanWords = lastWordRow >= 2
    ? wordSheet.getRange(2, 1, lastWordRow - 1, 1).getValues().map(r => String(r[0] || "").trim()).filter(Boolean)
    : [];
  const stateRow = SS.getSheetByName("Live_State").getRange("B2").getValue();

  return ContentService.createTextOutput(JSON.stringify({
    players: players,
    questions: questions,
    trojanWords: trojanWords,
    liveState: stateRow ? JSON.parse(stateRow) : getDefaultLiveState()
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  setupSheets();
  const payload = JSON.parse(e.postData.contents);

  if (payload.players) {
    overwriteSheet(SS.getSheetByName("Players"), PLAYER_HEADERS, payload.players);
  }
  if (payload.questions) {
    overwriteSheet(SS.getSheetByName("Questions"), QUESTION_HEADERS, payload.questions);
  }
  if (Array.isArray(payload.trojanWords)) {
    const rows = payload.trojanWords.map(w => ({ word: String(w).trim() })).filter(r => r.word);
    overwriteSheet(SS.getSheetByName("Trojan_Words"), WORD_HEADERS, rows);
  }
  if (payload.liveState) {
    payload.liveState.updatedAt = Date.now();
    SS.getSheetByName("Live_State").getRange("B2").setValue(JSON.stringify(payload.liveState));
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
  sheet.clearContents();
  const grid = [headers];
  rows.forEach(function(r) {
    grid.push(headers.map(function(h) { return r[h] !== undefined ? r[h] : ""; }));
  });
  sheet.getRange(1, 1, grid.length, headers.length).setValues(grid);
}