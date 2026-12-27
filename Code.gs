/**
 * 比賽計分程式（Google Apps Script）— 三戰兩勝＋積分排名版
 * 使用方式：綁定在一個 Google 試算表上，部署為網頁應用程式，作為 GitHub Pages 前端的 API。
 * 資料會存在同一個試算表的「選手」與「比賽紀錄」兩個工作表中。
 *
 * 積分預設（可在網頁上修改，改完所有排名即時重算）：
 *   2:0 獲勝得 3 分，落敗 0 分
 *   2:1 獲勝得 2 分，落敗 1 分
 */

var SPREADSHEET_ID = '1BpIqR6n4KMyBa-J2j_DKtisYhVL3AddTvJttgp0YwOw'; // 比賽計分資料庫試算表
var PLAYER_SHEET = '選手';
var MATCH_SHEET = '比賽紀錄';
var PLAYER_HEADERS = ['選手號碼', '姓名', '建立時間', '所屬比賽', '列入排名'];
var MATCH_HEADERS = ['比賽編號', '時間', '選手A號碼', '選手A姓名', '選手B號碼', '選手B姓名',
  'A總得分', 'B總得分', '勝者號碼', '勝者姓名', '備註', 'A勝局', 'B勝局', '各局比分', '場次序號', '所屬比賽', '列入計算'];
var DEFAULT_SETTINGS = { win20: 3, loss20: 0, win21: 2, loss21: 1 };
var ADMIN_HASH = '1991aa2c5775f9be8a1cef5e8a9d9066a0855173d82e00177396b8f86dd42e99';
var VIEW_HASH = '1dc95432dc93ac48acaa2a34927796a5f8a7f18ed9fdcef6291031d260b8d25d';

function sha256Hex_(text) {
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text || ''), Utilities.Charset.UTF_8);
  return digest.map(function (b) {
    var v = b < 0 ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}

function roleOf_(auth) {
  var h = sha256Hex_(auth);
  if (h === ADMIN_HASH) return 'admin';
  if (h === VIEW_HASH) return 'viewer';
  return '';
}

/**
 * API 入口：GitHub Pages 前端透過這裡讀寫 Google 試算表。
 * 部署為網頁應用程式時：執行身分「我」、存取權「任何人」。
 */
function doGet(e) {
  ensureSheets_();
  if (e && e.parameter && e.parameter.action === 'getData') {
    var role = roleOf_(e.parameter.auth);
    if (!role) return json_({ ok: false, error: '密碼不對' });
    // 查閱者一樣鎖定最新比賽，不能從 GET 入口繞過（getData 會依 role 處理）
    return json_({ ok: true, data: getData(null, role) });
  }
  return ContentService.createTextOutput('比賽計分 API 運作中。前端請開 GitHub Pages 網址。');
}

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var args = req.args || [];
    var handlers = {
      getData: function () { return getData(args[0], roleOf_(req.auth)); },
      addPlayer: function () { return addPlayer(args[0], args[1], args[2]); },
      addPlayers: function () { return addPlayers(args[0], args[1]); },
      deletePlayer: function () { return deletePlayer(args[0], args[1]); },
      renamePlayer: function () { return renamePlayer(args[0], args[1], args[2]); },
      addMatch: function () { return addMatch(args[0], args[1], args[2], args[3], args[4], args[5]); },
      addMatches: function () { return addMatches(args[0], args[1]); },
      deleteMatch: function () { return deleteMatch(args[0], args[1]); },
      saveSettings: function () { return saveSettings(args[0], args[1]); },
      createCompetition: function () { return createCompetition(args[0]); },
      renameCompetition: function () { return renameCompetition(args[0], args[1]); },
      deleteCompetition: function () { return deleteCompetition(args[0]); },
      setMatchCounted: function () { return setMatchCounted(args[0], args[1], args[2]); },
      setPlayerCounted: function () { return setPlayerCounted(args[0], args[1], args[2]); }
    };
    if (!handlers[req.action]) throw new Error('未知操作：' + req.action);
    var role = roleOf_(req.auth);
    if (!role) throw new Error('密碼不對，請重新整理後再輸入密碼');
    if (req.action !== 'getData' && role !== 'admin') throw new Error('查閱密碼只能觀看，不能輸入或更動資料');
    return json_({ ok: true, data: handlers[req.action]() });
  } catch (err) {
    return json_({ ok: false, error: err.message || String(err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 在試算表開啟時加一個選單（選用） */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('比賽計分')
    .addItem('初始化工作表', '初始化')
    .addToUi();
}

/** 手動執行一次即可建立工作表（不執行也沒關係，開啟網頁時會自動建立） */
function 初始化() {
  getSpreadsheet_().rename('比賽計分資料庫');
  ensureSheets_();
}

function getSpreadsheet_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheets_() {
  var ss = getSpreadsheet_();
  var players = ss.getSheetByName(PLAYER_SHEET) || ss.insertSheet(PLAYER_SHEET);
  if (players.getLastRow() === 0) {
    players.appendRow(PLAYER_HEADERS);
    players.getRange(1, 1, 1, PLAYER_HEADERS.length).setFontWeight('bold');
    players.setFrozenRows(1);
  } else if (players.getLastColumn() < PLAYER_HEADERS.length) {
    var pStart = players.getLastColumn() + 1;
    players.getRange(1, pStart, 1, PLAYER_HEADERS.length - pStart + 1)
      .setValues([PLAYER_HEADERS.slice(pStart - 1)]).setFontWeight('bold');
  }
  var matches = ss.getSheetByName(MATCH_SHEET) || ss.insertSheet(MATCH_SHEET);
  if (matches.getLastRow() === 0) {
    matches.appendRow(MATCH_HEADERS);
    matches.getRange(1, 1, 1, MATCH_HEADERS.length).setFontWeight('bold');
    matches.setFrozenRows(1);
  } else if (matches.getLastColumn() < MATCH_HEADERS.length) {
    // 舊版工作表升級：補上新欄位標題
    var start = matches.getLastColumn() + 1;
    matches.getRange(1, start, 1, MATCH_HEADERS.length - start + 1)
      .setValues([MATCH_HEADERS.slice(start - 1)]).setFontWeight('bold');
  }
  return { players: players, matches: matches };
}

/* ---------- 多比賽 ---------- */

var DEFAULT_COMPETITION = { id: 'c1', name: '第一屆比賽' };

function getCompetitions_() {
  var raw = PropertiesService.getScriptProperties().getProperty('competitions');
  if (!raw) return [DEFAULT_COMPETITION];
  try {
    var list = JSON.parse(raw);
    return list && list.length ? list : [DEFAULT_COMPETITION];
  } catch (e) { return [DEFAULT_COMPETITION]; }
}

function resolveComp_(compId) {
  var list = getCompetitions_();
  for (var i = 0; i < list.length; i++) {
    if (list[i].id === compId) return compId;
  }
  return list[0].id;
}

function createCompetition(name) {
  name = String(name || '').trim();
  if (!name) throw new Error('請輸入新比賽名稱');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var list = getCompetitions_();
    for (var i = 0; i < list.length; i++) {
      if (list[i].name === name) throw new Error('已經有「' + name + '」這個比賽了，請換一個名稱');
    }
    var id = 'c' + Date.now().toString(36);
    list.push({ id: id, name: name });
    PropertiesService.getScriptProperties().setProperty('competitions', JSON.stringify(list));
    return getData(id);
  } finally { lock.releaseLock(); }
}

function renameCompetition(compId, name) {
  name = String(name || '').trim();
  if (!name) throw new Error('請輸入比賽名稱');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var list = getCompetitions_();
    for (var i = 0; i < list.length; i++) {
      if (list[i].id !== compId && list[i].name === name) {
        throw new Error('已經有「' + name + '」這個比賽了，請換一個名稱');
      }
    }
    var found = false;
    list.forEach(function (c) { if (c.id === compId) { c.name = name; found = true; } });
    if (!found) throw new Error('找不到這個比賽');
    PropertiesService.getScriptProperties().setProperty('competitions', JSON.stringify(list));
    return getData(compId);
  } finally { lock.releaseLock(); }
}

/** 刪除比賽：只允許刪除沒有選手、沒有紀錄的空比賽，避免誤刪紀錄 */
function deleteCompetition(compId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var list = getCompetitions_();
    if (list.length <= 1) throw new Error('只剩一個比賽，不能刪除');
    var target = null;
    list.forEach(function (c) { if (c.id === compId) target = c; });
    if (!target) throw new Error('找不到這個比賽');
    var players = readPlayers_(compId);
    var matches = readMatches_(compId);
    if (players.length || matches.length) {
      throw new Error('「' + target.name + '」裡有 ' + players.length + ' 位選手、' + matches.length +
        ' 場紀錄，為避免誤刪不能直接刪除比賽');
    }
    list = list.filter(function (c) { return c.id !== compId; });
    PropertiesService.getScriptProperties().setProperty('competitions', JSON.stringify(list));
    return getData(list[0].id);
  } finally { lock.releaseLock(); }
}

/* ---------- 積分設定 ---------- */

function getSettings_() {
  var raw = PropertiesService.getScriptProperties().getProperty('pointsSettings');
  if (!raw) return DEFAULT_SETTINGS;
  try {
    var s = JSON.parse(raw);
    return {
      win20: Number(s.win20), loss20: Number(s.loss20),
      win21: Number(s.win21), loss21: Number(s.loss21)
    };
  } catch (e) {
    return DEFAULT_SETTINGS;
  }
}

function saveSettings(settings, compId) {
  var s = {
    win20: Number(settings.win20), loss20: Number(settings.loss20),
    win21: Number(settings.win21), loss21: Number(settings.loss21)
  };
  for (var k in s) {
    if (!isFinite(s[k]) || s[k] < 0) throw new Error('積分請輸入 0 或正數');
  }
  PropertiesService.getScriptProperties().setProperty('pointsSettings', JSON.stringify(s));
  return getData(compId);
}

/* ---------- 讀取資料 ---------- */

function readPlayers_(compId) {
  compId = resolveComp_(compId);
  var sheet = ensureSheets_().players;
  var values = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < values.length; i++) {
    var rowComp = String(values[i][3] || '').trim() || DEFAULT_COMPETITION.id;
    if (rowComp !== compId) continue;
    var number = String(values[i][0]).trim();
    var name = String(values[i][1]).trim();
    if (number && name) result.push({ number: number, name: name,
      counted: !(values[i][4] === false || String(values[i][4]).trim().toUpperCase() === 'FALSE' || String(values[i][4]).trim() === '否') });
  }
  result.sort(function (a, b) {
    return a.number.localeCompare(b.number, 'zh-Hant', { numeric: true });
  });
  return result;
}

function readMatches_(compId) {
  compId = resolveComp_(compId);
  var sheet = ensureSheets_().matches;
  var values = sheet.getDataRange().getValues();
  var result = [];
  var fallbackSeq = 0;
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    if (!row[0]) continue;
    var rowComp = String(row[15] || '').trim() || DEFAULT_COMPETITION.id;
    if (rowComp !== compId) continue;
    var aSets = row[11] === '' || row[11] == null ? null : Number(row[11]);
    var bSets = row[12] === '' || row[12] == null ? null : Number(row[12]);
    if (aSets === null || bSets === null) {
      // 舊版紀錄沒有局數：用勝者推估為 2:0 / 0:2，平手推估 1:1
      if (String(row[8]) === String(row[2])) { aSets = 2; bSets = 0; }
      else if (String(row[8]) === String(row[4])) { aSets = 0; bSets = 2; }
      else { aSets = 1; bSets = 1; }
    }
    fallbackSeq++;
    var seq = row[14] === '' || row[14] == null ? fallbackSeq : Number(row[14]);
    result.push({
      id: String(row[0]),
      seq: seq,
      time: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
      aNumber: String(row[2]),
      aName: String(row[3]),
      bNumber: String(row[4]),
      bName: String(row[5]),
      aScore: Number(row[6]) || 0,
      bScore: Number(row[7]) || 0,
      winnerNumber: String(row[8] || ''),
      winnerName: String(row[9] || ''),
      note: String(row[10] || ''),
      aSets: aSets,
      bSets: bSets,
      gamesText: String(row[13] || ''),
      counted: !(row[16] === false || String(row[16]).trim().toUpperCase() === 'FALSE' || String(row[16]).trim() === '否')
    });
  }
  result.reverse(); // 最新在最上面
  return result;
}

/** 網頁載入時一次拿全部資料 */
function getData(compId, role) {
  var comps = getCompetitions_();
  if (role === 'viewer') compId = comps[comps.length - 1].id; // 查閱者只能看最新比賽
  compId = resolveComp_(compId);
  return {
    competitions: role === 'viewer' ? [comps[comps.length - 1]] : comps, // 查閱者只拿到最新比賽，不送其他屆名稱
    currentCompetition: compId,
    players: readPlayers_(compId),
    matches: readMatches_(compId),
    settings: getSettings_()
  };
}

/* ---------- 選手 ---------- */

function addPlayer(number, name, compId) {
  compId = resolveComp_(compId);
  number = String(number || '').trim();
  name = String(name || '').trim();
  if (!number) throw new Error('請輸入選手號碼');
  if (!name) throw new Error('請輸入選手姓名');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var players = readPlayers_(compId);
    for (var i = 0; i < players.length; i++) {
      if (players[i].number === number) throw new Error('號碼 ' + number + ' 已經存在（' + players[i].name + '）');
    }
    ensureSheets_().players.appendRow([number, name, new Date(), compId]);
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}

/** 批次新增選手：list = [{number, name}]，number 可留空自動編號；任一筆有問題整批不加入 */
function addPlayers(list, compId) {
  compId = resolveComp_(compId);
  if (!list || !list.length) throw new Error('請先貼上選手名單，一行一位');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var players = readPlayers_(compId);
    var existing = {};
    var maxNum = 0;
    players.forEach(function (p) {
      existing[p.number] = true;
      var n = Number(p.number);
      if (isFinite(n)) maxNum = Math.max(maxNum, n);
    });
    // 先保留名單裡明寫的號碼，自動編號時跳過，避免撞號整批失敗
    list.forEach(function (item) {
      var n = String((item && item.number) || '').trim();
      if (n) {
        if (existing[n]) throw new Error('號碼 ' + n + ' 已經存在，請檢查名單');
        existing[n] = true;
      }
    });
    var prepared = list.map(function (item) {
      var number = String((item && item.number) || '').trim();
      var name = String((item && item.name) || '').trim();
      if (!name) throw new Error('有選手缺少姓名，請檢查名單');
      if (!number) {
        do { number = String(++maxNum); } while (existing[number]);
        existing[number] = true;
      }
      return [number, name, new Date(), compId];
    });
    var sheet = ensureSheets_().players;
    sheet.getRange(sheet.getLastRow() + 1, 1, prepared.length, 4).setValues(prepared);
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}

/** 刪除選手（已有比賽紀錄的選手不允許刪除，避免戰績對不起來） */
function deletePlayer(number, compId) {
  compId = resolveComp_(compId);
  number = String(number || '').trim();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var matches = readMatches_(compId);
    for (var i = 0; i < matches.length; i++) {
      if (matches[i].aNumber === number || matches[i].bNumber === number) {
        throw new Error('這位選手已有比賽紀錄，不能刪除。若要更正，請先刪除他的比賽紀錄。');
      }
    }
    var sheet = ensureSheets_().players;
    var values = sheet.getDataRange().getValues();
    for (var r = values.length - 1; r >= 1; r--) {
      var rowComp = String(values[r][3] || '').trim() || DEFAULT_COMPETITION.id;
      if (String(values[r][0]).trim() === number && rowComp === compId) sheet.deleteRow(r + 1);
    }
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}

/** 更正選手姓名：名單與比賽紀錄裡的姓名一起更新 */
function renamePlayer(number, newName, compId) {
  compId = resolveComp_(compId);
  number = String(number || '').trim();
  newName = String(newName || '').trim();
  if (!number) throw new Error('請輸入選手號碼');
  if (!newName) throw new Error('姓名不能空白');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var pValues = sheets.players.getDataRange().getValues();
    var found = false;
    for (var r = 1; r < pValues.length; r++) {
      var rowComp = String(pValues[r][3] || '').trim() || DEFAULT_COMPETITION.id;
      if (String(pValues[r][0]).trim() === number && rowComp === compId) {
        sheets.players.getRange(r + 1, 2).setValue(newName);
        found = true;
      }
    }
    if (!found) throw new Error('找不到選手號碼 ' + number);
    var mValues = sheets.matches.getDataRange().getValues();
    for (var i = 1; i < mValues.length; i++) {
      var mComp = String(mValues[i][15] || '').trim() || DEFAULT_COMPETITION.id;
      if (mComp !== compId) continue;
      if (String(mValues[i][2]).trim() === number) sheets.matches.getRange(i + 1, 4).setValue(newName);
      if (String(mValues[i][4]).trim() === number) sheets.matches.getRange(i + 1, 6).setValue(newName);
      if (String(mValues[i][8]).trim() === number) sheets.matches.getRange(i + 1, 10).setValue(newName);
    }
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 比賽（三戰兩勝） ---------- */

/**
 * 驗證並整理一場三戰兩勝的結果。
 * result 兩種格式擇一：
 *   { mode: 'games', games: [[21,18],[19,21],[21,15]] }  逐局比分（2 或 3 局）
 *   { mode: 'sets', aSets: 2, bSets: 1 }                  只填局數
 * 回傳 { aSets, bSets, aScore, bScore, gamesText }
 */
function parseResult_(result) {
  if (!result) throw new Error('請填寫比賽結果');

  if (result.mode === 'sets') {
    var a = Number(result.aSets), b = Number(result.bSets);
    var valid = (a === 2 && (b === 0 || b === 1)) || (b === 2 && (a === 0 || a === 1));
    if (!valid) throw new Error('三戰兩勝的局數只能是 2:0、2:1、1:2 或 0:2');
    return { aSets: a, bSets: b, aScore: 0, bScore: 0, gamesText: '' };
  }

  var games = result.games || [];
  if (games.length < 2 || games.length > 3) throw new Error('請填第 1、2 局比分；打到 1:1 才需要第 3 局');

  var aSets = 0, bSets = 0, aScore = 0, bScore = 0, texts = [];
  for (var i = 0; i < games.length; i++) {
    var ga = Number(games[i][0]), gb = Number(games[i][1]);
    if (!isFinite(ga) || !isFinite(gb) || ga < 0 || gb < 0) throw new Error('第 ' + (i + 1) + ' 局比分請輸入 0 或正整數');
    ga = Math.round(ga); gb = Math.round(gb);
    if (ga === gb) throw new Error('第 ' + (i + 1) + ' 局不能平手，請確認比分');
    if (ga > gb) aSets++; else bSets++;
    aScore += ga; bScore += gb;
    texts.push(ga + ':' + gb);
    if (i === 1 && aSets !== bSets && games.length === 3) {
      throw new Error('前兩局已分出勝負（2:0），不需要第 3 局');
    }
  }
  if (aSets === 1 && bSets === 1) throw new Error('目前 1:1，請填第 3 局比分');
  if (aSets !== 2 && bSets !== 2) throw new Error('三戰兩勝必須有一方先贏 2 局');
  return { aSets: aSets, bSets: bSets, aScore: aScore, bScore: bScore, gamesText: texts.join(', ') };
}

function addMatch(aNumber, bNumber, result, note, seq, compId) {
  compId = resolveComp_(compId);
  aNumber = String(aNumber || '').trim();
  bNumber = String(bNumber || '').trim();
  note = String(note || '').trim();
  if (!aNumber || !bNumber) throw new Error('請選擇兩位選手');
  if (aNumber === bNumber) throw new Error('兩位選手不能是同一人');
  var parsed = parseResult_(result);

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var players = readPlayers_(compId);
    var byNumber = {};
    players.forEach(function (p) { byNumber[p.number] = p; });
    if (!byNumber[aNumber]) throw new Error('找不到選手號碼 ' + aNumber);
    if (!byNumber[bNumber]) throw new Error('找不到選手號碼 ' + bNumber);

    var aWon = parsed.aSets > parsed.bSets;
    var winnerNumber = aWon ? aNumber : bNumber;
    var winnerName = aWon ? byNumber[aNumber].name : byNumber[bNumber].name;

    var existing = readMatches_(compId);
    var seqNum;
    if (seq === '' || seq == null) {
      seqNum = existing.reduce(function (mx, m) { return Math.max(mx, Number(m.seq) || 0); }, 0) + 1;
    } else {
      seqNum = Number(seq);
      if (!isFinite(seqNum) || seqNum < 1 || Math.round(seqNum) !== seqNum) {
        throw new Error('場次序號請輸入正整數，或留空自動編號');
      }
      for (var j = 0; j < existing.length; j++) {
        if (Number(existing[j].seq) === seqNum) {
          throw new Error('場次序號 ' + seqNum + ' 已經存在，請換一個序號或留空自動編號');
        }
      }
    }

    var id = Utilities.getUuid().slice(0, 8);
    ensureSheets_().matches.appendRow([
      id, new Date(),
      aNumber, byNumber[aNumber].name,
      bNumber, byNumber[bNumber].name,
      parsed.aScore, parsed.bScore,
      winnerNumber, winnerName,
      note, parsed.aSets, parsed.bSets, parsed.gamesText, seqNum, compId
    ]);
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}

/** 批次記錄比賽：list = [{a, b, result, note}]，序號自動接續；任一筆有問題整批不加入 */
function addMatches(list, compId) {
  compId = resolveComp_(compId);
  if (!list || !list.length) throw new Error('請先貼上比賽結果，一行一場');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var players = readPlayers_(compId);
    var byNumber = {};
    players.forEach(function (pl) { byNumber[pl.number] = pl; });
    var prepared = list.map(function (item, idx) {
      var aNumber = String((item && item.a) || '').trim();
      var bNumber = String((item && item.b) || '').trim();
      if (!byNumber[aNumber]) throw new Error('第 ' + (idx + 1) + ' 場找不到選手號碼 ' + aNumber);
      if (!byNumber[bNumber]) throw new Error('第 ' + (idx + 1) + ' 場找不到選手號碼 ' + bNumber);
      if (aNumber === bNumber) throw new Error('第 ' + (idx + 1) + ' 場兩位選手不能是同一人');
      var parsed;
      try { parsed = parseResult_(item.result); }
      catch (e) { throw new Error('第 ' + (idx + 1) + ' 場：' + e.message); }
      var aWon = parsed.aSets > parsed.bSets;
      return {
        aNumber: aNumber, bNumber: bNumber, parsed: parsed,
        winnerNumber: aWon ? aNumber : bNumber,
        winnerName: aWon ? byNumber[aNumber].name : byNumber[bNumber].name,
        note: String((item && item.note) || '').trim()
      };
    });
    var existing = readMatches_(compId);
    var nextSeq = existing.reduce(function (mx, m) { return Math.max(mx, Number(m.seq) || 0); }, 0) + 1;
    var now = new Date();
    var rows = prepared.map(function (r) {
      return [
        Utilities.getUuid().slice(0, 8), now,
        r.aNumber, byNumber[r.aNumber].name,
        r.bNumber, byNumber[r.bNumber].name,
        r.parsed.aScore, r.parsed.bScore,
        r.winnerNumber, r.winnerName,
        r.note, r.parsed.aSets, r.parsed.bSets, r.parsed.gamesText, nextSeq++, compId
      ];
    });
    var sheet = ensureSheets_().matches;
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}

/** 刪除一場比賽（填錯時用） */
function setPlayerCounted(number, counted, compId) {
  compId = resolveComp_(compId);
  number = String(number || '').trim();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = ensureSheets_().players;
    var values = sheet.getDataRange().getValues();
    for (var r = values.length - 1; r >= 1; r--) {
      var rowComp = String(values[r][3] || '').trim() || DEFAULT_COMPETITION.id;
      if (rowComp === compId && String(values[r][0]).trim() === number) {
        sheet.getRange(r + 1, 5).setValue(counted ? '是' : '否');
      }
    }
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}

function setMatchCounted(id, counted, compId) {
  compId = resolveComp_(compId);
  id = String(id || '').trim();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = ensureSheets_().matches;
    var values = sheet.getDataRange().getValues();
    for (var r = values.length - 1; r >= 1; r--) {
      if (String(values[r][0]) === id) sheet.getRange(r + 1, 17).setValue(counted ? '是' : '否');
    }
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}

function deleteMatch(id, compId) {
  compId = resolveComp_(compId);
  id = String(id || '').trim();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = ensureSheets_().matches;
    var values = sheet.getDataRange().getValues();
    for (var r = values.length - 1; r >= 1; r--) {
      if (String(values[r][0]) === id) sheet.deleteRow(r + 1);
    }
    return getData(compId);
  } finally {
    lock.releaseLock();
  }
}
