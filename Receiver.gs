/**
 * Claude ID 관제 - "최근 대화" 수신 전용 스크립트
 * ※ 기존 관제 프로그램(Code.gs)과는 별개의 Apps Script 프로젝트에 붙여 넣으세요.
 *   이 스크립트는 시트의 '최근 대화 시각(B열)'과 '제목(C열)', '브라우저(O열)',
 *   '최근 대화 목록(P열, 최대 5개)'만 쓸 수 있고, 다른 데이터는 바꾸지 않습니다.
 *   (B·C열 = 가장 최근 1개, P열 = 최신순 최대 5개 / 한 줄에 "시각 | 제목")
 *
 * 서비스: Claude → "통합현황" 시트, Gemini → "통합현황_Gemini" 시트 (확장이 service 값을 보냄)
 * 행 찾는 방법 (확장이 보낸 "로그인 계정 이름"을 기준으로 — Gemini는 이름·메일 등 후보 여러 개)
 *   1) A열(Claude ID)이 계정 이름과 같은 행
 *   2) 없으면 N열('표시이름', 선택 입력)이 계정 이름과 같은 행
 *   3) 계정 이름을 못 읽었을 때만(비어 있을 때만), 확장에 수동으로 넣은 카드 ID와 A열이 같은 행
 *      (계정 이름을 읽었는데 시트에 없으면 수동 ID로 대신하지 않고 실패 처리 → 엉뚱한 행 기록 방지)
 */

// ▼ 둘 다 직접 채워 주세요
var SHEET_ID = "1zdMdDU2WZ3FuXYxyvhxgdYAzpa7uBtP3g_easFl8l_Q";      // 시트 주소의 /d/ 와 /edit 사이 긴 글자
var SECRET   = "Kim!qaz2wsx3edc4rfv5tgb6yhn7ujm";    // config.js 의 key 와 똑같이

var SHEET_PREFIX = "통합현황_";
var CHAT_COL = 2;       // B열: 최근 대화 시각 (제목은 바로 옆 C열 = 3)
var ALIAS_COL = 14;     // N열: 'Claude 표시이름' (A열 이름과 다른 계정만 입력)
var BROWSER_COL = 15;   // O열: 확장이 설치된 브라우저 (Whale/Edge/Chrome)
var RECENT_COL = 16;    // P열: 최근 대화 목록 (최신순 최대 5개, 줄바꿈으로 구분)
var MAX_ITEMS = 5;

function findRow_(ids, aliases, accounts, id) {
  function norm(v) { return String(v || "").trim().toLowerCase(); }
  function inIds(v) {                      // A열: 같은 값 (대소문자 무시)
    for (var i = 0; i < ids.length; i++) { if (norm(ids[i]) === v) return i; }
    return -1;
  }
  function inAlias(v) {                    // N열: 쉼표·세미콜론·줄바꿈으로 여러 이름(이름, 메일 등)을 적어도 됨
    for (var i = 0; i < aliases.length; i++) {
      var parts = String(aliases[i] || "").split(/[,;\n]/);
      for (var k = 0; k < parts.length; k++) { if (norm(parts[k]) === v) return i; }
    }
    return -1;
  }
  if (accounts.length) {
    var i, k;
    for (k = 0; k < accounts.length; k++) { i = inIds(norm(accounts[k])); if (i !== -1) return i; }
    for (k = 0; k < accounts.length; k++) { i = inAlias(norm(accounts[k])); if (i !== -1) return i; }
    return -1;
  }
  return inIds(norm(id));
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var d = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (!d.key || d.key !== SECRET) return out_({ ok: false, error: "auth" });

    var account = String(d.account || "").trim();
    var accounts = [];                       // 계정 이름 후보 (확장이 이름·메일 등을 함께 보냄)
    (d.accounts && d.accounts.length ? d.accounts : [account]).forEach(function (x) {
      x = String(x || "").trim();
      if (x && accounts.indexOf(x) === -1) accounts.push(x);
    });
    var id = String(d.id || "").trim();
    var service = String(d.service || "").trim() || "Claude";
    var browser = String(d.browser || "").slice(0, 20);
    // 최근 대화 목록: items=[{title,lastChat}] (예전 형식 lastChat/title 한 쌍도 받음)
    var items = [];
    var src = (d.items && d.items.length) ? d.items : (d.lastChat ? [{ title: d.title, lastChat: d.lastChat }] : []);
    for (var q = 0; q < src.length && items.length < MAX_ITEMS; q++) {
      var t0 = String(src[q].lastChat || "").replace(/[\r\n]+/g, " ").slice(0, 40);
      var n0 = String(src[q].title || "").replace(/[\r\n]+/g, " ").slice(0, 200);
      if (t0) items.push({ time: t0, title: n0 });
    }
    if ((!accounts.length && !id) || !items.length) return out_({ ok: false, error: "bad request" });

    var ss = SpreadsheetApp.openById(SHEET_ID);
    var name = service === "Claude" ? "통합현황" : SHEET_PREFIX + service.replace(/[\[\]\*\?:\/\\]/g, "");
    var sh = ss.getSheetByName(name);
    if (!sh) return out_({ ok: false, error: "sheet not found" });

    var last = sh.getLastRow();
    if (last < 9) return out_({ ok: false, error: "no accounts" });
    var n = last - 8;
    var ids = sh.getRange(9, 1, n, 1).getDisplayValues().map(function (r) { return r[0]; });
    var aliases = [];
    if (sh.getMaxColumns() >= ALIAS_COL) {
      aliases = sh.getRange(9, ALIAS_COL, n, 1).getDisplayValues().map(function (r) { return r[0]; });
    }
    var idx = findRow_(ids, aliases, accounts, id);
    if (idx === -1) return out_({ ok: false, error: "account not found: " + (accounts.join(", ") || id) });

    var row = idx + 9;
    // 대화 화면에서 보낸 1건(merge)은 기존 목록 맨 앞에 끼워 넣고, 목록 화면에서 보낸 값은 통째로 교체
    if (d.merge) {
      if (sh.getMaxColumns() < RECENT_COL) sh.insertColumnsAfter(sh.getMaxColumns(), RECENT_COL - sh.getMaxColumns());
      var old = parseRecent_(sh.getRange(row, RECENT_COL).getDisplayValue());
      var seen = {}, merged = [];
      items.concat(old).forEach(function (x) {
        if (!seen[x.title] && merged.length < MAX_ITEMS) { seen[x.title] = 1; merged.push(x); }
      });
      items = merged;
    }
    sh.getRange(row, CHAT_COL, 1, 2).setNumberFormat("@").setValues([[items[0].time, items[0].title]]);
    if (sh.getMaxColumns() < RECENT_COL) sh.insertColumnsAfter(sh.getMaxColumns(), RECENT_COL - sh.getMaxColumns());
    sh.getRange(row, RECENT_COL).setNumberFormat("@").setValue(items.map(function (x) { return x.time + " | " + x.title; }).join("\n"));
    if (browser) {
      if (sh.getMaxColumns() < BROWSER_COL) sh.insertColumnsAfter(sh.getMaxColumns(), BROWSER_COL - sh.getMaxColumns());
      sh.getRange(row, BROWSER_COL).setNumberFormat("@").setValue(browser);
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// P열 텍스트("시각 | 제목" 줄 모음) → [{time,title}]
function parseRecent_(txt) {
  var out = [];
  String(txt || "").split("\n").forEach(function (ln) {
    var i = ln.indexOf(" | ");
    if (i > 0) out.push({ time: ln.slice(0, i), title: ln.slice(i + 3) });
  });
  return out;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}