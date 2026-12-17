function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("🎛️ Claude ID 관제 프로그램")
    .addItem("🖥️ 관제 프로그램 열기 (팝업 창)", "openControlDialog")
    .addItem("🪟 독립 창으로 열기 (이동·크기 조절 가능)", "openStandaloneWindow")
    .addItem("📑 우측 사이드바로 열기", "openControlSidebar")
    .addSeparator()
    .addItem("🔐 직원코드 시트 만들기", "menuSetupStaff")
    .addItem("🔐 새 코드 적용 (해시로 저장)", "menuApplyCodes")
    .addToUi();
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile("ControlPanel")
    .setTitle("CLAUDE ID 통합 운영 관제 프로그램")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function openControlDialog() {
  var html = HtmlService.createHtmlOutputFromFile("ControlPanel")
    .setWidth(1100)
    .setHeight(760);
  SpreadsheetApp.getUi().showModalDialog(html, "🎛️ CLAUDE ID 통합 운영 관제 프로그램");
}

// 웹앱 주소를 별도 브라우저 창으로 엽니다. 시트 팝업과 달리 이동·확대·축소·최대화가 됩니다.
// ▼ 배포 > 배포 관리에서 복사한 "웹 앱 URL"(…/exec 로 끝나는 주소)을 따옴표 안에 붙여넣으세요.
//   비워 두면 자동으로 찾지만, 자동으로 찾은 주소는 열리지 않는 경우가 있습니다.
var WEB_APP_URL = "https://script.google.com/macros/s/AKfycbxl35_ix-dUekmTZLlQ-0gZuMztBW9wtK9wkVfBcNsIhxHJbmJVzZzHcyyznSDJQam0vg/exec";

function openStandaloneWindow() {
  var url = WEB_APP_URL || ScriptApp.getService().getUrl();
  if (!url) {
    SpreadsheetApp.getUi().alert(
      "아직 웹 앱으로 배포되지 않았습니다.\n\n" +
      "Apps Script 편집기 > 배포 > 새 배포 > 유형: 웹 앱\n" +
      "(실행 사용자: 나 / 액세스: 나만)으로 배포한 뒤 다시 눌러 주세요."
    );
    return;
  }
  // 시트를 연 계정의 이메일로 authuser를 지정 → 계정 번호 고를 필요 없음
  var email = Session.getActiveUser().getEmail();
  var sep = url.indexOf("?") === -1 ? "?" : "&";
  var target = email ? url + sep + "authuser=" + encodeURIComponent(email) : url;

  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;font-size:13px;line-height:1.6">' +
    '<p id="msg">독립 창을 여는 중…</p>' +
    '<a id="go" href="#" style="display:none;padding:8px 14px;background:#3b82f6;color:#fff;' +
    'border-radius:7px;text-decoration:none;font-weight:700">독립 창 열기</a></div>' +
    '<script>' +
    'var U=' + JSON.stringify(target) + ';' +
    'function op(){return window.open(U,"claude_id_panel","width=1100,height=760,resizable=yes,scrollbars=yes");}' +
    'if(op()){google.script.host.close();}' +
    'else{document.getElementById("msg").textContent="팝업이 차단됐어요. 아래 버튼을 누르거나, 주소창의 팝업 차단 아이콘에서 항상 허용을 선택하세요.";' +
    'var a=document.getElementById("go");a.style.display="inline-block";' +
    'a.onclick=function(){op();google.script.host.close();return false;};}' +
    '</script>'
  ).setWidth(380).setHeight(160);
  SpreadsheetApp.getUi().showModalDialog(html, "독립 창으로 열기");
}

function openControlSidebar() {
  var html = HtmlService.createHtmlOutputFromFile("ControlPanel")
    .setTitle("CLAUDE ID 관제 패널");
  SpreadsheetApp.getUi().showSidebar(html);
}

/* ───────── 공통 유틸 ───────── */

function pad2_(n) {
  n = String(n);
  return n.length < 2 ? "0" + n : n;
}

// 날짜 셀 → "yyyy-MM-dd" (셀 표시 형식이 "2026. 11. 12" 같아도 안전하게 변환)
function normDate_(rawValue, display, tz) {
  if (rawValue instanceof Date) {
    return Utilities.formatDate(rawValue, tz, "yyyy-MM-dd");
  }
  var m = String(display || "").match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  return m ? m[1] + "-" + pad2_(m[2]) + "-" + pad2_(m[3]) : "";
}

// 시간 셀 → "HH:mm" (오전/오후, AM/PM 표기도 처리)
// 시간만 있는 셀은 Date 값으로 읽으면 1899년 시차 오류가 생기므로 표시값만 사용
function normTime_(display) {
  var s = String(display || "").trim();
  var m = s.match(/(\d{1,2}):(\d{2})/);
  if (!m) return "";
  var h = parseInt(m[1], 10);
  if (/오후|PM/i.test(s) && h < 12) h += 12;
  if (/오전|AM/i.test(s) && h === 12) h = 0;
  return pad2_(h) + ":" + m[2];
}

// 시트의 표준 시간대 설정과 상관없이 항상 한국 시간으로 기록·표시
var TZ = "Asia/Seoul";

var DEFAULT_SERVICES = ["Claude", "Gemini"];
var SHEET_PREFIX = "통합현황_";

// 서비스마다 시트 한 장씩 사용합니다.
//   Claude  → "통합현황" (기존 시트 그대로, 수식·서식 변경 없음)
//   그 외   → "통합현황_서비스명" (통합현황을 복사해 자동 생성)
function svcName_(v) {
  return String(v || "").trim() || "Claude";
}

function sheetNameFor_(service) {
  var n = svcName_(service);
  if (n === "Claude") return "통합현황";
  return SHEET_PREFIX + n.replace(/[\[\]\*\?:\/\\]/g, "");
}

function getServiceSheet_(ss, service, create) {
  var name = sheetNameFor_(service);
  var sh = ss.getSheetByName(name);
  if (sh || !create) return sh;
  var base = ss.getSheetByName("통합현황");
  if (!base) throw new Error("통합현황 시트가 없습니다.");
  sh = base.copyTo(ss);
  sh.setName(name);
  var last = sh.getLastRow();
  if (last >= 9) sh.getRange(9, 1, last - 8, 8).clearContent();   // 입력 열(A~H)만 비움
  if (last >= 9 && sh.getMaxColumns() >= MEMO_COL + 1) sh.getRange(9, MEMO_COL, last - 8, 2).clearContent();   // 메모(L·M)도 비움
  return sh;
}

// 저장된 서비스 목록 + 이미 만들어진 "통합현황_○○" 시트의 서비스
function getServices_(ss) {
  var raw = PropertiesService.getScriptProperties().getProperty("SERVICES");
  var list = [];
  try { list = JSON.parse(raw || "[]"); } catch (e) { list = []; }
  if (!list.length) list = DEFAULT_SERVICES.slice();
  if (list.indexOf("Claude") === -1) list.unshift("Claude");
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var nm = sheets[i].getName();
    if (nm.indexOf(SHEET_PREFIX) === 0) {
      var svc = nm.substring(SHEET_PREFIX.length);
      if (svc && list.indexOf(svc) === -1) list.push(svc);
    }
  }
  return list;
}

// 작업이력의 ID 칸: Claude는 예전처럼 ID만, 그 외 서비스는 "서비스 / ID"
function histId_(id, service) {
  return service && service !== "Claude" ? service + " / " + id : id;
}

// 대화한 브라우저(O열=15)는 크롬 확장이 기록. 읽으려면 열이 15개 이상 있어야 함
var CHAT_BROWSER_COL = 15;
// 최근 대화 목록(최신순 최대 5개)은 P열(16): 한 줄에 "시각 | 제목" — 크롬 확장이 자동 기록
var RECENT_COL = 16;
// 메모(계정별 여러 개)는 사용하지 않던 L열에 저장 (N열은 Receiver가 '표시이름'으로 쓰므로 비워 둠)
//   한 줄 = 메모 1개: "☐ | 내용 | 예정일시(선택) | 등록일시 | 완료일시"  (☑ = 비활성/완료)
var MEMO_COL = 12;                       // L열(12)
var MEMO_HEADER = "메모";
var MEMO_HEADER_OLD = "진행 예정 메모";   // 이전 버전 머리글 (인식만 함)
var MEMO_ARCHIVE = "메모처리내역";        // 정리된 메모 보관 시트
var MEMO_MAX = 10, MEMO_LEN = 120;
// L8 머리글이 우리 것일 때만 L열을 읽고 씀 (다른 용도로 쓰던 열을 건드리지 않기 위해)
function memoHeaderOk_(sh) {
  if (sh.getMaxColumns() < MEMO_COL) return false;
  var h = String(sh.getRange(8, MEMO_COL).getDisplayValue() || "").trim();
  return h === MEMO_HEADER || h === MEMO_HEADER_OLD;
}
function parseRecent_(txt) {
  var out = [];
  // 줄바꿈 종류(\n, \r\n, 세로탭, 줄구분 문자)가 달라도 읽도록 처리
  String(txt || "").split(/\r\n|\n|\r|\u000b|\u2028|\u2029/).forEach(function (ln) {
    var i = ln.indexOf("|");
    if (i > 0) {
      var tm = ln.slice(0, i).trim(), ti = ln.slice(i + 1).trim();
      if (tm && ti) out.push({ time: tm, title: ti });
    }
  });
  return out.slice(0, 5);
}
function ensureCols_(sh, n) {
  var m = sh.getMaxColumns();
  if (m < n) sh.insertColumnsAfter(m, n - m);
}

// 해당 행의 "실제 사용 브라우저"(O열) — 작업이력 비고에 붙임
function chatBrowserOf_(sh, row) {
  if (sh.getMaxColumns() < CHAT_BROWSER_COL) return "";
  return String(sh.getRange(row, CHAT_BROWSER_COL).getDisplayValue() || "").trim();
}
function withBrowser_(note, br) { return br ? note + " · " + br : note; }

function findAccountRow_(sheet, id) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 9) return -1;
  var ids = sheet.getRange(9, 1, lastRow - 8, 1).getDisplayValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === id) return i + 9;
  }
  return -1;
}

function addService(name, token) {
  requireAuth_(token, "admin");
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var n = String(name || "").trim();
    if (!n) throw new Error("서비스 이름을 입력해 주세요.");
    if (n.length > 20) throw new Error("서비스 이름은 20자 이내로 입력해 주세요.");
    var list = getServices_(ss);
    for (var i = 0; i < list.length; i++) {
      if (list[i].toLowerCase() === n.toLowerCase()) throw new Error("이미 등록된 서비스입니다.");
    }
    getServiceSheet_(ss, n, true);          // 시트를 먼저 만들고
    list.push(n);
    PropertiesService.getScriptProperties().setProperty("SERVICES", JSON.stringify(list));
    return dashboardData_();
  } finally {
    lock.releaseLock();
  }
}

/* ───────── 데이터 조회 ───────── */

function getDashboardData(token) {
  requireAuth_(token, "staff");
  return dashboardData_();
}

function dashboardData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var historySheet = ss.getSheetByName("작업이력");
  var timezone = TZ;

  var services = getServices_(ss);
  var accounts = [];
  for (var s = 0; s < services.length; s++) {
    var svc = services[s];
    var sh = getServiceSheet_(ss, svc, false);
    if (!sh) continue;                        // 아직 계정이 없는 서비스
    var lastRow = sh.getLastRow();
    if (lastRow < 9) continue;
    ensureCols_(sh, RECENT_COL);
    var memoOn = memoHeaderOk_(sh);          // L8 머리글이 우리 것일 때만 메모를 읽음
    var range = sh.getRange(9, 1, lastRow - 8, RECENT_COL);
    var values = range.getValues();
    var display = range.getDisplayValues();
    for (var i = 0; i < values.length; i++) {
      var id = String(display[i][0]).trim();
      if (!id) continue;
      accounts.push({
        row: i + 9,
        id: id,
        service: svc,
        status: display[i][3] || "사용 가능",
        resumeDate: normDate_(values[i][4], display[i][4], timezone),
        resumeTime: normTime_(display[i][5]),
        lastChecked: display[i][6] || "",
        note: display[i][7] || "",
        lastUsed: display[i][10] || "",        // K열(11): 최종사용 일시(사용 버튼을 누른 시각)
        lastChat: display[i][1] || "",         // B열(2): 최근 대화 시각 (크롬 확장이 자동 기록)
        lastTitle: display[i][2] || "",        // C열(3): 최근 대화 제목 (카드의 작업명 자리에 표시)
        chatBrowser: display[i][14] || "",     // O열(15): 실제 대화한 브라우저 (크롬 확장이 기록)
        recent: parseRecent_(display[i][15]),  // P열(16): 최근 대화 최대 5개 [{time,title}]
        memos: memoOn ? parseMemos_(display[i][11]) : []   // L열(12): 메모 [{done,text,at,created,doneAt}]
      });
    }
  }

  var logs = [];
  if (historySheet) {
    var lastHistRow = historySheet.getLastRow();
    if (lastHistRow >= 5) {
      var startRow = Math.max(5, lastHistRow - 14);
      var hVals = historySheet.getRange(startRow, 1, lastHistRow - startRow + 1, 7).getDisplayValues();
      for (var k = hVals.length - 1; k >= 0; k--) {
        logs.push({
          date: hVals[k][0],
          time: hVals[k][1],
          id: hVals[k][2],
          task: hVals[k][3],
          oldStatus: hVals[k][4],
          newStatus: hVals[k][5],
          note: hVals[k][6]
        });
      }
    }
  }

  return { accounts: accounts, logs: logs, services: services };
}

/* ───────── 메모 (계정별 여러 개 · 체크하면 비활성 · 정리하면 "메모처리내역" 시트로 보관) ───────── */

function splitLines_(t) { return String(t || "").split(/\r\n|\n|\r|\u000b|\u2028|\u2029/); }

// L열 텍스트 → [{done,text,at,created,doneAt}]  (예전처럼 그냥 적어 둔 글도 메모 1개로 읽음)
function parseMemos_(txt) {
  var out = [];
  splitLines_(txt).forEach(function (ln) {
    ln = ln.trim();
    if (!ln) return;
    var parts = ln.split("|").map(function (x) { return x.trim(); });
    var done = false, k = 0;
    if (parts[0] === "☐" || parts[0] === "☑") { done = parts[0] === "☑"; k = 1; }
    var text = parts[k] || "";
    if (!text) return;
    out.push({ done: done, text: text, at: parts[k + 1] || "", created: parts[k + 2] || "", doneAt: parts[k + 3] || "" });
  });
  return out;
}

function formatMemos_(list) {
  return list.map(function (m) {
    var f = [m.done ? "☑" : "☐", m.text, m.at || "", m.created || "", m.doneAt || ""];
    while (f.length > 2 && !f[f.length - 1]) f.pop();       // 뒤쪽 빈 칸은 생략
    return f.join(" | ");
  }).join("\n");
}

// 메모 내용 정리: 줄바꿈 제거, 구분자(|)는 /로 바꿈, 최대 길이 제한
function cleanMemoText_(t) {
  return String(t || "").replace(/[\r\n]+/g, " ").replace(/\s*\|\s*/g, " / ").trim().slice(0, MEMO_LEN);
}

function nowStr_() { return Utilities.formatDate(new Date(), TZ, "yyyy.MM.dd HH:mm"); }

// "2026.11.20-08", "2026.11.20 08:30", "2026-11-20T08:00", "11.20-8", "2026.11.20-0830" 등을 "yyyy.MM.dd HH:mm"으로 변환
function parsePlanAt_(raw, tz, now) {
  var s = String(raw || "").trim();
  if (!s) return "";
  function p2(n) { return (n < 10 ? "0" : "") + n; }
  s = s.replace(/년|월/g, ".").replace(/일/g, " ").replace(/시/g, ":").replace(/분/g, " ").replace(/T/gi, " ").replace(/\s+/g, " ").trim();
  var dm = s.match(/^(?:(\d{4})\s*[.\-\/]\s*)?(\d{1,2})\s*[.\-\/]\s*(\d{1,2})(.*)$/);
  var msg = "예정 일시 형식을 확인해 주세요. 예) 2026.11.20-08 또는 2026.11.20 08:30";
  if (!dm) throw new Error(msg);
  var rest = String(dm[4] || "").replace(/^[\s\-]+/, "").trim();
  if (!rest) throw new Error("시간도 함께 입력해 주세요. 예) 2026.11.20-08");
  var h, mi, tm = rest.match(/^(\d{1,2})\s*(?::\s*(\d{1,2})?)?$/);
  if (tm) { h = +tm[1]; mi = tm[2] ? +tm[2] : 0; }
  else if ((tm = rest.match(/^(\d{3,4})$/))) {
    var dg = tm[1]; h = +dg.slice(0, dg.length - 2); mi = +dg.slice(-2);
  } else throw new Error(msg);
  var y = dm[1] ? +dm[1] : +Utilities.formatDate(now, tz, "yyyy");
  var mo = +dm[2], da = +dm[3];
  var d = new Date(y, mo - 1, da, h, mi, 0);
  if (h > 23 || mi > 59 || d.getFullYear() !== y || d.getMonth() !== mo - 1 || d.getDate() !== da) throw new Error("존재하지 않는 날짜/시간입니다: " + raw);
  return y + "." + p2(mo) + "." + p2(da) + " " + p2(h) + ":" + p2(mi);
}

// 정리/삭제된 메모를 보관하는 시트 (없으면 만들고, 사용자가 보던 시트는 그대로 유지)
function getMemoArchive_(ss) {
  var sh = ss.getSheetByName(MEMO_ARCHIVE);
  if (sh) return sh;
  var active = ss.getActiveSheet();
  sh = ss.insertSheet(MEMO_ARCHIVE);
  try { if (active) ss.setActiveSheet(active); } catch (x) {}
  var head = ["처리일시", "서비스", "ID", "메모", "예정 일시", "등록 일시", "구분"];
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold").setBackground("#e8eef8");
  sh.setFrozenRows(1);
  var w = [130, 80, 120, 420, 130, 130, 60];
  for (var i = 0; i < w.length; i++) sh.setColumnWidth(i + 1, w[i]);
  return sh;
}

function appendMemoArchive_(ss, rows) {
  if (!rows.length) return;
  var sh = getMemoArchive_(ss);
  var start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, 7).setNumberFormat("@").setValues(rows);
}

// L열을 처음 쓰는 경우 머리글을 만들고, 이미 다른 용도로 쓰는 열이면 막음
function ensureMemoHeader_(sheet) {
  var h = String(sheet.getRange(8, MEMO_COL).getDisplayValue() || "").trim();
  if (h === MEMO_HEADER) return;
  if (h === MEMO_HEADER_OLD) { sheet.getRange(8, MEMO_COL).setValue(MEMO_HEADER); return; }
  if (h) throw new Error("시트 L열(8행)에 다른 머리글이 있어 메모를 저장하지 않았어요. L열이 비어 있는지 확인해 주세요.");
  var last = sheet.getLastRow();
  if (last >= 9) {
    var used = sheet.getRange(9, MEMO_COL, last - 8, 1).getDisplayValues();
    for (var i = 0; i < used.length; i++) {
      if (String(used[i][0]).trim()) throw new Error("시트 L열에 이미 값이 있어 메모를 저장하지 않았어요. L열을 비워 주세요.");
    }
  }
  sheet.getRange(8, MEMO_COL).setValue(MEMO_HEADER);
  try { sheet.getRange(8, CHAT_BROWSER_COL).copyTo(sheet.getRange(8, MEMO_COL), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); } catch (x) {}
}

// 메모 작업 1건: add(추가) / edit(수정) / toggle(체크↔해제) / delete(삭제) / clean(완료된 메모 정리)
function memoOp(payload, token) {
  requireAuth_(token, "staff");
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var id = String(payload.id || "").trim();
    var service = svcName_(payload.service);
    var op = String(payload.op || "");
    if (!id) throw new Error("ID가 비어 있습니다.");
    var sheet = getServiceSheet_(ss, service, false);
    if (!sheet) throw new Error(service + " 시트를 찾을 수 없습니다.");
    var rowNum = findAccountRow_(sheet, id);
    if (rowNum === -1) throw new Error("해당 ID를 찾을 수 없습니다: " + service + " / " + id);

    ensureCols_(sheet, RECENT_COL);
    ensureMemoHeader_(sheet);
    var cell = sheet.getRange(rowNum, MEMO_COL);
    var list = parseMemos_(cell.getDisplayValue());
    var now = nowStr_();
    var archive = [];
    function arch(m, kind) { archive.push([m.doneAt || now, service, id, m.text, m.at || "", m.created || "", kind]); }

    if (op === "add") {
      var text = cleanMemoText_(payload.text);
      if (!text) throw new Error("메모 내용을 입력해 주세요.");
      if (list.length >= MEMO_MAX) throw new Error("메모는 계정당 최대 " + MEMO_MAX + "개까지예요. 완료한 메모를 정리해 주세요.");
      var at = parsePlanAt_(payload.at, TZ, new Date());      // 일시는 선택 (비우면 ""), 형식이 틀리면 오류
      list.push({ done: false, text: text, at: at, created: now, doneAt: "" });
    } else if (op === "edit") {
      var ei = +payload.idx, em = list[ei];
      if (!em || em.text !== String(payload.text || "")) throw new Error("다른 곳에서 메모가 바뀌었어요. 새로고침해 주세요.");
      var nt = cleanMemoText_(payload.newText);
      if (!nt) throw new Error("메모 내용을 입력해 주세요.");
      em.text = nt;
      em.at = parsePlanAt_(payload.at, TZ, new Date());       // 일시는 선택 (비우면 ""), 형식이 틀리면 오류
    } else if (op === "toggle" || op === "delete") {
      var idx = +payload.idx;
      var m = list[idx];
      if (!m || m.text !== String(payload.text || "")) throw new Error("다른 곳에서 메모가 바뀌었어요. 새로고침해 주세요.");
      if (op === "toggle") {
        m.done = !m.done;
        m.doneAt = m.done ? now : "";
      } else {
        arch(m, m.done ? "완료" : "삭제");
        list.splice(idx, 1);
      }
    } else if (op === "clean") {
      var keep = [];
      list.forEach(function (x) { if (x.done) arch(x, "완료"); else keep.push(x); });
      list = keep;
    } else {
      throw new Error("알 수 없는 작업입니다: " + op);
    }

    appendMemoArchive_(ss, archive);                         // 보관을 먼저 하고, 성공한 뒤에 카드(L열)에서 뺌
    cell.setNumberFormat("@").setValue(formatMemos_(list));
    return { ok: true, memos: list };
  } finally {
    lock.releaseLock();
  }
}

// 메모 처리내역 조회: 최근 순 최대 100건 (id = 화면 표시 이름으로 거르기, 비우면 전체)
function getMemoHistory(payload, token) {
  requireAuth_(token, "staff");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(MEMO_ARCHIVE);
  var filter = String((payload && payload.id) || "").trim();
  if (!sh || sh.getLastRow() < 2) return { rows: [], ids: [] };
  var last = sh.getLastRow();
  var start = Math.max(2, last - 499);
  var vals = sh.getRange(start, 1, last - start + 1, 7).getDisplayValues();
  var rows = [], ids = {};
  for (var i = vals.length - 1; i >= 0; i--) {
    var v = vals[i];
    var label = histId_(v[2], v[1]);
    ids[label] = 1;
    if (filter && label !== filter) continue;
    if (rows.length < 100) rows.push({ doneAt: v[0], id: label, text: v[3], at: v[4], created: v[5], kind: v[6] });
  }
  return { rows: rows, ids: Object.keys(ids).sort() };
}

/* ───────── 신규 ID / 작업 ───────── */

function addNewAccount(payload, token) {
  requireAuth_(token, "admin");
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var history = ss.getSheetByName("작업이력");
    var timezone = TZ;

    var id = String(payload.id || "").trim();
    var service = svcName_(payload.service);
    if (!id) throw new Error("계정 ID를 입력해 주세요.");

    var sheet = getServiceSheet_(ss, service, true);

    var lastRow = sheet.getLastRow();
    var targetRow = 9;
    if (lastRow >= 9) {
      var existing = sheet.getRange(9, 1, lastRow - 8, 1).getDisplayValues();
      for (var i = 0; i < existing.length; i++) {
        var cellId = String(existing[i][0]).trim();
        if (cellId === id) {
          throw new Error("'" + id + "' 계정은 " + service + "에 이미 등록되어 있습니다.");
        }
        if (cellId !== "") targetRow = i + 10;
      }
    }

    var now = new Date();
    var changeDate = Utilities.formatDate(now, timezone, "yyyy.MM.dd");
    var changeTime = Utilities.formatDate(now, timezone, "HH:mm:ss");
    var checkDateTime = Utilities.formatDate(now, timezone, "yyyy.MM.dd HH:mm:ss");

    var status = payload.status || "사용 가능";
    var resumeDate = status === "사용 대기" ? (payload.resumeDate || Utilities.formatDate(now, timezone, "yyyy-MM-dd")) : "";
    var resumeTime = status === "사용 대기" ? (payload.resumeTime || "") : "";
    var note = payload.note || "프로그램 신규 등록";

    sheet.getRange(targetRow, 1, 1, 8).setValues([[
      id, "", "", status, resumeDate, resumeTime, checkDateTime, note
    ]]);

    if (history) {
      history.appendRow([changeDate, changeTime, histId_(id, service), "", "최초 입력", status, note]);
    }

    return dashboardData_();
  } finally {
    lock.releaseLock();
  }
}

/* ───────── 상태 변경 (가볍게 {ok:true} 만 반환) ───────── */

// 대기 설정 / 작업 변경 등 상세 변경
function updateAccountStatus(payload, token) {
  var who = requireAuth_(token, "staff");
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var history = ss.getSheetByName("작업이력");
    var timezone = TZ;

    var id = String(payload.id || "").trim();
    var service = svcName_(payload.service);
    var sheet = getServiceSheet_(ss, service, false);
    if (!sheet) throw new Error(service + " 시트를 찾을 수 없습니다.");
    var foundRow = findAccountRow_(sheet, id);
    if (foundRow === -1) throw new Error("해당 ID를 찾을 수 없습니다: " + service + " / " + id);

    var oldStatus = String(sheet.getRange(foundRow, 4).getDisplayValue() || "");
    var lastTitle = String(sheet.getRange(foundRow, 3).getDisplayValue() || "");   // C열: 최근 대화 제목

    var now = new Date();
    var changeDate = Utilities.formatDate(now, timezone, "yyyy.MM.dd");
    var changeTime = Utilities.formatDate(now, timezone, "HH:mm:ss");
    var checkDateTime = Utilities.formatDate(now, timezone, "yyyy.MM.dd HH:mm:ss");

    var newStatus = payload.status || oldStatus;
    var resumeDate = "";
    var resumeTime = "";
    var note = payload.note || "";

    if (newStatus === "사용 대기") {
      resumeDate = payload.resumeDate || Utilities.formatDate(now, timezone, "yyyy-MM-dd");
      resumeTime = payload.resumeTime || "";
      if (!note) note = "재사용 예정: " + resumeDate + " " + resumeTime;
    } else if (newStatus === "사용 가능") {
      if (!note) note = "사용 가능 전환";
    } else {
      if (!note) note = "사용 중 전환";
    }

    sheet.getRange(foundRow, 4, 1, 5).setValues([[
      newStatus, resumeDate, resumeTime, checkDateTime, note
    ]]);

    if (history) {
      history.appendRow([changeDate, changeTime, histId_(id, service), lastTitle, oldStatus, newStatus, withWho_(withBrowser_(note, chatBrowserOf_(sheet, foundRow)), who)]);
    }

    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// 사용 가능 ↔ 사용 중 토글(이력 없음), 대기 해제(이력 기록)
// 대기가 풀린 시각은 5·6열(재사용 예정일/시간)에 그대로 남겨 두고 정렬에 사용합니다.
function updateStatusSimple(payload, token) {
  var who = requireAuth_(token, "staff");
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var history = ss.getSheetByName("작업이력");
    var timezone = TZ;

    var id = String(payload.id || "").trim();
    var service = svcName_(payload.service);
    var newStatus = payload.status;
    if (!id) throw new Error("ID가 비어 있습니다.");

    var sheet = getServiceSheet_(ss, service, false);
    if (!sheet) throw new Error(service + " 시트를 찾을 수 없습니다.");
    var rowNum = findAccountRow_(sheet, id);
    if (rowNum === -1) throw new Error("해당 ID를 찾을 수 없습니다: " + service + " / " + id);

    var oldStatus = String(sheet.getRange(rowNum, 4).getDisplayValue() || "");
    var lastTitle = String(sheet.getRange(rowNum, 3).getDisplayValue() || "");   // C열: 최근 대화 제목

    var now = new Date();
    var note = payload.note || (newStatus === "사용 중" ? "사용 시작" : "사용 가능 전환");

    sheet.getRange(rowNum, 4).setValue(newStatus);
    sheet.getRange(rowNum, 7).setValue(Utilities.formatDate(now, timezone, "yyyy.MM.dd HH:mm:ss"));
    sheet.getRange(rowNum, 8).setValue(note);

    // 사용 버튼을 누른 시각을 K열(11열, 최종사용 일시)에 기록
    if (newStatus === "사용 중") {
      sheet.getRange(rowNum, 11).setNumberFormat("@").setValue(Utilities.formatDate(now, timezone, "yyyy.MM.dd HH:mm:ss"));
    }

    // 대기를 직접 해제한 경우만 "풀린 시각"을 지금으로 기록 (자동 해제는 예정 시각 유지)
    if (oldStatus === "사용 대기" && newStatus !== "사용 대기" && payload.release === "manual") {
      sheet.getRange(rowNum, 5, 1, 2).setValues([[
        Utilities.formatDate(now, timezone, "yyyy-MM-dd"),
        Utilities.formatDate(now, timezone, "HH:mm")
      ]]);
    }

    // 상태가 바뀐 변경은 모두 이력에 기록 (사용/미사용 포함)
    if (history && oldStatus !== newStatus) {
      history.appendRow([
        Utilities.formatDate(now, timezone, "yyyy.MM.dd"),
        Utilities.formatDate(now, timezone, "HH:mm:ss"),
        histId_(id, service), lastTitle, oldStatus, newStatus, withWho_(withBrowser_(note, chatBrowserOf_(sheet, rowNum)), who)
      ]);
    }

    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}