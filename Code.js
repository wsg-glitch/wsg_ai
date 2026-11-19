function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("🎛️ Claude ID 관제 프로그램")
    .addItem("🖥️ 관제 프로그램 열기 (팝업 창)", "openControlDialog")
    .addItem("🪟 독립 창으로 열기 (이동·크기 조절 가능)", "openStandaloneWindow")
    .addItem("📑 우측 사이드바로 열기", "openControlSidebar")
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
  // 여러 구글 계정으로 로그인한 경우, 새 창이 엉뚱한 계정으로 열리면
  // "현재 파일을 열 수 없습니다"가 나옵니다. authuser 번호로 계정을 지정해 엽니다.
  var isDev = /\/dev(\?|$)/.test(url);
  function btn(n, label) {
    var u = url + (url.indexOf("?") === -1 ? "?" : "&") + "authuser=" + n;
    return '<a href="' + u + '" target="_blank" ' +
      'onclick="window.open(this.href,\'claude_id_panel\',\'width=1100,height=760,resizable=yes,scrollbars=yes\');return false;" ' +
      'style="display:inline-block;margin:0 6px 6px 0;padding:8px 14px;background:#3b82f6;color:#fff;border-radius:7px;text-decoration:none;font-weight:700">' + label + '</a>';
  }
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;font-size:13px;line-height:1.6">' +
    '<p>이동·크기 조절이 되는 독립 창으로 열립니다.<br>' +
    '이 시트를 연 구글 계정의 번호를 누르세요. (모르면 1부터 차례로)</p>' +
    '<p>' + btn(0, "계정 1") + btn(1, "계정 2") + btn(2, "계정 3") + '</p>' +
    (isDev ? '<p style="color:#b45309">⚠ 아직 테스트 주소(/dev)입니다. 배포 &gt; 새 배포 &gt; 웹 앱으로 배포하세요.</p>' : '') +
    '</div>'
  ).setWidth(380).setHeight(isDev ? 230 : 190);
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
function parseRecent_(txt) {
  var out = [];
  String(txt || "").split("\n").forEach(function (ln) {
    var i = ln.indexOf(" | ");
    if (i > 0) out.push({ time: ln.slice(0, i), title: ln.slice(i + 3) });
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

function addService(name) {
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
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/* ───────── 데이터 조회 ───────── */

function getDashboardData() {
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
        recent: parseRecent_(display[i][15])   // P열(16): 최근 대화 최대 5개 [{time,title}]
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

/* ───────── 신규 ID / 작업 ───────── */

function addNewAccount(payload) {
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

    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/* ───────── 상태 변경 (가볍게 {ok:true} 만 반환) ───────── */

// 대기 설정 / 작업 변경 등 상세 변경
function updateAccountStatus(payload) {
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
      history.appendRow([changeDate, changeTime, histId_(id, service), lastTitle, oldStatus, newStatus, withBrowser_(note, chatBrowserOf_(sheet, foundRow))]);
    }

    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// 사용 가능 ↔ 사용 중 토글(이력 없음), 대기 해제(이력 기록)
// 대기가 풀린 시각은 5·6열(재사용 예정일/시간)에 그대로 남겨 두고 정렬에 사용합니다.
function updateStatusSimple(payload) {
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
        histId_(id, service), lastTitle, oldStatus, newStatus, withBrowser_(note, chatBrowserOf_(sheet, rowNum))
      ]);
    }

    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}