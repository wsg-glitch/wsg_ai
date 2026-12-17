/** 확장 프로그램을 쓸 수 없는 사용자(Claude 데스크톱 앱 등)가 직접 남기는 대화 기록.
 *  payload = {id, service, title}. B·C·P·O열과 '대화이력' 시트에 로그인한 사람 이름으로 기록한다.
 *  B열이 갱신되므로 '사용 가능' 정렬(최근사용 기준)에도 그대로 반영된다. */
var NOTE_HIST = "대화이력";
var NOTE_HIST_HEAD = ["최초 기록", "대화 시각", "이름", "AI 툴", "계정 ID", "대화 제목", "프로젝트", "브라우저"];
var NOTE_BROWSER = "데스크톱 앱";

function noteChat(payload, token) {
  var who = requireAuth_(token, "staff");
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var id = String(payload.id || "").trim();
    var service = svcName_(payload.service);
    var title = String(payload.title || "").replace(/[\r\n|]+/g, " ").trim().slice(0, 100) || "(데스크톱 앱 사용)";
    if (!id) throw new Error("ID가 비어 있습니다.");

    var sheet = getServiceSheet_(ss, service, false);
    if (!sheet) throw new Error(service + " 시트를 찾을 수 없습니다.");
    var row = findAccountRow_(sheet, id);
    if (row === -1) throw new Error("해당 ID를 찾을 수 없습니다: " + service + " / " + id);

    ensureCols_(sheet, RECENT_COL);
    var now = nowStr_();                                   // yyyy.MM.dd HH:mm
    var old = parseRecent_(sheet.getRange(row, RECENT_COL).getDisplayValue());
    var list = [{ time: now, title: title }].concat(old).slice(0, 5);

    sheet.getRange(row, 2, 1, 2).setNumberFormat("@").setValues([[now, title]]);
    sheet.getRange(row, RECENT_COL).setNumberFormat("@")
      .setValue(list.map(function (x) { return x.time + " | " + x.title; }).join("\n"));
    sheet.getRange(row, CHAT_BROWSER_COL).setNumberFormat("@").setValue(NOTE_BROWSER);

    var h = ss.getSheetByName(NOTE_HIST);
    if (!h) {
      h = ss.insertSheet(NOTE_HIST);
      h.getRange(1, 1, 1, NOTE_HIST_HEAD.length).setValues([NOTE_HIST_HEAD]).setFontWeight("bold");
      h.setFrozenRows(1);
    }
    h.getRange(h.getLastRow() + 1, 1, 1, NOTE_HIST_HEAD.length).setNumberFormat("@")
      .setValues([[now, now, who.name, service, id, title, "", NOTE_BROWSER]]);

    return { ok: true, time: now, title: title, recent: list };
  } finally {
    lock.releaseLock();
  }
}
