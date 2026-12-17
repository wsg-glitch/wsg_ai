/**
 * 관제 화면 개인 코드 로그인 (2단계)
 *
 * 시트 "직원코드": 이름 | 구분(선택) | 새 코드(입력) | 권한 | 사용 | 코드 해시 | 마지막 로그인
 *  1) 편집기에서 setupStaffSheet() 를 한 번 실행 → 시트가 만들어집니다.
 *  2) 이름, 권한(관리자/직원)을 적고 "새 코드" 칸에 코드(6자 이상)를 적은 뒤 applyStaffCodes() 실행
 *     → 코드는 해시로 바뀌어 저장되고 "새 코드" 칸은 비워집니다. (시트에 코드 원문이 남지 않음)
 *  3) 직원은 화면에서 이름 + 코드로 로그인 → 6시간 유지되는 세션 토큰을 받습니다.
 *  같은 사람에게 코드를 따로 발급하려면 같은 이름으로 행을 하나 더 만들고 '구분'에 용도를 적습니다.
 *  코드를 바꾸려면 "새 코드" 칸에 새 코드를 적고 applyStaffCodes() 를 다시 실행합니다.
 *  퇴사·사용 중지: "사용" 칸을 X 로 바꿉니다.
 *
 * 서버 함수는 requireAuth_(token, "staff" | "admin") 로 검사합니다.
 *  - 직원(staff): 조회, 상태 변경, 메모
 *  - 관리자(admin): 위 기능 + 계정 추가, 서비스 추가
 *  - 이 스크립트 소유자가 시트 메뉴(팝업·사이드바)로 열 때는 코드 없이 관리자로 인정합니다.
 */
var STAFF_SHEET = "직원코드";
var STAFF_HEAD = ["이름", "구분(선택)", "새 코드(입력)", "권한", "사용", "코드 해시", "마지막 로그인"];
var SESSION_SEC = 6 * 3600;          // 세션 유지 시간 (CacheService 최대 6시간)
var MAX_FAIL = 5;                    // 같은 이름으로 연속 실패 허용 횟수
var MAX_FAIL_ALL = 30;               // 전체 실패 허용 횟수
var LOCK_SEC = 600;                  // 초과하면 잠기는 시간(10분)
var MIN_CODE_LEN = 6;

function normName_(s) { return String(s || "").trim().toLowerCase(); }

function codeSalt_() {
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty("CODE_SALT");
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty("CODE_SALT", s); }
  return s;
}

function hashCode_(name, code) {
  var raw = codeSalt_() + "|" + normName_(name) + "|" + String(code);
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length < 2 ? "0" + v : v;
  }).join("");
}

/** 편집기에서 한 번 실행: "직원코드" 시트 만들기 */
function setupStaffSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(STAFF_SHEET);
  if (!sh) {
    var active = ss.getActiveSheet();
    sh = ss.insertSheet(STAFF_SHEET);
    try { if (active) ss.setActiveSheet(active); } catch (x) {}
    sh.getRange(1, 1, 1, STAFF_HEAD.length).setValues([STAFF_HEAD]).setFontWeight("bold").setBackground("#e8eef8");
    sh.setFrozenRows(1);
    sh.getRange(2, 3, 200, 1).setNumberFormat("@");                       // 코드 앞자리 0이 사라지지 않게
    sh.getRange(2, 4, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["관리자", "직원"], true).build());
    sh.getRange(2, 5, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["O", "X"], true).build());
    sh.setColumnWidth(6, 160);
  }
  codeSalt_();
  return "직원코드 시트를 준비했어요. 이름·권한·새 코드를 적고 applyStaffCodes() 를 실행하세요.";
}

/** 편집기에서 실행: "새 코드" 칸의 코드를 해시로 바꿔 저장하고 칸을 비움 */
function applyStaffCodes() {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(STAFF_SHEET);
    if (!sh) throw new Error("먼저 setupStaffSheet() 를 실행해 주세요.");
    var last = sh.getLastRow();
    if (last < 2) return "대상이 없어요.";
    var disp = sh.getRange(2, 1, last - 1, STAFF_HEAD.length).getDisplayValues();
    var done = 0, errs = [];
    for (var i = 0; i < disp.length; i++) {
      var name = String(disp[i][0]).trim();
      var code = String(disp[i][2]).trim();
      if (!code) continue;
      if (!name) { errs.push((i + 2) + "행 이름 없음"); continue; }
      if (code.length < MIN_CODE_LEN) { errs.push((i + 2) + "행 코드는 " + MIN_CODE_LEN + "자 이상"); continue; }
      sh.getRange(i + 2, 6).setNumberFormat("@").setValue(hashCode_(name, code));
      sh.getRange(i + 2, 3).clearContent();
      if (!String(disp[i][3]).trim()) sh.getRange(i + 2, 4).setValue("직원");
      if (!String(disp[i][4]).trim()) sh.getRange(i + 2, 5).setValue("O");
      done++;
    }
    var msg = "적용 " + done + "건" + (errs.length ? " / 확인 필요: " + errs.join(", ") : "");
    console.log(msg);
    return msg;
  } finally {
    lock.releaseLock();
  }
}

function findStaff_(name, code) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(STAFF_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, STAFF_HEAD.length).getDisplayValues();
  var h = hashCode_(name, code), n = normName_(name);
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    if (normName_(r[0]) !== n) continue;
    if (String(r[4]).trim().toUpperCase() !== "O") continue;
    if (r[5] && r[5] === h) {
      return { row: i + 2, name: String(r[0]).trim(), role: String(r[3]).trim() === "관리자" ? "admin" : "staff" };
    }
  }
  return null;
}

/** 로그인: 화면에서 호출. 실패해도 오류를 던지지 않고 {ok:false,error} 로 돌려줍니다. */
function login(name, code) {
  name = String(name || "").trim();
  code = String(code || "").trim();
  if (!name || !code) return { ok: false, error: "이름과 코드를 입력해 주세요." };
  var cache = CacheService.getScriptCache();
  var fk = "fail:" + normName_(name), ak = "fail:all";
  if ((+cache.get(fk) || 0) >= MAX_FAIL || (+cache.get(ak) || 0) >= MAX_FAIL_ALL) {
    return { ok: false, error: "시도 횟수를 초과했어요. 10분 뒤에 다시 시도해 주세요." };
  }
  var s = findStaff_(name, code);
  if (!s) {
    cache.put(fk, String((+cache.get(fk) || 0) + 1), LOCK_SEC);
    cache.put(ak, String((+cache.get(ak) || 0) + 1), LOCK_SEC);
    return { ok: false, error: "이름 또는 코드가 맞지 않아요." };
  }
  cache.remove(fk);
  var token = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");
  cache.put("sess:" + token, JSON.stringify({ name: s.name, role: s.role }), SESSION_SEC);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(STAFF_SHEET);
    sh.getRange(s.row, 7).setNumberFormat("@").setValue(Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy.MM.dd HH:mm"));
  } catch (x) { console.error(x); }
  return { ok: true, token: token, name: s.name, role: s.role };
}

function logout(token) {
  try { CacheService.getScriptCache().remove("sess:" + String(token || "")); } catch (x) {}
  return { ok: true };
}

/** 이 스크립트 소유자가 시트 메뉴(팝업·사이드바)로 연 경우 — 웹앱의 익명 방문자는 해당되지 않음 */
function isOwnerSession_() {
  try {
    var a = Session.getActiveUser().getEmail();
    var o = Session.getEffectiveUser().getEmail();
    return !!a && !!o && a.toLowerCase() === o.toLowerCase();
  } catch (e) {
    return false;
  }
}

function sessionOf_(token) {
  token = String(token || "");
  if (token.length < 32) return null;
  var raw = CacheService.getScriptCache().get("sess:" + token);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}

/** 서버 함수마다 맨 앞에서 호출. 통과하면 {name, role} 반환, 아니면 오류 */
function requireAuth_(token, level) {
  var s = isOwnerSession_() ? { name: "관리자(시트)", role: "admin" } : sessionOf_(token);
  if (!s) throw new Error("AUTH_REQUIRED");
  if (level === "admin" && s.role !== "admin") throw new Error("관리자만 할 수 있어요.");
  return s;
}

/** 화면 시작 시 호출: 로그인 상태 확인. noBypass=true 면 소유자 예외를 쓰지 않고 토큰만 확인(로그인 화면 시험용) */
function whoAmI(token, noBypass) {
  var s = (!noBypass && isOwnerSession_()) ? { name: "관리자(시트)", role: "admin", bypass: true } : sessionOf_(token);
  if (!s) return { ok: false };
  return { ok: true, name: s.name, role: s.role, bypass: !!s.bypass };
}

/** 시트 메뉴에서 실행 (편집기 없이): 결과를 알림창으로 보여 줌 */
function menuSetupStaff() {
  var ui = SpreadsheetApp.getUi();
  try { ui.alert(setupStaffSheet()); } catch (e) { ui.alert("실패: " + (e && e.message || e)); }
}
function menuApplyCodes() {
  var ui = SpreadsheetApp.getUi();
  try { ui.alert(applyStaffCodes()); } catch (e) { ui.alert("실패: " + (e && e.message || e)); }
}

/** 작업이력 비고 끝에 작업한 사람 이름을 붙임 */
function withWho_(note, who) {
  return who && who.name ? note + " · " + who.name : note;
}
