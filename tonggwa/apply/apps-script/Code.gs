/**
 * 통합과학 학습전략 설명회 신청서 — 구글 시트 저장용 Apps Script
 * 신청 페이지:   https://hslim7811.github.io/tonggwa/apply/
 * 선생님 화면:   https://hslim7811.github.io/tonggwa/apply/list/  (선생님코드 필요)
 *
 * 시트 탭 "신청" 하나를 씁니다 (setup 실행 시 자동 생성).
 *   신청시각 | 학생 이름 | 학년 | 학교 | 신청하신 분 | 연락처 | 궁금한 점 | 수업 안내 동의 | 문자 보냄 | 메모
 *   같은 연락처 + 같은 학생 이름으로 다시 신청하면 새 줄을 만들지 않고 그 줄을 고칩니다.
 *   "문자 보냄"은 선생님 화면에서 줌 주소 문자를 열 때 시각이 적힙니다. "메모"는 선생님이 직접 적는 칸.
 *
 * 스크립트 속성 [프로젝트 설정 → 스크립트 속성]
 *   TEACHER_CODE  선생님 화면 코드 (필수)
 *   NOTIFY_EMAIL  새 신청이 오면 알림 메일을 받을 주소 (없으면 메일 안 보냄)
 *   SHEET_ID      시트 밖(script.google.com)에서 만든 경우만
 * 코드나 메일 주소는 이 파일에 쓰지 않습니다 (공개 저장소에 백업됨).
 */

const TZ = "Asia/Seoul";
const TAB = "신청";
const HEAD = ["신청시각", "학생 이름", "학년", "학교", "신청하신 분", "연락처", "궁금한 점", "수업 안내 동의", "문자 보냄", "메모"];
const GRADES = ["예비 고3", "예비 고2", "예비 고1", "중학생", "기타"];
const WHO = ["학부모", "학생"];
const CLOSE = "2026-12-28T20:00:00+09:00";   // 설명회 시작 시각이 지나면 신청을 받지 않음

/** 처음 한 번 실행: "신청" 탭과 머리글을 만듭니다. */
function setup() {
  const ss = book();
  let sh = ss.getSheetByName(TAB);
  if (!sh) sh = ss.insertSheet(TAB);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight("bold");
  sh.setFrozenRows(1);
  sh.getRange(1, 1, sh.getMaxRows(), HEAD.length).setNumberFormat("@");   // 시각·연락처를 글자 그대로 (0이 사라지거나 날짜로 바뀌지 않게)
  return "ok";
}

function doGet() { return json({ ok: true, open: Date.now() < new Date(CLOSE).getTime() }); }

function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.action === "apply") return json(apply(q));                      // 신청은 코드 없이
    const code = PropertiesService.getScriptProperties().getProperty("TEACHER_CODE");
    if (!code) return json({ ok: false, err: "setup" });
    const cache = CacheService.getScriptCache();
    const fails = Number(cache.get("fails") || 0);
    if (fails >= 10) return json({ ok: false, err: "locked" });          // 10번 틀리면 10분 잠금
    if (String(q.code || "") !== code) { cache.put("fails", String(fails + 1), 600); return json({ ok: false, err: "code" }); }
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try { out = teacher(q); } finally { lock.releaseLock(); }
    out.ok = true;
  } catch (err) {
    out = { ok: false, err: String((err && err.message) || err) };
  }
  return json(out);
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function book() {
  const id = PropertiesService.getScriptProperties().getProperty("SHEET_ID");
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
  if (!ss) throw new Error("setup");
  return ss;
}
function sheet() {
  const ss = book(); let sh = ss.getSheetByName(TAB);
  if (!sh) { setup(); sh = ss.getSheetByName(TAB); }
  return sh;
}
function now() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm"); }
function clean(s, n) { return String(s == null ? "" : s).replace(/[\r\n\t]+/g, " ").replace(/^[=+\-@]+/, "").trim().slice(0, n || 40); }
function digits(s) { return String(s || "").replace(/\D/g, ""); }
function fmtPhone(d) { return d.length === 11 ? d.slice(0, 3) + "-" + d.slice(3, 7) + "-" + d.slice(7) : d; }

/** 신청 (코드 없이 누구나). 같은 번호 + 같은 학생 이름이면 그 줄을 고친다. */
function apply(q) {
  if (q.website) return { ok: true };                                    // 자동 입력 프로그램이 채우는 숨은 칸
  if (Date.now() >= new Date(CLOSE).getTime()) return { ok: false, err: "closed" };
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get("applies") || 0);
  if (n >= 60) return { ok: false, err: "busy" };                        // 10분에 60건 넘게 오면 잠시 멈춤
  cache.put("applies", String(n + 1), 600);

  const name = clean(q.name, 20), grade = clean(q.grade, 10), school = clean(q.school, 30);
  const who = clean(q.who, 10), memo = clean(q.question, 300), phone = digits(q.phone);
  if (!name) return { ok: false, err: "name" };
  if (GRADES.indexOf(grade) < 0) return { ok: false, err: "grade" };
  if (!/^01[016789]\d{7,8}$/.test(phone)) return { ok: false, err: "phone" };
  if (q.agree !== true) return { ok: false, err: "agree" };
  const row = [now(), name, grade, school, WHO.indexOf(who) >= 0 ? who : "", fmtPhone(phone), memo, q.ads === true ? "동의" : "", "", ""];

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let updated = false, count = 0;
  try {
    const sh = sheet(), last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, HEAD.length).getDisplayValues() : [];
    const i = data.findIndex(r => digits(r[5]) === phone && r[1] === name);
    if (i >= 0) {
      row[8] = data[i][8]; row[9] = data[i][9];                           // 문자 보냄·메모는 그대로
      sh.getRange(i + 2, 1, 1, HEAD.length).setNumberFormat("@").setValues([row]);
      updated = true; count = data.length;
    } else {
      sh.getRange(last + 1, 1, 1, HEAD.length).setNumberFormat("@").setValues([row]);
      count = data.length + 1;
    }
  } finally { lock.releaseLock(); }

  const mail = PropertiesService.getScriptProperties().getProperty("NOTIFY_EMAIL");
  if (mail && !updated) {
    try {
      MailApp.sendEmail(mail, "[설명회 신청] " + name + " (" + grade + ") · 지금까지 " + count + "명",
        "학생: " + name + "\n학년: " + grade + "\n학교: " + school + "\n신청: " + row[4] + "\n연락처: " + row[5] +
        "\n궁금한 점: " + memo + "\n수업 안내 동의: " + (row[7] || "아니오") + "\n\n시트에서 전체 명단을 확인하세요.");
    } catch (err) { /* 메일이 안 가도 신청은 저장됨 */ }
  }
  return { ok: true, updated };
}

/** 선생님 화면 요청 (코드 필요) */
function teacher(q) {
  const sh = sheet(), last = sh.getLastRow();
  if (q.action === "list") {
    const data = last > 1 ? sh.getRange(2, 1, last - 1, HEAD.length).getDisplayValues() : [];
    return { rows: data.map((r, i) => ({ row: i + 2, at: r[0], name: r[1], grade: r[2], school: r[3], who: r[4], phone: r[5], question: r[6], ads: r[7], sent: r[8], memo: r[9] })) };
  }
  if (q.action === "sent") {
    const r = Number(q.row);
    if (!(r >= 2 && r <= last)) throw new Error("row");
    const old = String(sh.getRange(r, 9).getDisplayValue() || "");
    const t = Utilities.formatDate(new Date(), TZ, "M/d HH:mm");
    const v = q.clear ? "" : (old ? old + ", " : "") + t;               // 전날·당일 두 번 보내면 "12/27 20:10, 12/28 19:30"
    sh.getRange(r, 9).setNumberFormat("@").setValue(v);
    return { sent: v };
  }
  throw new Error("action");
}
