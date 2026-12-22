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
 *   FORM_ID       makeForm()이 만든 구글 설문지 id (저절로 들어감)
 * 코드나 메일 주소는 이 파일에 쓰지 않습니다 (공개 저장소에 백업됨).
 *
 * 블로그용 구글 설문지 (2026-12-22): 블로그에는 홈페이지 주소를 넣지 않으므로, makeForm()을 한 번 실행해
 * 같은 질문의 구글 설문지를 만든다. 설문지 답은 onFormSubmit 트리거가 "신청" 탭에 같은 모양으로 옮기므로
 * 홈페이지 신청서와 설문지 신청이 한 명단에 모이고, 명단 화면·줌 문자도 그대로 쓴다.
 * 설명회 시작 시각(CLOSE)에 설문지 응답 받기가 저절로 닫힌다.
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

/* ---------- 블로그용 구글 설문지 ---------- */
const Q = {
  name: "학생 이름", grade: "학년 (2027년 기준)", school: "학교", who: "신청하시는 분",
  phone: "줌 주소를 받을 휴대폰 번호", question: "설명회에서 듣고 싶은 내용이나 궁금한 점",
  agree: "개인정보 수집·이용 동의", ads: "수업·특강 안내 문자"
};

/** 한 번 실행: 구글 설문지를 만들고, 답이 "신청" 탭으로 들어오게 연결한다. 실행 로그에 설문지 주소가 나온다. */
function makeForm() {
  const props = PropertiesService.getScriptProperties();
  const old = props.getProperty("FORM_ID");
  if (old) { const f = FormApp.openById(old); Logger.log("이미 만든 설문지: " + f.shortenFormUrl(f.getPublishedUrl())); return; }
  setup();
  if (!props.getProperty("SHEET_ID")) props.setProperty("SHEET_ID", book().getId());   // 설문지 트리거에서도 같은 시트를 찾게
  const f = FormApp.create("2028 통합과학 학습전략 설명회 신청");
  f.setDescription("일시: 2026년 12월 28일(월) 오후 8시\n장소: 온라인 (줌 Zoom)\n대상: 예비 고3 · 예비 고2 · 예비 고1 학생과 학부모님\n\n" +
    "줌 접속 주소는 설명회 전날(12/27)과 당일(12/28)에 적어 주신 번호로 문자로 보내 드립니다.\n문의 010-2520-0801 (임효선과학)");
  f.setCollectEmail(false);
  f.setAllowResponseEdits(false);
  f.setShowLinkToRespondAgain(false);
  f.setConfirmationMessage("신청되었습니다. 12월 27일(일)과 28일(월)에 적어 주신 번호로 줌 접속 주소를 문자로 보내 드립니다. 문자가 오지 않으면 010-2520-0801로 전화 주세요.");
  f.addTextItem().setTitle(Q.name).setRequired(true);
  f.addMultipleChoiceItem().setTitle(Q.grade).setChoiceValues(GRADES).setRequired(true);
  f.addTextItem().setTitle(Q.school).setHelpText("선택 · 예: ○○고 / ○○중");
  f.addMultipleChoiceItem().setTitle(Q.who).setChoiceValues(WHO).setRequired(true);
  f.addTextItem().setTitle(Q.phone).setHelpText("예: 010-1234-5678").setRequired(true)
    .setValidation(FormApp.createTextValidation().setHelpText("휴대폰 번호를 다시 확인해 주세요. 예: 010-1234-5678")
      .requireTextMatchesPattern("^\\s*01[016789][-\\s]?\\d{3,4}[-\\s]?\\d{4}\\s*$").build());
  f.addParagraphTextItem().setTitle(Q.question).setHelpText("선택 · 예: 예비 고1인데 겨울방학에 통합과학을 어디까지 해야 할까요?");
  f.addCheckboxItem().setTitle(Q.agree)
    .setHelpText("항목: 학생 이름, 학년, 학교, 휴대폰 번호, 궁금한 점\n목적: 설명회 신청 확인과 줌 접속 주소 안내\n보관: 설명회가 끝나고 한 달 뒤(2027년 1월 31일) 지웁니다\n동의하지 않으시면 줌 주소를 보내 드릴 수 없습니다.")
    .setChoiceValues(["동의합니다"]).setRequired(true);
  f.addCheckboxItem().setTitle(Q.ads)
    .setHelpText("선택 · 동의하시면 그만 받겠다고 하실 때까지 번호를 보관합니다.")
    .setChoiceValues(["임효선과학 수업·특강 안내 문자도 받겠습니다"]);
  f.setDestination(FormApp.DestinationType.SPREADSHEET, book().getId());   // 설문지 원본 답도 시트의 새 탭에 남음(백업)
  ScriptApp.getProjectTriggers().forEach(t => { if (["onForm", "closeForm"].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("onForm").forForm(f).onFormSubmit().create();
  ScriptApp.newTrigger("closeForm").timeBased().at(new Date(CLOSE)).create();
  props.setProperty("FORM_ID", f.getId());
  Logger.log("블로그에 넣을 신청서 주소: " + f.shortenFormUrl(f.getPublishedUrl()));
}

/** 설문지 답 → "신청" 탭 (홈페이지 신청서와 같은 규칙: 같은 번호 + 같은 이름이면 그 줄을 고침, 알림 메일) */
function onForm(e) {
  const a = {};
  e.response.getItemResponses().forEach(r => { a[r.getItem().getTitle()] = r.getResponse(); });
  const has = v => Array.isArray(v) ? v.length > 0 : !!v;
  apply({ name: a[Q.name], grade: a[Q.grade], school: a[Q.school], who: a[Q.who], phone: a[Q.phone],
          question: a[Q.question], agree: has(a[Q.agree]), ads: has(a[Q.ads]), via: "설문지" });
}

/** 설명회 시작 시각에 설문지 응답 받기를 닫는다 (트리거) */
function closeForm() {
  const id = PropertiesService.getScriptProperties().getProperty("FORM_ID");
  if (id) FormApp.openById(id).setAcceptingResponses(false)
    .setCustomClosedFormMessage("설명회 신청이 마감되었습니다. 문의 010-2520-0801");
}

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
