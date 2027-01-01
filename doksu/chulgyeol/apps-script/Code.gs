/**
 * 독수공방 출결·학습 관리 — 구글 시트 저장용 Apps Script
 * 페이지: https://hslim7811.github.io/doksu/chulgyeol/ (선생님 관리 화면), /doksu/desk/ (자습실 태블릿, 학생이 직접 등원·하원)
 * 하루는 새벽 6시에 시작한다. 자정~6시는 전날 날짜로, 시각은 "24:10"처럼 적는다.
 *
 * 시트 탭 6개를 씁니다 (setup 실행 시 자동 생성, 예전 시트는 load 때 머리글이 늘어나고 없는 탭은 만들어짐).
 *   학생: id | 이름 | 번호1 | 번호2 | 학원시간표 | 목표달성 | 책 | 끝낸책 | 열쇠 | 태블릿번호     (행 순서 = 화면 순서)
 *         학원시간표 예: "월34,수5" = 월요일 3·4교시, 수요일 5교시는 다른 학원. 기본(첫 주 기준)이고, 주마다 다른 것은 주간 탭에
 *         목표달성: 3기까지 쓰던 칸 (4기부터 쓰지 않음)
 *         책: 방학 지도의 책 A~D 이름을 " / "로 이은 것. 끝낸책: 끝까지 마친 책 수 (시상 "성장")
 *         열쇠: 학부모 리포트 주소(/doksu/report/?k=열쇠)의 비밀 열쇠. 새로 만들면 예전 주소는 열리지 않음
 *         태블릿번호: 자습실 태블릿에서 자기 책상을 여는 네 자리 (관리 화면에서 정함)
 *   주간: 주 | id | 진도 | 한마디 | 목표 | 학생한마디 | 학원시간표     (한마디 = 보호자님께, 학생한마디 = 태블릿에, 목표 = 학생이 고른 것. 주 = 그 주 월요일 "2027-01-04", 진도 = "ok,near,late," 책 A~D 순서)
 *         주간의 학원시간표: 그 주 것. "-" = 그 주는 다른 학원 없음, 빈칸 = 정하지 않음(바로 앞에 정한 주를 따르고, 없으면 학생 탭의 기본)
 *   출결: 날짜 | id | 이름 | 등원 | 하원 | 미등원 | 휴대폰 | 교시 | 플래너 | 외출 | 결석연락 | 메모
 *         교시: 7글자. O 자리에 있음 · H 다른 학원(시간표) · X 자리에 없음 · - 아직 체크 안 함
 *         결석연락: 보호자 연락을 받은 시각 "08:50". 미리 연락한 병결은 "병결 08:50" (시상 "꾸준함"의 출석률에서 뺀다)
 *         외출: "14:10-15:30,16:00-" (끝 시각이 없으면 지금 외출 중)
 *   서류: 학생마다 한 줄. 동의서·규약 서약서 온라인 서명 (/doksu/sign/?k=열쇠). 서명은 획의 좌표 "x,y x,y;x,y…" (600×200 칸)
 *   지도: 학생마다 한 줄. 나의 방학 지도 (/doksu/map/). 학생이 서류 열쇠로 초안을 쓰고, 선생님이 확정하면 학생 탭의 책·학원시간표에 들어간다
 *   한장: 날짜마다 학생 한 줄. 학생이 손으로 써서 낸 "오늘의 한 장"을 선생님이 옮겨 적은 것 (/doksu/input/). 책·과목·분량·결과는 ①~⑦교시를 " / "로 이은 것 (책 A~D, E = 기타 / 결과 ○△✕)
 *   상벌점: 번호 | 날짜 | id | 이름 | 종류 | 기호 | 까닭 | 점수 | 메모 | 적은때     (한 줄 = 한 번. 점수표는 PT, 관리 화면의 PT와 같게)
 *   설정: 이름 | 값          (문자 문구, 등·하원 문자 사용 여부)
 *
 * 선생님코드는 코드에 쓰지 않고 [프로젝트 설정 → 스크립트 속성]에 TEACHER_CODE 로 넣습니다.
 */

const TZ = "Asia/Seoul";
const DEF = {
  in:  "[독수공방] {이름} 학생 {시각} 등원했습니다.",
  out: "[독수공방] {이름} 학생 {시각} 플래너를 제출하고 하원했습니다.",
  abs: "[독수공방] {이름} 학생이 {시각} 현재 등원하지 않았습니다. 확인 부탁드립니다."
};
const OLD_OUT = "[독수공방] {이름} 학생 {시각} 하원했습니다. 오늘 플래너 확인을 마쳤습니다.";
const HEAD = {
  "학생": ["id", "이름", "번호1", "번호2", "학원시간표", "목표달성", "책", "끝낸책", "열쇠", "태블릿번호"],
  "출결": ["날짜", "id", "이름", "등원", "하원", "미등원", "휴대폰", "교시", "플래너", "외출", "결석연락", "메모"],
  "설정": ["이름", "값"],
  "주간": ["주", "id", "진도", "한마디", "목표", "학생한마디", "학원시간표"],
  "서류": ["id", "이름", "열쇠", "서명일시", "판", "학교", "학년", "보호자", "연락처", "개인정보", "사진", "약속", "학생서명", "보호자서명", "확인문자"],
  "지도": ["id", "이름", "책", "사다리", "한줄", "고친때", "확정", "학원초안", "책이름초안"],
  "한장": ["날짜", "id", "이름", "제출", "책", "과목", "분량", "결과", "집중도", "잘된교시", "방해", "방해기타", "못끝낸것", "다음1교시", "고친때"],
  "상벌점": ["번호", "날짜", "id", "이름", "종류", "기호", "까닭", "점수", "메모", "적은때"]
};
const SCOL = { books: 7, done: 8, key: 9, pin: 10 };   // 학생 탭 칸 번호
const NC = HEAD["출결"].length;   // 12
const START = "2027-01-04";    // 4기 첫날. 시작한 뒤에는 그 전(시험 사용) 기록을 태블릿 계산에 넣지 않는다
const FIELD = { phone: 7, per: 8, plan: 9, outing: 10, exc: 11, memo: 12 };

/** 처음 한 번 (그리고 코드를 새로 붙여 넣은 뒤 한 번) 실행: 시트 탭과 머리글을 만듭니다. */
function setup() {
  const ss = book();
  Object.keys(HEAD).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]);
    sh.getRange("A:Z").setNumberFormat("@");   // 번호 앞의 0이 사라지지 않게 글자로 저장
    sh.setFrozenRows(1);
  });
  const st = ss.getSheetByName("설정");
  if (st.getLastRow() === 1) st.getRange(2, 1, 3, 2).setValues([["tpl_in", DEF.in], ["tpl_out", DEF.out], ["tpl_abs", DEF.abs]]);
  upgrade();
  const first = ss.getSheetByName("시트1") || ss.getSheetByName("Sheet1");
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  if (!PropertiesService.getScriptProperties().getProperty("TEACHER_CODE"))
    Logger.log("아직 선생님코드가 없습니다. 프로젝트 설정 → 스크립트 속성에 TEACHER_CODE 를 추가하세요.");
  else Logger.log("준비 완료");
}

/** 예전 시트를 새 모양으로: 머리글 늘리기, 예전 하원 문구 바꾸기. setup을 다시 안 돌려도 load 때 저절로 한다. */
function upgrade() {
  const ss = book();
  Object.keys(HEAD).forEach(n => {
    let sh = ss.getSheetByName(n);
    if (!sh) { sh = ss.insertSheet(n); sh.getRange("A:Z").setNumberFormat("@"); sh.setFrozenRows(1); sh.getRange(1, 1, 1, HEAD[n].length).setValues([HEAD[n]]); return; }
    if (sh.getLastColumn() < HEAD[n].length) {
      sh.getRange(1, 1, 1, HEAD[n].length).setValues([HEAD[n]]);
      sh.getRange(1, 1, sh.getMaxRows(), HEAD[n].length).setNumberFormat("@");
    }
  });
  if (getKV("tpl_out") === OLD_OUT) setKV("tpl_out", DEF.out);
}

function doGet() { return json({ ok: true, app: "doksu-attendance" }); }

function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.action === "report") return json(report(q));                     // 학부모 리포트: 선생님코드 대신 학생 열쇠
    if (/^d_/.test(String(q.action))) return json(docPublic(q));           // 동의서·서약서 서명: 선생님코드 대신 서류 열쇠
    if (/^k_/.test(String(q.action))) return json(kiosk(q));               // 자습실 태블릿: 선생님코드 대신 태블릿 열쇠 + 학생 번호
    const code = PropertiesService.getScriptProperties().getProperty("TEACHER_CODE");
    if (!code) return json({ ok: false, err: "setup" });
    const cache = CacheService.getScriptCache();
    const fails = Number(cache.get("fails") || 0);
    if (fails >= 10) return json({ ok: false, err: "locked" });          // 10번 틀리면 10분 잠금
    if (String(q.code || "") !== code) { cache.put("fails", String(fails + 1), 600); return json({ ok: false, err: "code" }); }
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try { out = handle(q); } finally { lock.releaseLock(); }
    out.ok = true;
  } catch (err) {
    out = { ok: false, err: String((err && err.message) || err) };
  }
  return json(out);
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function book() {
  const id = PropertiesService.getScriptProperties().getProperty("SHEET_ID");   // 시트 밖(script.google.com)에서 만든 경우
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
  if (!ss) throw new Error("setup");
  return ss;
}
function sheet(n) { const s = book().getSheetByName(n); if (!s) throw new Error("setup"); return s; }
function shifted() { return new Date(Date.now() - 6 * 3600000); }          // 새벽 6시에 날짜가 바뀌도록 6시간 당긴 시각
function today() { return Utilities.formatDate(shifted(), TZ, "yyyy-MM-dd"); }
function nowHM() {
  const t = Utilities.formatDate(new Date(), TZ, "HH:mm"), h = Number(t.slice(0, 2));
  return h < 6 ? (h + 24) + t.slice(2) : t;
}
function clean(s, n) { return String(s == null ? "" : s).replace(/[\r\n\t]/g, " ").trim().slice(0, n || 40); }
function digits(s) { return String(s || "").replace(/\D/g, "").slice(0, 11); }
function hm(t) { return /^\d{2}:\d{2}$/.test(t || "") ? t : nowHM(); }
// 시트가 날짜·시각을 자동으로 날짜형으로 바꿔 저장했더라도 "2026-12-20", "09:28" 글자로 되돌려 읽는다
function cellStr(v, shown) {
  if (!(v instanceof Date)) return String(v);
  if (v.getFullYear() > 1901) return Utilities.formatDate(v, TZ, "yyyy-MM-dd");
  const m = String(shown).match(/(\d{1,2}):(\d{2})/); if (!m) return String(shown);
  let h = Number(m[1]); if (/오후|PM/i.test(shown) && h < 12) h += 12; if (/오전|AM/i.test(shown) && h === 12) h = 0;
  return ("0" + h).slice(-2) + ":" + m[2];
}
function rows(sh, width) {
  const n = sh.getLastRow(); if (n < 2) return [];
  const w = Math.max(width || 0, sh.getLastColumn());
  const rg = sh.getRange(2, 1, n - 1, w), v = rg.getValues(), d = rg.getDisplayValues();
  return v.map((r, i) => r.map((x, j) => cellStr(x, d[i][j])));
}

function cleanSched(s) {   // "월34,수5" 모양만 남긴다
  return String(s || "").split(",").map(p => p.trim()).filter(p => /^[월화수목금][1-7]+$/.test(p)).join(",").slice(0, 60);
}
function students() {
  const wks = {};                              // 학생 id → { "2027-01-11": "월34" }  그 주에 따로 정한 학원 시간표
  weekRows().forEach(r => { if (r[6]) (wks[r[1]] = wks[r[1]] || {})[r[0]] = r[6] === "-" ? "" : cleanSched(r[6]); });
  return rows(sheet("학생"), HEAD["학생"].length).filter(r => r[0]).map(r => ({
    id: r[0], name: r[1], phones: [r[2], r[3]].filter(Boolean), sched: r[4] || "", weeks: wks[r[0]] || {}, goal: r[5] || "",
    books: splitBooks(r[6]), done: r[7] === "" || r[7] == null ? "" : String(r[7]), key: r[8] || "", pin: r[9] || ""
  }));
}
function splitBooks(s) { const b = String(s || "").split(" / "); while (b.length < 4) b.push(""); return b.slice(0, 4); }
function setStudentCell(id, col, v) {
  const r = findStudentRow(id); if (r < 0) throw new Error("학생을 찾지 못했습니다.");
  const c = sheet("학생").getRange(r, col); c.setNumberFormat("@"); c.setValue(v);
}
const PROG_OK = { ok: 1, near: 1, late: 1 };
function weekRows() { return rows(sheet("주간"), HEAD["주간"].length).filter(r => r[0] && r[1]); }
function setWeek(wk, id, prog, memo, goal, note, sched) {      // 그 주·그 학생 줄을 찾아 고치고, 없으면 만든다. 값이 undefined면 그 칸은 그대로
  const sh = sheet("주간"), r = weekRows(); let row = -1;
  for (let i = 0; i < r.length; i++) if (r[i][0] === wk && r[i][1] === id) { row = i + 2; break; }
  if (row < 0) { row = sh.getLastRow() + 1; const nr = sh.getRange(row, 1, 1, 7); nr.setNumberFormat("@"); nr.setValues([[wk, id, "", "", "", "", ""]]); }
  if (prog !== undefined) sh.getRange(row, 3).setValue(prog);
  if (memo !== undefined) sh.getRange(row, 4).setValue(memo);
  if (goal !== undefined) sh.getRange(row, 5).setValue(goal);
  if (note !== undefined) sh.getRange(row, 6).setValue(note);
  if (sched !== undefined) { const c = sh.getRange(row, 7); c.setNumberFormat("@"); c.setValue(sched); }
}

/** 학부모 리포트: 열쇠가 맞는 학생 한 명의 기록만 돌려준다. 번호·학원시간표·메모는 보내지 않는다. */
function report(q) {
  const k = String(q.k || "");
  const cache = CacheService.getScriptCache(), bad = Number(cache.get("rfails") || 0);
  if (bad >= 30) return { ok: false, err: "locked" };                    // 틀린 열쇠가 10분에 30번 넘으면 잠시 잠금
  const stu = /^[0-9a-f]{32}$/.test(k) ? students().find(s => s.key === k) : null;
  if (!stu) { cache.put("rfails", String(bad + 1), 600); return { ok: false, err: "key" }; }
  return { ok: true, name: stu.name, asOf: today(), ...record(stu) };
}
const LATE = "09:40";
/** 그날이 든 주의 학원 시간표. 그 주에 정한 것 → 바로 앞에 정한 주 → 학생 탭의 기본 (관리 화면·옮겨 적기 schedOn과 같게, 2027-01-01) */
function schedOn(stu, date) {
  const t = new Date(date + "T00:00:00Z"), mon = new Date(t.getTime() - ((t.getUTCDay() + 6) % 7) * 86400000).toISOString().slice(0, 10);
  const k = Object.keys(stu.weeks).filter(w => w <= mon).sort().pop();
  return k ? stu.weeks[k] : stu.sched;
}
/** 그날 그 학생이 다른 학원에 가는 교시면 true (p = 0~6). 학원시간표 "월34,수5" 기준 */
function schedHas(stu, date, p) {
  const day = "일월화수목금토"[new Date(date + "T00:00:00Z").getUTCDay()];
  return schedOn(stu, date).split(",").some(x => x[0] === day && x.slice(1).indexOf(String(p + 1)) >= 0);
}
/** 지각: 09:40을 넘겨 등원. 첫 교시에 다른 학원이 있는 날은 지각으로 세지 않는다 (2026-12-24) */
function isLate(stu, date, x) { return !!x.in && x.in > LATE && !schedHas(stu, date, 0) && String(x.per || "")[0] !== "H"; }
/** 등원하기 전에 지나간 다른 학원 교시(빈칸)를 H로 채운다. 마지막으로 체크한 교시보다 앞만 */
function fillPer(stu, date, per) {
  const p = (String(per || "") + "-------").slice(0, 7), last = p.replace(/-+$/, "").length;
  return p.split("").map((c, i) => c === "-" && i < last && schedHas(stu, date, i) ? "H" : c).join("");
}
/** 보호자님이 미리 연락한 병결 (2026-12-29) */
function isSick(exc) { return /^병결/.test(exc || ""); }
/** 학생 한 명의 날짜별 기록, 책, 진도, 한마디 (학부모 리포트와 태블릿이 함께 쓴다) */
function record(stu) {
  const all = rows(sheet("출결"), NC), opDates = new Set(), mine = {};
  all.forEach(r => { if (r[0] && r[3]) opDates.add(r[0]); if (r[1] === stu.id) { const x = rec(r), c = mine[r[0]]; if (!c) mine[r[0]] = x; else Object.keys(x).forEach(f => { if (!c[f]) c[f] = x[f]; }); } });
  const days = {};
  opDates.forEach(d => {
    const x = mine[d];
    if (x && x.in) days[d] = { in: x.in, out: x.out, per: fillPer(stu, d, x.per), plan: x.plan ? 1 : 0, late: isLate(stu, d, x) ? 1 : 0 };
    else if (x && isSick(x.exc)) days[d] = { abs: "병결 (보호자 연락 받음)", sick: 1 };
    else days[d] = { abs: x && x.exc ? "결석 (보호자 연락 받음)" : "결석" };
  });
  const prog = {}, memos = {};
  weekRows().forEach(r => { if (r[1] !== stu.id) return; if (r[2]) prog[r[0]] = String(r[2]).split(",").map(v => PROG_OK[v] ? v : ""); if (r[3]) memos[r[0]] = r[3]; });
  return { days, books: stu.books, prog, memos, done: Number(stu.done) || 0 };
}
function findStudentRow(id) { const r = rows(sheet("학생")); for (let i = 0; i < r.length; i++) if (r[i][0] === id) return i + 2; return -1; }

function getKV(k) { let v = null; rows(sheet("설정")).forEach(r => { if (r[0] === k) v = r[1]; }); return v; }
function setKV(k, v) {
  const sh = sheet("설정"), r = rows(sh);
  for (let i = 0; i < r.length; i++) if (r[i][0] === k) { sh.getRange(i + 2, 2).setValue(v); return; }
  sh.appendRow([k, v]);
}
function tpl() {
  const t = { ...DEF };
  rows(sheet("설정")).forEach(r => { if (r[0] === "tpl_in") t.in = r[1]; if (r[0] === "tpl_out") t.out = r[1]; if (r[0] === "tpl_abs") t.abs = r[1]; });
  return t;
}
function opt() { return { smsInOut: getKV("sms_inout") !== "0" }; }

function rec(r) {
  return { in: r[3] || "", out: r[4] || "", abs: r[5] || "", phone: r[6] || "", per: r[7] || "", plan: r[8] || "",
           outing: r[9] || "", exc: r[10] || "", memo: r[11] || "" };
}
// 같은 날 같은 학생 줄이 여러 개여도(예전 오류로 생긴 중복) 한 줄처럼 합쳐서 본다: 칸마다 먼저 적힌 값
function logFor(dates) {
  const want = new Set(dates), log = {};
  rows(sheet("출결"), NC).forEach(r => {
    if (!want.has(r[0])) return;
    const day = log[r[0]] || (log[r[0]] = {}), cur = day[r[1]], x = rec(r);
    if (!cur) { day[r[1]] = x; return; }
    Object.keys(x).forEach(k => { if (!cur[k]) cur[k] = x[k]; });
  });
  return log;
}
function weekDates() {   // 이번 주 월요일 ~ 오늘
  const now = shifted(), out = [];
  const dow = Number(Utilities.formatDate(now, TZ, "u"));   // 1=월 … 7=일
  for (let i = dow - 1; i >= 0; i--) out.push(Utilities.formatDate(new Date(now.getTime() - i * 86400000), TZ, "yyyy-MM-dd"));
  return out;
}
function findLogRow(d, id) { const r = rows(sheet("출결")); for (let i = 0; i < r.length; i++) if (r[i][0] === d && r[i][1] === id) return i + 2; return -1; }
function findLogRows(d, id) { const out = []; rows(sheet("출결")).forEach((r, i) => { if (r[0] === d && r[1] === id) out.push(i + 2); }); return out; }
function ensureLogRow(id) {
  const stu = students().find(s => s.id === id); if (!stu) throw new Error("학생을 찾지 못했습니다.");
  const d = today(), sh = sheet("출결");
  let r = findLogRow(d, id);
  if (r < 0) {
    r = sh.getLastRow() + 1;
    const nr = sh.getRange(r, 1, 1, NC); nr.setNumberFormat("@");
    const blank = new Array(NC).fill(""); blank[0] = d; blank[1] = id; blank[2] = stu.name;
    nr.setValues([blank]);
  }
  return r;
}

function state() {
  const wd = weekDates(), log = logFor(wd), d = today();
  return { date: d, students: students(), log: log[d] || {}, week: log, tpl: tpl(), opt: opt() };
}

function handle(q) {
  const a = q.action;
  if (a === "load") { upgrade(); return state(); }

  if (a === "add" || a === "edit") {
    const name = clean(q.name, 20), phones = (q.phones || []).map(digits).filter(p => p.length >= 10).slice(0, 2);
    if (!name || !phones.length) throw new Error("이름과 번호를 확인해 주세요.");
    const goal = /^[0-3]$/.test(String(q.goal)) ? String(q.goal) : "";
    const vals = [name, phones[0] || "", phones[1] || "", cleanSched(q.sched), goal];
    const sid = a === "add" ? Utilities.getUuid().slice(0, 8) : q.id;
    if (a === "add") sheet("학생").appendRow([sid].concat(vals));
    else { const r = findStudentRow(q.id); if (r < 0) throw new Error("학생을 찾지 못했습니다."); sheet("학생").getRange(r, 2, 1, 5).setValues([vals]); }
    if (q.pin !== undefined && /^(\d{4})?$/.test(String(q.pin))) setStudentCell(sid, SCOL.pin, String(q.pin));
    return state();
  }

  if (a === "goal") {
    const r = findStudentRow(q.id); if (r < 0) throw new Error("학생을 찾지 못했습니다.");
    sheet("학생").getRange(r, 6).setValue(/^[0-3]$/.test(String(q.goal)) ? String(q.goal) : "");
    return state();
  }

  if (a === "del") { const r = findStudentRow(q.id); if (r > 0) sheet("학생").deleteRow(r); return state(); }

  if (a === "up") {
    const r = findStudentRow(q.id), sh = sheet("학생"), w = HEAD["학생"].length;
    if (r > 2) { const A = sh.getRange(r - 1, 1, 1, w), B = sh.getRange(r, 1, 1, w), av = A.getValues(); A.setValues(B.getValues()); B.setValues(av); }
    return state();
  }

  if (a === "mark") {                         // 등원·하원·미등원: 처음 누른 시각을 남긴다
    const kind = { in: 4, out: 5, abs: 6 }[q.kind]; if (!kind) throw new Error("kind");
    const r = ensureLogRow(q.id), cell = sheet("출결").getRange(r, kind);
    cell.setNumberFormat("@");
    if (!cell.getValue()) cell.setValue(hm(q.time));        // 다른 기기에서 먼저 눌렀으면 그 시각 유지
    return state();
  }

  if (a === "set") {                          // 휴대폰·플래너·외출·결석연락·메모 (값을 통째로 바꿈)
    const col = FIELD[q.field]; if (!col || q.field === "per") throw new Error("field");
    let v = clean(q.value, q.field === "memo" ? 200 : 80);
    if ((q.field === "phone" || q.field === "plan") && v) v = hm(v);
    if (q.field === "exc" && v) v = isSick(v) ? "병결 " + hm(v.slice(3)) : hm(v);
    if (q.field === "outing" && !/^(\d{2}:\d{2}-(\d{2}:\d{2})?)(,\d{2}:\d{2}-(\d{2}:\d{2})?)*$/.test(v)) v = "";
    const r = ensureLogRow(q.id), cell = sheet("출결").getRange(r, col);
    cell.setNumberFormat("@"); cell.setValue(v);
    return state();
  }

  if (a === "per") {                          // 교시 체크: { p: 0~6, marks: { id: "O"|"H"|"X"|"-" } }
    const p = Number(q.p); if (!(p >= 0 && p < 7)) throw new Error("교시");
    const sh = sheet("출결");
    Object.keys(q.marks || {}).forEach(id => {
      const m = String(q.marks[id]); if (!/^[OHX-]$/.test(m)) return;
      const r = ensureLogRow(id), cell = sh.getRange(r, FIELD.per);
      const cur = (String(cell.getValue() || "") + "-------").slice(0, 7).replace(/[^OHX-]/g, "-");
      cell.setNumberFormat("@"); cell.setValue(cur.slice(0, p) + m + cur.slice(p + 1));
    });
    return state();
  }

  if (a === "undo") {                         // 등원·하원·미등원 중 마지막 것 지우기
    const L = logFor([today()])[today()] || {}, x = L[q.id];
    if (x) {
      const col = x.out ? 5 : x.in ? 4 : x.abs ? 6 : 0, sh = sheet("출결");
      findLogRows(today(), q.id).reverse().forEach(r => {          // 아래 줄부터: 지워도 위 줄 번호가 안 바뀜
        if (col) sh.getRange(r, col).setValue("");
        if (!sh.getRange(r, 4, 1, NC - 3).getValues()[0].some(v => v !== "")) sh.deleteRow(r);
      });
    }
    return state();
  }

  if (a === "tpl") {
    const t = q.tpl || {}, st = sheet("설정");
    st.getRange(2, 1, 3, 2).setValues([["tpl_in", clean(t.in, 300) || DEF.in], ["tpl_out", clean(t.out, 300) || DEF.out], ["tpl_abs", clean(t.abs, 300) || DEF.abs]]);
    return state();
  }

  if (a === "opt") { setKV("sms_inout", q.smsInOut ? "1" : "0"); return state(); }

  if (a === "history") return { students: students(), rows: rows(sheet("출결"), NC).map(r => r.slice(0, NC)), weeks: weekRows().map(r => r.slice(0, 6)), pts: ptList() };

  // 주간 리포트·시상 (4기): 책 이름, 끝낸 책 수, 주별 진도·한마디, 학부모 리포트 열쇠
  if (a === "books") { setStudentCell(q.id, SCOL.books, (q.books || []).slice(0, 4).map(b => clean(b, 20).replace(/\//g, "·")).join(" / ").replace(/( \/ )+$/, "")); return {}; }
  if (a === "done") { const n = String(q.done); setStudentCell(q.id, SCOL.done, /^[0-4]$/.test(n) ? n : ""); return {}; }
  if (a === "week") {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(q.wk))) throw new Error("주");
    if (findStudentRow(q.id) < 0) throw new Error("학생을 찾지 못했습니다.");
    const prog = q.prog === undefined ? undefined : (q.prog || []).slice(0, 4).map(v => PROG_OK[v] ? v : "").join(",");
    setWeek(String(q.wk), q.id, prog, q.memo === undefined ? undefined : clean(q.memo, 300),
      undefined, q.note === undefined ? undefined : clean(q.note, 120));
    return {};
  }
  if (a === "wsched") {                       // 주별 학원 시간표: { wk: 월요일, items: [{ id, sched: "월34" | "" 학원 없음 | null 정한 것 지우기 }] }
    const wk = String(q.wk), ids = new Set(students().map(s => s.id)), items = q.items || [];
    if (!/^\d{4}-\d{2}-\d{2}$/.test(wk) || new Date(wk + "T00:00:00Z").getUTCDay() !== 1) throw new Error("주");
    if (!items.length || items.some(x => !ids.has(x.id))) throw new Error("학생을 찾지 못했습니다.");
    items.forEach(x => setWeek(wk, x.id, undefined, undefined, undefined, undefined, x.sched === null ? "" : cleanSched(x.sched) || "-"));
    return state();
  }
  if (a === "key") {                          // 리포트 열쇠 만들기(없을 때) · 새로 바꾸기(renew)
    const s = students().find(x => x.id === q.id); if (!s) throw new Error("학생을 찾지 못했습니다.");
    let k = s.key;
    if (!k || q.renew) { k = Utilities.getUuid().replace(/-/g, ""); setStudentCell(q.id, SCOL.key, k); }
    return { key: k };
  }

  if (a === "kreg") {                         // 이 태블릿을 자습실 화면으로 등록: 태블릿 열쇠를 돌려준다
    upgrade();
    const P = PropertiesService.getScriptProperties(); let t = P.getProperty("DESK_KEY");
    if (!t) { t = Utilities.getUuid().replace(/-/g, ""); P.setProperty("DESK_KEY", t); }
    return { t };
  }
  if (a === "kreset") { PropertiesService.getScriptProperties().deleteProperty("DESK_KEY"); return {}; }   // 등록한 태블릿 모두 끊기

  // 동의서·규약 서약서 (서류 탭)
  if (a === "docs") { upgrade(); return { docs: docList() }; }            // 열쇠가 없는 학생은 이때 만든다
  if (a === "docnote" || a === "docreset") {
    const x = docRows().find(d => d.id === q.id); if (!x) throw new Error("서류를 찾지 못했습니다.");
    if (a === "docnote") sheet("서류").getRange(x.row, 15).setValue(stamp());                 // 서명 뒤 확인 문자를 보낸 때
    else putRow("서류", x.row, [x.id, x.name, newKey()]);                                      // 서명을 지우고 새 주소로 다시 받기
    return { docs: docList() };
  }
  // 상점·벌점 (상벌점 탭)
  if (a === "ptadd") { upgrade(); const n = ptAdd(q.items || []); return { pts: ptList(), added: n }; }
  if (a === "ptdel") { const i = ptList().findIndex(x => x.no === String(q.no)); if (i >= 0) sheet("상벌점").deleteRow(ptList()[i].row); return { pts: ptList() }; }
  // 나의 방학 지도 (지도 탭)
  if (a === "maps") { upgrade(); return mapState(); }
  if (a === "mapsave") { mapSave(q); return mapState(); }
  // 오늘의 한 장 옮겨 적기 (한장 탭)
  if (a === "pages") { upgrade(); return pageState(); }
  if (a === "pagesave") { pageSave(q); return pageState(); }

  if (a === "import") {                       // 이 기기에만 저장돼 있던 학생을 시트로 옮기기 (같은 이름은 건너뜀)
    const have = new Set(students().map(s => s.name));
    (q.students || []).forEach(s => {
      const name = clean(s.name, 20), phones = (s.phones || []).map(digits).filter(p => p.length >= 10);
      if (name && phones.length && !have.has(name)) { sheet("학생").appendRow([Utilities.getUuid().slice(0, 8), name, phones[0], phones[1] || "", "", ""]); have.add(name); }
    });
    return state();
  }

  throw new Error("unknown action");
}

/* ── 자습실 태블릿 (/doksu/desk/) ───────────────────────────────────────
   k_state: 책상마다 이름과 지금 상태만. 학부모 번호·학생 번호·개인 기록은 보내지 않는다.
   k_open · k_act · k_goal: 그 학생의 태블릿번호가 맞아야 한다. 5번 틀리면 그 책상만 1분 잠금.
   k_act: in 등원 · go 학원 가기 · back 돌아옴 · out 하원 · again 하원 뒤 다시 옴 · undo 방금 것 되돌리기 */
function kiosk(q) {
  const t = PropertiesService.getScriptProperties().getProperty("DESK_KEY");
  if (!t || String(q.t || "") !== t) return { ok: false, err: "desk" };
  if (q.action === "k_state") return { ok: true, ...deskState() };
  const stu = students().find(s => s.id === q.id);
  if (!stu) return { ok: false, err: "student" };
  const bad = checkPin(stu, q.pin); if (bad) return { ok: false, err: bad };
  if (q.action === "k_open") return { ok: true, rec: deskRecord(stu) };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    if (q.action === "k_act") { const err = deskAct(stu, String(q.kind)); return err ? { ok: false, err, ...deskState() } : { ok: true, ...deskState() }; }
    if (q.action === "k_goal") {
      const next = !!q.next; if (next && dowNow() < 5) return { ok: false, err: "day" };
      setWeek(mondayKey(next ? 7 : 0), stu.id, undefined, undefined, clean(q.goal, 40).replace(/^[=+]+/, ""));
      return { ok: true, rec: deskRecord(stu) };
    }
  } finally { lock.releaseLock(); }
  return { ok: false, err: "action" };
}
function checkPin(stu, pin) {
  if (!/^\d{4}$/.test(stu.pin)) return "nopin";
  const c = CacheService.getScriptCache(), k = "pin_" + stu.id, n = Number(c.get(k) || 0);
  if (n >= 5) return "pinlock";
  if (String(pin) === stu.pin) { if (n) c.remove(k); return ""; }
  c.put(k, String(n + 1), 60); return n + 1 >= 5 ? "pinlock" : "pin";
}
function dowNow() { return Number(Utilities.formatDate(shifted(), TZ, "u")); }                     // 1=월 … 7=일
function mondayKey(add) { return Utilities.formatDate(new Date(shifted().getTime() + ((add || 0) + 1 - dowNow()) * 86400000), TZ, "yyyy-MM-dd"); }
function deskState() {
  const d = today(), log = logFor([d])[d] || {}, stu = students(), ids = new Set(stu.map(s => s.id)), day = "월화수목금토일"[dowNow() - 1];
  let total = 0, now = 0;
  rows(sheet("출결"), NC).forEach(r => {
    if (!ids.has(r[1]) || (d >= START && r[0] < START)) return;
    const n = String(r[7] || "").split("O").length - 1; total += n; if (r[0] === d) now += n;
  });
  return { date: d, ms: Date.now(), stars: { now, total }, desks: stu.map(s => {
    const x = log[s.id] || {}, sc = schedOn(s, d).split(",").find(p => p[0] === day);
    return { id: s.id, name: s.name, in: x.in || "", out: x.out || "", away: /-$/.test(x.outing || ""), rest: !!(x.exc && !x.in), sched: sc ? sc.slice(1) : "" };
  }) };
}
function deskRecord(stu) {
  const d = today(), r = record(stu), wk = mondayKey(0), nx = mondayKey(7);
  if (d >= START) Object.keys(r.days).forEach(k => { if (k < START) delete r.days[k]; });
  let goal = "", nextGoal = "", note = "", noteWk = "";
  weekRows().forEach(w => {
    if (w[1] !== stu.id) return;
    if (w[0] === wk) goal = w[4] || ""; if (w[0] === nx) nextGoal = w[4] || "";
    if (w[5] && w[0] <= wk && w[0] >= noteWk) { note = w[5]; noteWk = w[0]; }
  });
  return { id: stu.id, name: stu.name, asOf: d, monday: wk, days: r.days, books: stu.books, prog: r.prog[wk] || [], done: r.done, goal, nextGoal, note };
}
/** 등원·하원·외출 칸을 고친다. 이미 그 상태면(선생님이 먼저 눌렀거나 두 번 눌림) 그대로 둔다. 시각은 구글 서버 시각. */
function deskAct(stu, kind) {
  const sh = sheet("출결"), d = today(), t = nowHM(), c = CacheService.getScriptCache(), uk = "undo_" + stu.id;
  const cur = (logFor([d])[d] || {})[stu.id] || {}, b = { in: cur.in || "", out: cur.out || "", outing: cur.outing || "" }, a = { ...b };
  const away = /-$/.test(b.outing), add = s => { a.outing = (b.outing ? b.outing + "," : "") + s; };
  if (kind === "undo") {
    const u = JSON.parse(c.get(uk) || "null");
    if (!u || u.d !== d || JSON.stringify(u.a) !== JSON.stringify(b)) return "undo";       // 그 사이 다른 기록이 생겼으면 되돌리지 않음
    c.remove(uk); writeDesk(sh, stu.id, u.b);
    findLogRows(d, stu.id).reverse().forEach(r => { if (!sh.getRange(r, 4, 1, NC - 3).getValues()[0].some(v => v !== "")) sh.deleteRow(r); });
    return "";
  }
  if (kind === "in") { if (b.in) return ""; a.in = t; }
  else if (kind === "go") { if (away) return ""; if (!b.in || b.out) return "state"; add(t + "-"); }
  else if (kind === "back") { if (!away) return b.in && !b.out ? "" : "state"; a.outing = b.outing + t; }
  else if (kind === "out") { if (b.out) return ""; if (!b.in || away) return "state"; a.out = t; }
  else if (kind === "again") { if (!b.out) return b.in ? "" : "state"; add(b.out + "-" + t); a.out = ""; }
  else return "action";
  writeDesk(sh, stu.id, a);
  c.put(uk, JSON.stringify({ d, b, a }), 60);
  return "";
}
function writeDesk(sh, id, v) {
  const r = ensureLogRow(id);
  [[4, v.in], [5, v.out], [FIELD.outing, v.outing]].forEach(([col, x]) => { const c = sh.getRange(r, col); c.setNumberFormat("@"); c.setValue(x); });
}

/* ── 동의서·규약 서약서 온라인 서명 (/doksu/sign/) ─────────────────────────
   d_open: 열쇠가 맞는 학생의 이름과, 이미 서명했으면 그 내용. 등록된 학부모 번호는 보내지 않는다.
   d_sign: 한 번만 저장된다. 고치려면 관리 화면에서 지우고 새 주소로 다시 받는다. */
const DOC_VER = { "2027-01-01": 1 };          // 화면(sign/index.html)의 문서 판. 글을 바꾸면 화면과 여기에 새 판을 더한다
const GRADES = ["중1", "중2", "중3", "고1", "고2", "고3"];
function newKey() { return Utilities.getUuid().replace(/-/g, ""); }
function stamp() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm"); }
function safe(s, n) { return clean(s, n).replace(/^[=+@-]+/, ""); }                             // 시트가 수식으로 읽지 않게
function putRow(tab, row, vals) {              // 한 줄을 통째로 쓴다. 모자란 칸은 빈칸
  const w = HEAD[tab].length, v = vals.slice(); while (v.length < w) v.push("");
  const rg = sheet(tab).getRange(row, 1, 1, w); rg.setNumberFormat("@"); rg.setValues([v]);
}
function docRows() {
  return rows(sheet("서류"), HEAD["서류"].length).map((r, i) => ({ row: i + 2, id: r[0], name: r[1], key: r[2], at: r[3], ver: r[4], school: r[5], grade: r[6],
    parent: r[7], tel: r[8], priv: r[9], photo: r[10], vows: r[11], ssig: r[12], psig: r[13], note: r[14] })).filter(d => d.id);
}
function docList() {
  const have = {}; docRows().forEach(d => { have[d.id] = d; });
  let next = sheet("서류").getLastRow() + 1; const maps = mapRows();
  return students().map(s => {
    let d = have[s.id];
    if (!d) { d = { id: s.id, key: newKey(), at: "" }; putRow("서류", next++, [s.id, s.name, d.key]); }
    return { id: s.id, name: s.name, phones: s.phones, key: d.key, at: d.at || "", old: !!d.at && !DOC_VER[d.ver], school: d.school || "", grade: d.grade || "", parent: d.parent || "", tel: d.tel || "", photo: d.photo || "", vows: d.vows || "", note: d.note || "", map: maps[s.id] ? { at: maps[s.id].at, fixed: maps[s.id].fixed } : null };
  });
}
function docPublic(q) {
  const k = String(q.k || ""), cache = CacheService.getScriptCache(), bad = Number(cache.get("dfails") || 0);
  if (bad >= 30) return { ok: false, err: "locked" };
  const find = () => { const d = /^[0-9a-f]{32}$/.test(k) ? docRows().find(x => x.key === k) : null, s = d && students().find(x => x.id === d.id); return s ? { ...d, name: s.name } : null; };
  let d = find();
  if (!d) { cache.put("dfails", String(bad + 1), 600); return { ok: false, err: "key" }; }
  if (q.action === "d_open") return docView(d);
  if (q.action === "d_map" || q.action === "d_mapsave") return docMap(q, d, find);
  if (q.action !== "d_sign") return { ok: false, err: "action" };
  const school = safe(q.school, 20), parent = safe(q.parent, 20), tel = digits(q.tel), ver = String(q.ver);
  const vows = (Array.isArray(q.vows) ? q.vows : []).slice(0, 5).map(v => safe(v, 60).replace(/ \/ /g, " ")).filter(Boolean);
  const sigOk = v => typeof v === "string" && v.length >= 20 && v.length <= 20000 && /^\d{1,3},\d{1,3}([ ;]\d{1,3},\d{1,3})*$/.test(v);
  if (!DOC_VER[ver]) return { ok: false, err: "ver" };
  if (!school || !parent || tel.length < 10 || GRADES.indexOf(q.grade) < 0 || !vows.length) return { ok: false, err: "form" };
  if (q.rules !== true || q.pledge !== true || q.priv !== "Y" || !/^[YN]$/.test(String(q.photo))) return { ok: false, err: "form" };
  if (!sigOk(q.ssig) || !sigOk(q.psig)) return { ok: false, err: "sig" };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    d = find(); if (!d) return { ok: false, err: "key" };
    if (d.at) return { ok: false, err: "signed" };
    putRow("서류", d.row, [d.id, d.name, d.key, stamp(), ver, school, q.grade, parent, tel, "Y", q.photo, vows.join(" / "), q.ssig, q.psig]);
    SpreadsheetApp.flush();
    return docView(find());
  } finally { lock.releaseLock(); }
}
function docView(d) {
  const o = { ok: true, name: d.name };
  if (d.at) o.signed = { at: d.at, ver: d.ver, school: d.school, grade: d.grade, parent: d.parent, tel: d.tel, photo: d.photo, vows: d.vows.split(" / "), ssig: d.ssig, psig: d.psig };
  return o;
}

/* ── 나의 방학 지도 (/doksu/map/) ──
   d_map · d_mapsave: 학생이 서류 열쇠로 자기 지도를 읽고 쓴다. 개인정보 동의(서명)를 마친 뒤에만, 확정 전까지만. */
function docMap(q, d, find) {
  if (!d.at) return { ok: false, err: "unsigned" };
  const view = () => ({ ok: true, students: [mapView(students().find(x => x.id === d.id), mapRows()[d.id])] });
  if (q.action === "d_map") return view();
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const n = find(); if (!n || !n.at) return { ok: false, err: "key" };
    mapSave({ id: n.id, rev: q.rev, force: q.force === true, sched: q.sched, names: q.names, books: q.books, lad: q.lad, line: q.line }, true);
    SpreadsheetApp.flush(); return view();
  } finally { lock.releaseLock(); }
}
function parseJ(s) { try { const v = JSON.parse(s || "[]"); return Array.isArray(v) ? v : []; } catch (e) { return []; } }
function mapRows() {
  const m = {}; rows(sheet("지도"), HEAD["지도"].length).forEach((r, i) => { if (r[0]) m[r[0]] = { row: i + 2, books: parseJ(r[2]), lad: parseJ(r[3]), line: r[4], at: r[5], fixed: r[6], sched: r[7], names: r[8] }; });
  return m;
}
/** 확정 전에는 초안(지도 탭), 확정 뒤에는 학생 탭의 책·학원시간표를 보여 준다 */
function mapView(s, m) {
  const draft = m && !m.fixed && m.names;
  return { id: s.id, name: s.name, sched: draft ? m.sched : s.sched, weeks: s.weeks, books: draft ? parseJ(m.names) : s.books, map: m ? { books: m.books, lad: m.lad, line: m.line, at: m.at, fixed: m.fixed } : null };
}
function mapState() { const m = mapRows(); return { students: students().map(s => mapView(s, m[s.id])) }; }
/** q.rev = 화면이 불러온 "고친때". 그 사이 다른 기기에서 고쳤으면 stale (q.force면 덮어씀). 확정(q.fix)과 확정 풀기(q.fix === false)는 선생님만 */
function mapSave(q, byStudent) {
  const s = students().find(x => x.id === q.id); if (!s) throw new Error("학생을 찾지 못했습니다.");
  const m = mapRows()[s.id];
  if (byStudent && m && m.fixed) throw new Error("fixed");
  if (!q.force && String(q.rev || "") !== (m ? m.at : "")) throw new Error("stale");
  const four = [0, 1, 2, 3], B = q.books || [], L = q.lad || [];
  const books = four.map(i => { const b = B[i] || {}; return { s: /^[국수영과사]$/.test(b.s) ? b.s : "", t: clean(b.t, 20), d: clean(b.d, 20), e: /^[1-8]$/.test(String(b.e)) ? String(b.e) : "" }; });
  const lad = four.map(i => [0, 1, 2, 3, 4, 5, 6, 7].map(w => clean((L[i] || [])[w], 24)));
  const names = four.map(i => safe((q.names || [])[i], 20).replace(/\//g, "·")), sched = cleanSched(q.sched);
  const now = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm:ss");
  const fixed = byStudent || q.fix === false ? "" : q.fix === true ? now : m ? m.fixed : "";
  if (fixed) {                                 // 확정한 것만 출결·주간 리포트·학부모 리포트가 쓰는 학생 탭에 넣는다
    setStudentCell(s.id, 5, sched);
    setStudentCell(s.id, SCOL.books, names.join(" / ").replace(/( \/ )+$/, ""));
  }
  putRow("지도", m ? m.row : sheet("지도").getLastRow() + 1, [s.id, s.name, JSON.stringify(books), JSON.stringify(lad), safe(q.line, 60), now, fixed, sched, JSON.stringify(names)]);
}

/* ───── 상점·벌점 (2027-01-01 원장님 확정) ─────
   남은 벌점·경고 계산은 관리 화면 ptSum이 한다. 여기서는 기록만. 하루에 한 번뿐인 것(once: d)과 한 주에 한 번뿐인 것(once: w), 칭찬은 한 주 2번까지 */
const PT = {
  late: ["지각", -3, "d"], warn: ["주의", -3], plan: ["플래너 미제출", -5, "d"], phone: ["휴대폰 미제출·몰래 사용", -10], absent: ["연락 없는 결석", -10, "d"], leave: ["허락 없는 외출", -10], lie: ["거짓 기록", -10],
  m_att: ["한 주 결석·지각 없음", 2, "w"], m_plan: ["한 주 플래너 모두 제출", 2, "w"], m_prog: ["이번 주 목표 모두 도착", 2, "w"], m_book: ["책 한 권 끝냄", 3], m_good: ["선생님 칭찬", 1]
};
function ptList() {
  const sh = book().getSheetByName("상벌점"); if (!sh) return [];
  return rows(sh, HEAD["상벌점"].length).map((r, i) => ({ row: i + 2, no: r[0], d: r[1], id: r[2], k: r[5], t: r[6], p: Number(r[7]) || 0, memo: r[8], at: r[9] })).filter(x => x.no);
}
function monOf(d) { const t = new Date(d + "T00:00:00Z"); return new Date(t.getTime() - ((t.getUTCDay() + 6) % 7) * 86400000).toISOString().slice(0, 10); }
function ptAdd(items) {
  const have = ptList(), stu = {}, sh = sheet("상벌점"); let n = 0;
  students().forEach(s => { stu[s.id] = s; });
  items.forEach(x => { if (!stu[x.id] || !PT[x.k] || !/^\d{4}-\d{2}-\d{2}$/.test(String(x.d)) || x.d > today()) throw new Error("학생·날짜·까닭을 확인해 주세요."); });
  items.forEach(x => {
    const t = PT[x.k], same = have.filter(h => h.id === x.id && h.k === x.k), wk = monOf(x.d);
    if (t[2] === "d" && same.some(h => h.d === x.d)) return;
    if (t[2] === "w" && same.some(h => monOf(h.d) === wk)) return;
    if (x.k === "m_good" && same.filter(h => monOf(h.d) === wk).length >= 2) return;
    putRow("상벌점", sh.getLastRow() + 1, [Utilities.getUuid().slice(0, 8), x.d, x.id, stu[x.id].name, t[1] < 0 ? "벌점" : "상점", x.k, t[0], String(Math.abs(t[1])), safe(x.memo, 80), stamp()]);
    have.push({ id: x.id, k: x.k, d: x.d }); n++;
  });
  return n;
}

/* ───── 오늘의 한 장: 손으로 써서 낸 것을 옮겨 적은 기록 ───── */
const MARK = { O: "○", H: "△", X: "✕" };
function pageRows() { return rows(sheet("한장"), HEAD["한장"].length); }
function pageState() {
  const cut = s => { const v = String(s || "").split(" / "); while (v.length < 7) v.push(""); return v.slice(0, 7); };
  const back = { "○": "O", "△": "H", "✕": "X" };
  return { ...mapState(), pages: pageRows().filter(r => r[0] && r[1]).map(r => ({ d: r[0], id: r[1], miss: r[3] === "미제출" ? 1 : 0, book: cut(r[4]), subj: cut(r[5]), amt: cut(r[6]),
    res: cut(r[7]).map(v => back[v] || ""), focus: r[8], best: r[9], bad: r[10] ? r[10].split(", ") : [], etc: r[11], left: r[12], next: r[13] })) };
}
function pageSave(q) {
  const s = students().find(x => x.id === q.id), d = String(q.d || ""), p = q.p || {};
  if (!s) throw new Error("학생을 찾지 못했습니다.");
  if (!/^2027-0[12]-\d{2}$/.test(d)) throw new Error("날짜를 확인해 주세요.");
  const at = pageRows().findIndex(r => r[0] === d && r[1] === s.id), sh = sheet("한장");
  if (q.del) { if (at >= 0) sh.deleteRow(at + 2); return; }
  const seven = (a, f) => { const v = [0, 1, 2, 3, 4, 5, 6].map(i => f(String((a || [])[i] || ""))); return v.some(Boolean) ? v.join(" / ") : ""; };
  const pick = (v, re) => re.test(String(v || "")) ? String(v) : "", bad = ["휴대폰 생각", "졸음", "어려운 문제", "딴생각", "없음"];
  const vals = p.miss ? ["미제출"] : ["제출", seven(p.book, v => pick(v, /^[A-E]$/)), seven(p.subj, v => pick(v, /^[국수영과사]$/)), seven(p.amt, v => safe(v, 40).replace(/\//g, "·")), seven(p.res, v => MARK[v] || ""),
    pick(p.focus, /^[1-5]$/), pick(p.best, /^[1-7]$/), bad.filter(b => (p.bad || []).indexOf(b) >= 0).join(", "), safe(p.etc, 40), pick(p.left, /^([1-7]|금)$/), safe(p.next, 60)];
  while (vals.length < 11) vals.push("");
  putRow("한장", at >= 0 ? at + 2 : sh.getLastRow() + 1, [d, s.id, s.name].concat(vals, stamp()));
}
