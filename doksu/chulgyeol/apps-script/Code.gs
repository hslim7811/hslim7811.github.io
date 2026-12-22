/**
 * 독수공방 출결·학습 관리 — 구글 시트 저장용 Apps Script
 * 페이지: https://hslim7811.github.io/doksu/chulgyeol/
 *
 * 시트 탭 4개를 씁니다 (setup 실행 시 자동 생성, 예전 시트는 load 때 머리글이 늘어나고 없는 탭은 만들어짐).
 *   학생: id | 이름 | 번호1 | 번호2 | 학원시간표 | 목표달성 | 책 | 끝낸책 | 열쇠     (행 순서 = 화면 순서)
 *         학원시간표 예: "월34,수5" = 월요일 3·4교시, 수요일 5교시는 다른 학원
 *         목표달성: 3기까지 쓰던 칸 (4기부터 쓰지 않음)
 *         책: 방학 지도의 책 A~D 이름을 " / "로 이은 것. 끝낸책: 끝까지 마친 책 수 (시상 "성장")
 *         열쇠: 학부모 리포트 주소(/doksu/report/?k=열쇠)의 비밀 열쇠. 새로 만들면 예전 주소는 열리지 않음
 *   주간: 주 | id | 진도 | 한마디     (주 = 그 주 월요일 "2027-01-04", 진도 = "ok,near,late," 책 A~D 순서)
 *   출결: 날짜 | id | 이름 | 등원 | 하원 | 미등원 | 휴대폰 | 교시 | 플래너 | 외출 | 결석연락 | 메모
 *         교시: 7글자. O 자리에 있음 · H 다른 학원(시간표) · X 자리에 없음 · - 아직 체크 안 함
 *         외출: "14:10-15:30,16:00-" (끝 시각이 없으면 지금 외출 중)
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
  "학생": ["id", "이름", "번호1", "번호2", "학원시간표", "목표달성", "책", "끝낸책", "열쇠"],
  "출결": ["날짜", "id", "이름", "등원", "하원", "미등원", "휴대폰", "교시", "플래너", "외출", "결석연락", "메모"],
  "설정": ["이름", "값"],
  "주간": ["주", "id", "진도", "한마디"]
};
const SCOL = { books: 7, done: 8, key: 9 };   // 학생 탭 칸 번호
const NC = HEAD["출결"].length;   // 12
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
function today() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd"); }
function nowHM() { return Utilities.formatDate(new Date(), TZ, "HH:mm"); }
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
  return rows(sheet("학생"), HEAD["학생"].length).filter(r => r[0]).map(r => ({
    id: r[0], name: r[1], phones: [r[2], r[3]].filter(Boolean), sched: r[4] || "", goal: r[5] || "",
    books: splitBooks(r[6]), done: r[7] === "" || r[7] == null ? "" : String(r[7]), key: r[8] || ""
  }));
}
function splitBooks(s) { const b = String(s || "").split(" / "); while (b.length < 4) b.push(""); return b.slice(0, 4); }
function setStudentCell(id, col, v) {
  const r = findStudentRow(id); if (r < 0) throw new Error("학생을 찾지 못했습니다.");
  const c = sheet("학생").getRange(r, col); c.setNumberFormat("@"); c.setValue(v);
}
const PROG_OK = { ok: 1, near: 1, late: 1 };
function weekRows() { return rows(sheet("주간"), HEAD["주간"].length).filter(r => r[0] && r[1]); }
function setWeek(wk, id, prog, memo) {      // 그 주·그 학생 줄을 찾아 고치고, 없으면 만든다. 값이 undefined면 그 칸은 그대로
  const sh = sheet("주간"), r = weekRows(); let row = -1;
  for (let i = 0; i < r.length; i++) if (r[i][0] === wk && r[i][1] === id) { row = i + 2; break; }
  if (row < 0) { row = sh.getLastRow() + 1; const nr = sh.getRange(row, 1, 1, 4); nr.setNumberFormat("@"); nr.setValues([[wk, id, "", ""]]); }
  if (prog !== undefined) sh.getRange(row, 3).setValue(prog);
  if (memo !== undefined) sh.getRange(row, 4).setValue(memo);
}

/** 학부모 리포트: 열쇠가 맞는 학생 한 명의 기록만 돌려준다. 번호·학원시간표·메모는 보내지 않는다. */
function report(q) {
  const k = String(q.k || "");
  const cache = CacheService.getScriptCache(), bad = Number(cache.get("rfails") || 0);
  if (bad >= 30) return { ok: false, err: "locked" };                    // 틀린 열쇠가 10분에 30번 넘으면 잠시 잠금
  const stu = /^[0-9a-f]{32}$/.test(k) ? students().find(s => s.key === k) : null;
  if (!stu) { cache.put("rfails", String(bad + 1), 600); return { ok: false, err: "key" }; }
  const all = rows(sheet("출결"), NC), opDates = new Set(), mine = {};
  all.forEach(r => { if (r[0] && r[3]) opDates.add(r[0]); if (r[1] === stu.id) { const x = rec(r), c = mine[r[0]]; if (!c) mine[r[0]] = x; else Object.keys(x).forEach(f => { if (!c[f]) c[f] = x[f]; }); } });
  const days = {};
  opDates.forEach(d => {
    const x = mine[d];
    if (x && x.in) days[d] = { in: x.in, out: x.out, per: x.per, plan: x.plan ? 1 : 0 };
    else days[d] = { abs: x && x.exc ? "결석 (보호자 연락 받음)" : "결석" };
  });
  const prog = {}, memos = {};
  weekRows().forEach(r => { if (r[1] !== stu.id) return; if (r[2]) prog[r[0]] = String(r[2]).split(",").map(v => PROG_OK[v] ? v : ""); if (r[3]) memos[r[0]] = r[3]; });
  return { ok: true, name: stu.name, asOf: today(), days, books: stu.books, prog, memos, done: Number(stu.done) || 0 };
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
  const now = new Date(), out = [];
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
    if (a === "add") sheet("학생").appendRow([Utilities.getUuid().slice(0, 8)].concat(vals));
    else { const r = findStudentRow(q.id); if (r < 0) throw new Error("학생을 찾지 못했습니다."); sheet("학생").getRange(r, 2, 1, 5).setValues([vals]); }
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
    if ((q.field === "phone" || q.field === "plan" || q.field === "exc") && v) v = hm(v);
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

  if (a === "history") return { students: students(), rows: rows(sheet("출결"), NC).map(r => r.slice(0, NC)), weeks: weekRows().map(r => r.slice(0, 4)) };

  // 주간 리포트·시상 (4기): 책 이름, 끝낸 책 수, 주별 진도·한마디, 학부모 리포트 열쇠
  if (a === "books") { setStudentCell(q.id, SCOL.books, (q.books || []).slice(0, 4).map(b => clean(b, 20).replace(/\//g, "·")).join(" / ").replace(/( \/ )+$/, "")); return {}; }
  if (a === "done") { const n = String(q.done); setStudentCell(q.id, SCOL.done, /^[0-4]$/.test(n) ? n : ""); return {}; }
  if (a === "week") {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(q.wk))) throw new Error("주");
    if (findStudentRow(q.id) < 0) throw new Error("학생을 찾지 못했습니다.");
    const prog = q.prog === undefined ? undefined : (q.prog || []).slice(0, 4).map(v => PROG_OK[v] ? v : "").join(",");
    setWeek(String(q.wk), q.id, prog, q.memo === undefined ? undefined : clean(q.memo, 300));
    return {};
  }
  if (a === "key") {                          // 리포트 열쇠 만들기(없을 때) · 새로 바꾸기(renew)
    const s = students().find(x => x.id === q.id); if (!s) throw new Error("학생을 찾지 못했습니다.");
    let k = s.key;
    if (!k || q.renew) { k = Utilities.getUuid().replace(/-/g, ""); setStudentCell(q.id, SCOL.key, k); }
    return { key: k };
  }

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
