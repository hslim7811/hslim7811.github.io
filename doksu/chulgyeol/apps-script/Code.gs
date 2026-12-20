/**
 * 독수공방 출결 문자 — 구글 시트 저장용 Apps Script
 * 페이지: https://hslim7811.github.io/doksu/chulgyeol/
 *
 * 시트 탭 3개를 씁니다 (setup 실행 시 자동 생성).
 *   학생: id | 이름 | 번호1 | 번호2        (행 순서 = 화면 순서)
 *   출결: 날짜 | id | 이름 | 등원 | 하원 | 미등원
 *   설정: 이름 | 값                        (문자 문구)
 *
 * 선생님코드는 코드에 쓰지 않고 [프로젝트 설정 → 스크립트 속성]에 TEACHER_CODE 로 넣습니다.
 */

const TZ = "Asia/Seoul";
const DEF = {
  in:  "[독수공방] {이름} 학생 {시각} 등원했습니다.",
  out: "[독수공방] {이름} 학생 {시각} 하원했습니다. 오늘 플래너 확인을 마쳤습니다.",
  abs: "[독수공방] {이름} 학생이 {시각} 현재 등원하지 않았습니다. 확인 부탁드립니다."
};

/** 처음 한 번만 실행: 시트 탭과 머리글을 만듭니다. */
function setup() {
  const ss = book();
  const make = (name, head) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(head);
    sh.getRange("A:Z").setNumberFormat("@");   // 번호 앞의 0이 사라지지 않게 글자로 저장
    sh.setFrozenRows(1);
    return sh;
  };
  make("학생", ["id", "이름", "번호1", "번호2"]);
  make("출결", ["날짜", "id", "이름", "등원", "하원", "미등원"]);
  const st = make("설정", ["이름", "값"]);
  if (st.getLastRow() === 1) st.getRange(2, 1, 3, 2).setValues([["tpl_in", DEF.in], ["tpl_out", DEF.out], ["tpl_abs", DEF.abs]]);
  const first = ss.getSheetByName("시트1") || ss.getSheetByName("Sheet1");
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  if (!PropertiesService.getScriptProperties().getProperty("TEACHER_CODE"))
    Logger.log("아직 선생님코드가 없습니다. 프로젝트 설정 → 스크립트 속성에 TEACHER_CODE 를 추가하세요.");
  else Logger.log("준비 완료");
}

function doGet() { return json({ ok: true, app: "doksu-attendance" }); }

function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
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
function rows(sh) {
  const n = sh.getLastRow(); if (n < 2) return [];
  const rg = sh.getRange(2, 1, n - 1, sh.getLastColumn()), v = rg.getValues(), d = rg.getDisplayValues();
  return v.map((r, i) => r.map((x, j) => cellStr(x, d[i][j])));
}

function students() { return rows(sheet("학생")).filter(r => r[0]).map(r => ({ id: r[0], name: r[1], phones: [r[2], r[3]].filter(Boolean) })); }
function findStudentRow(id) { const r = rows(sheet("학생")); for (let i = 0; i < r.length; i++) if (r[i][0] === id) return i + 2; return -1; }

function tpl() {
  const t = { ...DEF };
  rows(sheet("설정")).forEach(r => { if (r[0] === "tpl_in") t.in = r[1]; if (r[0] === "tpl_out") t.out = r[1]; if (r[0] === "tpl_abs") t.abs = r[1]; });
  return t;
}

// 같은 날 같은 학생 줄이 여러 개여도(예전 오류로 생긴 중복) 한 줄처럼 합쳐서 본다: 칸마다 먼저 적힌 시각
function todayLog() {
  const d = today(), log = {};
  rows(sheet("출결")).forEach(r => {
    if (r[0] !== d) return;
    const L = log[r[1]] || (log[r[1]] = { in: "", out: "", abs: "" });
    if (!L.in) L.in = r[3]; if (!L.out) L.out = r[4]; if (!L.abs) L.abs = r[5];
  });
  return log;
}
function findLogRow(d, id) { const r = rows(sheet("출결")); for (let i = 0; i < r.length; i++) if (r[i][0] === d && r[i][1] === id) return i + 2; return -1; }
function findLogRows(d, id) { const out = []; rows(sheet("출결")).forEach((r, i) => { if (r[0] === d && r[1] === id) out.push(i + 2); }); return out; }

function state() { return { date: today(), students: students(), log: todayLog(), tpl: tpl() }; }

function handle(q) {
  const a = q.action;
  if (a === "load") return state();

  if (a === "add" || a === "edit") {
    const name = clean(q.name, 20), phones = (q.phones || []).map(digits).filter(p => p.length >= 10).slice(0, 2);
    if (!name || !phones.length) throw new Error("이름과 번호를 확인해 주세요.");
    const vals = [name, phones[0] || "", phones[1] || ""];
    if (a === "add") sheet("학생").appendRow([Utilities.getUuid().slice(0, 8)].concat(vals));
    else { const r = findStudentRow(q.id); if (r < 0) throw new Error("학생을 찾지 못했습니다."); sheet("학생").getRange(r, 2, 1, 3).setValues([vals]); }
    return state();
  }

  if (a === "del") { const r = findStudentRow(q.id); if (r > 0) sheet("학생").deleteRow(r); return state(); }

  if (a === "up") {
    const r = findStudentRow(q.id), sh = sheet("학생");
    if (r > 2) { const A = sh.getRange(r - 1, 1, 1, 4), B = sh.getRange(r, 1, 1, 4), av = A.getValues(); A.setValues(B.getValues()); B.setValues(av); }
    return state();
  }

  if (a === "mark") {
    const kind = { in: 4, out: 5, abs: 6 }[q.kind]; if (!kind) throw new Error("kind");
    const stu = students().find(s => s.id === q.id); if (!stu) throw new Error("학생을 찾지 못했습니다.");
    const d = today(), sh = sheet("출결");
    let r = findLogRow(d, q.id);
    if (r < 0) { r = sh.getLastRow() + 1; const nr = sh.getRange(r, 1, 1, 6); nr.setNumberFormat("@"); nr.setValues([[d, q.id, stu.name, "", "", ""]]); }
    const cell = sh.getRange(r, kind);
    cell.setNumberFormat("@");
    if (!cell.getValue()) cell.setValue(hm(q.time));        // 다른 기기에서 먼저 눌렀으면 그 시각 유지
    return state();
  }

  if (a === "undo") {
    const L = todayLog()[q.id];
    if (L) {
      const col = L.out ? 5 : L.in ? 4 : L.abs ? 6 : 0, sh = sheet("출결");
      findLogRows(today(), q.id).reverse().forEach(r => {          // 아래 줄부터: 지워도 위 줄 번호가 안 바뀜
        if (col) sh.getRange(r, col).setValue("");
        if (!sh.getRange(r, 4, 1, 3).getValues()[0].some(v => v !== "")) sh.deleteRow(r);
      });
    }
    return state();
  }

  if (a === "tpl") {
    const t = q.tpl || {}, st = sheet("설정");
    st.getRange(2, 1, 3, 2).setValues([["tpl_in", clean(t.in, 300) || DEF.in], ["tpl_out", clean(t.out, 300) || DEF.out], ["tpl_abs", clean(t.abs, 300) || DEF.abs]]);
    return state();
  }

  if (a === "history") return { rows: rows(sheet("출결")).map(r => r.slice(0, 6)) };

  if (a === "import") {                       // 이 기기에만 저장돼 있던 학생을 시트로 옮기기 (같은 이름은 건너뜀)
    const have = new Set(students().map(s => s.name));
    (q.students || []).forEach(s => {
      const name = clean(s.name, 20), phones = (s.phones || []).map(digits).filter(p => p.length >= 10);
      if (name && phones.length && !have.has(name)) { sheet("학생").appendRow([Utilities.getUuid().slice(0, 8), name, phones[0], phones[1] || ""]); have.add(name); }
    });
    return state();
  }

  throw new Error("unknown action");
}
