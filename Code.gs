/**
 * 해운대중학교 더 슬기로운 중학생활 · 학습지 제출함 (Google Apps Script)
 * 이 시트를 '사본 만들기' 한 뒤, 확장 프로그램 → Apps Script → 배포 → 새 배포 → 웹 앱
 *   - 다음 사용자 인증 정보로 실행: 나 / 액세스 권한: 모든 사용자
 * - '설정' 탭 B1 : 오늘 학생에게 공개할 차시 번호 (0이면 닫힘)
 * - '설정' 탭 B2 : 교사 키 (교사 화면 연결용, 다른 사람에게 알려 주지 마세요)
 * - '설정' 탭 B3 : 완료한 차시 목록
 * - 각 차시 탭의 '✏️ 활동N 다시' 체크박스를 체크하면 학생에게 그 활동을 다시 쓰라는 안내가 갑니다.
 * - '명렬표' 탭: A열 학번(5자리), B열 이름. 비어 있으면 명렬표 확인을 하지 않습니다.
 *   1반~9반을 한꺼번에 붙여 넣으면 학생 학번 확인·미제출자 확인이 켜집니다. 전학생은 교사 화면에서 한 명씩 추가할 수 있습니다.
 * - 각 차시 탭은 제출할 때마다 학번 오름차순으로 자동 정렬됩니다.
 * - 학생이 제출하면 '💬 피드백' 칸과 '📨 보내기' 체크박스가 생깁니다.
 *   메뉴 '📘 슬기로운 중학생활 → 🌱 AI 피드백 채우기'로 =AI() 피드백을 만들거나 직접 쓴 뒤, '📨 보내기'를 체크하면 학생에게 보입니다.
 *   (AI 함수는 구글 시트 AI 함수를 쓸 수 있는 계정만. '설정' 탭 B4 AI 지시문으로 말투를 바꿀 수 있습니다.)
 */

const FB = "선생님 피드백", AI = "🌱 AI 응원";          // 예전 칸 이름 (예전 탭 호환)
const FB2 = "💬 피드백", SEND = "📨 보내기", CHK = "✅ 확인 완료";            // 새 칸: AI 또는 선생님이 쓴 피드백 + 보내기 체크
// 피드백 칸 위치 정보
function fbCols_(h) {
  const f2 = h.indexOf(FB2), sd = h.indexOf(SEND);
  if (f2 >= 0) return { neu: true, f: f2, s: sd, end: Math.max(f2, sd, h.indexOf(CHK)) };
  const fi = h.indexOf(FB), ai = h.indexOf(AI);
  return { neu: false, fi: fi, ai: ai, f: ai >= 0 ? ai : fi, end: Math.max(fi, ai) };
}
// 한 행의 피드백 { text, sent } – 새 탭은 '보내기' 체크해야 학생에게 감
function fbOf_(fc, row) {
  if (fc.neu) return { text: aiText_(row[fc.f]), sent: fc.s >= 0 && isOn_(row[fc.s]) };
  const t = [fc.ai >= 0 ? aiText_(row[fc.ai]) : "", fc.fi >= 0 ? String(row[fc.fi] || "").trim() : ""].filter(String).join("\n");
  return { text: t, sent: !!t };
}
// 예전 기본 지시문 (이 문구가 지시문 칸에 그대로 있으면 새 기본 지시문으로 자동 교체)
const OLD_PROMPTS = [
  "중학생이 쓴 학습지 답이야. 잘한 점을 구체적으로 짚어서 칭찬하고 응원하는 말을 2문장으로, 친근한 존댓말로 써 줘. 점수, 평가, 지적은 하지 마.",
  "너는 중학교 1학년 담임 선생님이야. 학생이 쓴 학습지 답을 읽고 학생에게 직접 말하듯 1~2문장으로 짧게 칭찬해 줘. 학생이 쓴 내용 중 하나를 콕 집어서 말해 줘. 말투는 친근한 반말로(예: ~했구나!, ~좋다, ~기대할게). 정말 멋져요, 차근차근, 자신감, 훨씬 더 같은 뻔한 말과 과장, 이모지는 쓰지 마. 60자 이내로."
];
const AI_PROMPT = "너는 중학교 1학년 '더 슬기로운 중학생활' 수업을 맡은 선생님이야. 학생이 쓴 학습지 답을 읽고 학생에게 직접 말하듯 1~2문장으로 짧게 칭찬해 줘. 학생이 쓴 내용 중 하나를 콕 집어서 말해 줘. 말투는 친근한 반말로(예: ~했구나!, ~좋다, ~기대할게). 정말 멋져요, 차근차근, 자신감, 훨씬 더 같은 뻔한 말과 과장, 이모지는 쓰지 마. 60자 이내로.";
const REDO_RE = /^✏️ 활동(\d+) 다시$/;
const C = { send: "#DDEBFF", head: "#FFE3D8", key: "#E8E4F7", redo: "#FFF1C9", fb: "#FFF6D9", ai: "#E3F8EF", ans: "#F7F8FB", all: "#E3F8EF" };

// 시트를 열면 위쪽 메뉴에 '📘 슬기로운 중학생활'이 생깁니다.
function onOpen() {
  try { settings_(); } catch (e) {}   // 설정 탭 정리(지시문 최신화·가운데 정렬)
  SpreadsheetApp.getUi().createMenu("📘 슬기로운 중학생활")
    .addItem("🌱 AI 피드백 채우기 (지금 보는 차시 탭)", "fillAI")
    .addItem("👥 명렬표 탭 만들기", "makeRoster")
    .addItem("📋 이 차시 탭에 명단 채우기", "fillRosterMenu")
    .addSeparator()
    .addItem("배포 방법 보기", "showGuide")
    .addItem("설정 탭 만들기", "settings_")
    .addToUi();
}
// 지금 보고 있는 'N차시' 탭에서 비어 있는 '💬 피드백' 칸에 =AI() 수식 넣기
function fillAI() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  if (!/^\d+차시$/.test(sh.getName())) { ui.alert("'1차시', '2차시' 같은 차시 탭을 연 상태에서 눌러 주세요."); return; }
  const h = headers_(sh), fc = fbCols_(h), aic = fc.f;
  if (aic < 0) { ui.alert("이 탭에는 피드백 칸이 없어요."); return; }
  const last = sh.getLastRow(); if (last < 2) { ui.alert("아직 제출한 학생이 없어요."); return; }
  const first = fc.end + 2, lastCol = h.length;          // 피드백 칸들 다음부터 끝까지가 학생 답
  const prompt = String(settings_().getRange("B4").getValue() || AI_PROMPT).replace(/"/g, "'");
  let n = 0;
  for (let r = 2; r <= last; r++) {
    const cell = sh.getRange(r, aic + 1);
    if (cell.getFormula() || String(cell.getValue()).trim()) continue;
    cell.setFormula('=AI("' + prompt + '", ' + colA1_(first) + r + ':' + colA1_(lastCol) + r + ')'); n++;
  }
  ui.alert(n ? n + "명에게 AI 피드백 수식을 넣었어요. 칸에 '생성' 버튼이 보이면 눌러 주세요.\n내용을 확인하고 '📨 보내기'를 체크하면 학생에게 보여요. (고치고 싶으면 칸에 직접 써도 돼요)" : "비어 있는 피드백 칸이 없어요.");
}

function makeRoster() { const sh = rosterSheet_(true); SpreadsheetApp.setActiveSheet(sh); SpreadsheetApp.getUi().alert("'명렬표' 탭의 A열에 학번, B열에 이름을 붙여 넣으세요. (1반~9반 한꺼번에)"); }

function showGuide() {
  SpreadsheetApp.getUi().alert("제출함 배포 방법 (처음 한 번만)",
    "1. 위쪽 메뉴 [확장 프로그램] → [Apps Script]를 엽니다.\n" +
    "2. 오른쪽 위 파란 [배포] → [새 배포]를 누릅니다.\n" +
    "3. 톱니바퀴(유형 선택) → [웹 앱]을 고릅니다.\n" +
    "4. 다음 사용자 인증 정보로 실행: [나] / 액세스 권한: [모든 사용자] → [배포]\n" +
    "5. [액세스 승인] → 내 계정 선택 → (경고가 나오면) [고급] → [이동] → [허용]\n" +
    "6. 나온 '웹 앱 URL'(…/exec)을 복사해 교사 화면 '설정 · 사용 안내'에 붙여 넣고 [저장]을 누릅니다.\n\n" +
    "※ 코드는 이미 들어 있으니 수정하지 않아도 됩니다.",
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function settings_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName("설정");
  if (!sh) {
    sh = ss.insertSheet("설정", 0);
    sh.getRange("A1:B3").setValues([["오늘 공개 차시", 0], ["교사 키", ""], ["완료 차시", ""]]);
    sh.getRange("A1:A3").setFontWeight("bold").setBackground(C.head);
    sh.getRange("A1:B3").setHorizontalAlignment("center").setVerticalAlignment("middle");
    sh.getRange("A5").setValue("B1 숫자를 바꾸면 학생에게 보이는 차시가 바뀝니다. 0이면 아무 차시도 열리지 않습니다.");
    sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 260);
  }
  if (!sh.getRange("A3").getValue()) sh.getRange("A3").setValue("완료 차시").setFontWeight("bold").setBackground(C.head);
  // 예전 구조(A4 'AI 응원 자동' 체크박스 + A5 지시문) → A4 'AI 지시문' 한 줄로 정리
  if (String(sh.getRange("A4").getValue()) === "AI 응원 자동") {
    const old = String(sh.getRange("B5").getValue() || "");
    sh.getRange("A4:B7").clearContent().clearDataValidations().setBackground(null);
    sh.getRange("B4").setValue(old);
  }
  if (!sh.getRange("A4").getValue()) sh.getRange("A4").setValue("AI 지시문").setFontWeight("bold").setBackground(C.ai);
  const b4 = sh.getRange("B4"), cur4 = String(b4.getValue() || "").trim();
  if (!cur4 || OLD_PROMPTS.indexOf(cur4) >= 0 || cur4.indexOf("담임 선생님") >= 0) b4.setValue(AI_PROMPT);
  // 예전 안내 문구(B4 체크 …) 지우기
  for (let r = 5; r <= 9; r++) { const c = sh.getRange(r, 1); if (/B4를 체크|AI 응원 자동/.test(String(c.getValue()))) c.clearContent(); }
  // 모든 칸 가운데 정렬 (가로·세로)
  sh.getRange("A1:B4").setHorizontalAlignment("center").setVerticalAlignment("middle");
  b4.setWrap(true);
  return sh;
}
function doneList_(st) {
  return String(st.getRange("B3").getValue() || "").split(",").map(Number).filter(function (x) { return x > 0; });
}
function isOn_(v) { return v === true || String(v).toUpperCase() === "TRUE"; }
function headers_(sh) { return sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String); }
function redoCols_(h) { const m = {}; h.forEach(function (x, i) { const r = x.match(REDO_RE); if (r) m[Number(r[1])] = i; }); return m; }
const ROSTER = "명렬표";
function rosterSheet_(create) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ROSTER);
  if (!sh && create) {
    sh = ss.insertSheet(ROSTER, Math.min(ss.getNumSheets(), 1));
    sh.getRange("A1:C1").setValues([["학번", "이름", "비고"]]).setFontWeight("bold").setBackground(C.key).setHorizontalAlignment("center");
    sh.setFrozenRows(1); sh.setColumnWidth(1, 90); sh.setColumnWidth(2, 110); sh.setColumnWidth(3, 160);
    sh.getRange("E1").setValue("A열 학번(예: 30205), B열 이름을 1반부터 9반까지 한 번에 붙여 넣으세요. 비어 있으면 명렬표 확인을 하지 않습니다.");
  }
  return sh;
}
// { "30205": "홍길동", ... } 또는 null(명렬표 없음)
function roster_() {
  const sh = rosterSheet_(false); if (!sh || sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues(), m = {};
  v.forEach(function (r) { const id = String(r[0]).replace(/^'/, "").trim(), nm = String(r[1]).trim(); if (/^\d{5}$/.test(id) && nm) m[id] = nm; });
  return Object.keys(m).length ? m : null;
}
function sortRows_(sh) {
  const last = sh.getLastRow(), w = sh.getLastColumn();
  if (last > 2) sh.getRange(2, 1, last - 1, w).sort([{ column: 2, ascending: true }, { column: 1, ascending: true }]);
}
// 학번+이름의 가장 최근 제출 행 번호 (없으면 0)
function latestRow_(sh, sid, nm) {
  const v = sh.getDataRange().getValues(); let row = 0, t = -1;
  for (let r = 1; r < v.length; r++) {
    if (isSub_(v[r]) && String(v[r][1]).replace(/^'/, "") === String(sid) && String(v[r][2]).trim() === String(nm).trim()) {
      const tt = v[r][0] instanceof Date ? v[r][0].getTime() : r; if (tt >= t) { t = tt; row = r + 1; }
    }
  }
  return row;
}
// 제출한 행인지 (명단으로 미리 들어간 '미제출' 행은 아님)
function isSub_(row) { return row[0] instanceof Date || (row[0] !== "" && row[0] !== UNSUB && !isNaN(new Date(row[0]).getTime())); }
const UNSUB = "미제출", C_UN = { bg: "#ECECF1", font: "#9A9AA8" };
// 차시 탭에 명렬표 학생을 학번순으로 전부 넣기 (이미 있는 학번은 건너뜀). 미제출 행은 회색.
function fillRoster_(sh) {
  const ro = roster_(); if (!ro) return 0;
  const h = headers_(sh), last = sh.getLastRow();
  const have = {}; if (last > 1) sh.getRange(2, 2, last - 1, 1).getValues().forEach(function (r) { have[String(r[0]).replace(/^'/, "").trim()] = 1; });
  const add = Object.keys(ro).filter(function (id) { return !have[id]; }).sort();
  if (!add.length) return 0;
  const rows = add.map(function (id) { const r = new Array(h.length).fill(""); r[0] = UNSUB; r[1] = "'" + id; r[2] = ro[id]; return r; });
  const start = last + 1;
  const rg = sh.getRange(start, 1, rows.length, h.length);
  rg.setValues(rows).setBackground(C_UN.bg).setFontColor(C_UN.font).setHorizontalAlignment("center").setVerticalAlignment("middle");
  sortRows_(sh);
  return add.length;
}
// 메뉴: 지금 보는 차시 탭에 명단 채우기
function fillRosterMenu() {
  const ui = SpreadsheetApp.getUi(), sh = SpreadsheetApp.getActiveSheet();
  if (!/^\d+차시$/.test(sh.getName())) { ui.alert("'1차시' 같은 차시 탭을 연 상태에서 눌러 주세요."); return; }
  if (!roster_()) { ui.alert("'명렬표' 탭이 비어 있어요. 먼저 우리 반 학번·이름을 넣어 주세요."); return; }
  const n = fillRoster_(sh); ui.alert(n ? n + "명을 추가했어요. 회색 줄이 아직 안 낸 학생이에요." : "명렬표 학생이 이미 모두 들어 있어요.");
}
function lessonSheets_() { return SpreadsheetApp.getActive().getSheets().filter(function (sh) { return /^\d+차시$/.test(sh.getName()); }); }

// 차시 탭 만들기 (보기 좋게 서식)
function makeSheet_(ss, n, title, nacts, items) {
  const redo = []; for (let i = 1; i <= nacts; i++) redo.push("✏️ 활동" + i + " 다시");
  const head = ["제출 시각", "학번", "이름", "재제출"].concat(redo, [FB2, SEND, CHK], items.map(function (x) { return x[0]; }));
  const sh = ss.insertSheet(n + "차시", Math.min(ss.getNumSheets(), Number(n) + 1));
  const r = sh.getRange(1, 1, 1, head.length);
  r.setValues([head]).setFontWeight("bold").setBackground(C.head).setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
  sh.getRange(1, 1, 1, 4).setBackground(C.key);
  if (nacts) sh.getRange(1, 5, 1, nacts).setBackground(C.redo);
  sh.getRange(1, 5 + nacts).setBackground(C.fb);
  sh.getRange(1, 6 + nacts).setBackground(C.send);
  sh.getRange(1, 7 + nacts).setBackground(C.ai);
  sh.setRowHeight(1, 44);
  sh.setFrozenRows(1); sh.setFrozenColumns(3);
  sh.setColumnWidth(1, 110); sh.setColumnWidth(2, 70); sh.setColumnWidth(3, 80); sh.setColumnWidth(4, 60);
  for (let i = 0; i < nacts; i++) sh.setColumnWidth(5 + i, 80);
  sh.setColumnWidth(5 + nacts, 280); sh.setColumnWidth(6 + nacts, 70); sh.setColumnWidth(7 + nacts, 80);
  for (let c = 8 + nacts; c <= head.length; c++) sh.setColumnWidth(c, 260);
  sh.getRange(1, 1).setNote(n + "차시 · " + (title || ""));
  return sh;
}
function styleRow_(sh, row, h) {
  const all = sh.getRange(row, 1, 1, h.length);
  all.setBackground(null).setFontColor(null);
  all.setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
  sh.getRange(row, 1).setNumberFormat("M/d HH:mm");
  const rc = redoCols_(h);
  Object.keys(rc).forEach(function (k) { const c = sh.getRange(row, rc[k] + 1); c.insertCheckboxes(); c.setBackground(C.redo); });
  const fi = h.indexOf(FB); if (fi >= 0) sh.getRange(row, fi + 1).setBackground(C.fb);
  const ai = h.indexOf(AI); if (ai >= 0) sh.getRange(row, ai + 1).setBackground(C.ai);
  const f2 = h.indexOf(FB2); if (f2 >= 0) sh.getRange(row, f2 + 1).setBackground(C.fb);
  const sd = h.indexOf(SEND); if (sd >= 0) { const c = sh.getRange(row, sd + 1); c.insertCheckboxes(); c.setBackground(C.send); }
  const ck = h.indexOf(CHK); if (ck >= 0) { const c = sh.getRange(row, ck + 1); c.insertCheckboxes(); c.setBackground(C.ai); }
}
function aiText_(v) { const t = String(v == null ? "" : v).trim(); return (!t || t.charAt(0) === "#" || /^(loading|로드 중|생성 중)/i.test(t)) ? "" : t; }
function colA1_(c) { let s = ""; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }

function doGet(e) {
  const p = (e && e.parameter) || {};
  const ss = SpreadsheetApp.getActive();
  const st = settings_();
  const cur = Number(st.getRange("B1").getValue()) || 0;
  let key = String(st.getRange("B2").getValue() || "");

  if (p.action === "current") return json_({ ok: true, n: cur });

  // 학생: 학번 확인 (그 학번의 이름만 알려 줌)
  if (p.action === "who") {
    const ro = roster_(); const id = String(p.sid || "").trim();
    return json_({ ok: true, roster: !!ro, name: ro && ro[id] ? ro[id] : "" });
  }
  // 교사: 명렬표 현황
  if (p.action === "rinfo") {
    if (!key || p.k !== key) return json_({ ok: false, error: "교사 키가 맞지 않습니다." });
    rosterSheet_(true);
    const ro = roster_() || {};
    return json_({ ok: true, count: Object.keys(ro).length });
  }

  if (p.action === "state") {
    if (!key || p.k !== key) return json_({ ok: false, error: "교사 키가 맞지 않습니다." });
    return json_({ ok: true, n: cur, done: doneList_(st) });
  }

  // 학생: 내 제출·피드백·다시 쓰기 확인 (학번 + 이름)
  if (p.action === "myfb") {
    const sid = String(p.sid || "").trim(), nm = String(p.name || "").trim();
    if (!sid || !nm) return json_({ ok: false, error: "학번과 이름을 입력하세요." });
    const out = [];
    const sheets = p.n ? [ss.getSheetByName(p.n + "차시")].filter(Boolean) : lessonSheets_();   // 차시를 알려 주면 그 탭만 읽기
    sheets.forEach(function (sh) {
      const v = sh.getDataRange().getValues(); if (v.length < 2) return;
      const h = v[0].map(String), fc = fbCols_(h), rc = redoCols_(h);
      let last = null, lt = -1;
      for (let r = 1; r < v.length; r++) if (isSub_(v[r]) && String(v[r][1]).replace(/^'/, "") === sid && String(v[r][2]).trim() === nm) {
        const tt = v[r][0] instanceof Date ? v[r][0].getTime() : r; if (tt >= lt) { lt = tt; last = v[r]; }
      }
      if (!last) return;
      const acts = Object.keys(rc).map(Number).filter(function (a) { return isOn_(last[rc[a]]); }).sort(function (a, b) { return a - b; });
      const f = fbOf_(fc, last);
      const cki = h.indexOf(CHK);
      out.push({ n: parseInt(sh.getName(), 10), at: last[0], fb: f.sent ? f.text : "", ai: "", chk: cki >= 0 && isOn_(last[cki]), redo: acts.length > 0, acts: acts });
    });
    out.sort(function (a, b) { return a.n - b.n; });
    return json_({ ok: true, list: out });
  }

  // 교사: 차시별 제출 목록
  if (p.action === "list") {
    if (!key || p.k !== key) return json_({ ok: false, error: "교사 키가 맞지 않습니다." });
    const sh = ss.getSheetByName(p.n + "차시");
    if (sh) fillRoster_(sh);
    if (!sh || sh.getLastRow() < 2) { const ro0 = roster_(); return json_({ ok: true, rows: [], roster: ro0 ? Object.keys(ro0).sort().map(function (id) { return [id, ro0[id]]; }) : null }); }
    const v = sh.getDataRange().getValues(), h = v[0].map(String), fc = fbCols_(h), rc = redoCols_(h);
    const skip = {}; Object.keys(rc).forEach(function (k) { skip[rc[k]] = 1; });
    [FB, AI, FB2, SEND, CHK].forEach(function (x) { const i = h.indexOf(x); if (i >= 0) skip[i] = 1; });
    const rows = [];
    for (let r = 1; r < v.length; r++) {
      if (!isSub_(v[r])) continue;
      const items = [];
      for (let c = 4; c < h.length; c++) if (!skip[c] && h[c]) items.push([h[c], String(v[r][c] == null ? "" : v[r][c])]);
      const acts = Object.keys(rc).map(Number).filter(function (a) { return isOn_(v[r][rc[a]]); });
      rows.push({ row: r + 1, at: v[r][0] instanceof Date ? v[r][0].getTime() : v[r][0], sid: String(v[r][1]).replace(/^'/, ""), name: String(v[r][2]), re: !!v[r][3],
        fb: fbOf_(fc, v[r]).text, sent: fbOf_(fc, v[r]).sent, ai: "", chk: h.indexOf(CHK) >= 0 && isOn_(v[r][h.indexOf(CHK)]), redo: acts.length > 0, acts: acts, items: items });
    }
    const ro = roster_();
    return json_({ ok: true, rows: rows, roster: ro ? Object.keys(ro).sort().map(function (id) { return [id, ro[id]]; }) : null });
  }

  if (p.action === "claim") {
    if (!key) {
      key = Utilities.getUuid().replace(/-/g, "").slice(0, 16);
      st.getRange("B2").setValue(key);
      return json_({ ok: true, k: key, n: cur, sheet: ss.getName(), url: ss.getUrl() });
    }
    if (p.k && p.k === key) return json_({ ok: true, k: key, n: cur, sheet: ss.getName(), url: ss.getUrl() });
    return json_({ ok: true, claimed: true, n: cur, sheet: ss.getName() });
  }

  return json_({ ok: true, msg: "제출함이 연결되었습니다.", sheet: ss.getName(), url: ss.getUrl(), n: cur, claimed: !!key });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActive();
    const st = settings_();
    const key = String(st.getRange("B2").getValue() || "");
    const teacher = function () { return key && d.k === key; };

    if (d.action === "open") {
      if (!teacher()) return json_({ ok: false, error: "교사 키가 맞지 않습니다." });
      st.getRange("B1").setValue(Number(d.n) || 0);
      if (Number(d.n) > 0) {
        const osh = ss.getSheetByName(d.n + "차시") || makeSheet_(ss, d.n, d.title, Number(d.nacts) || 0, []);
        fillRoster_(osh);
      }
      return json_({ ok: true, n: Number(d.n) || 0 });
    }
    if (d.action === "done") {
      if (!teacher()) return json_({ ok: false, error: "교사 키가 맞지 않습니다." });
      let list = doneList_(st).filter(function (x) { return x !== Number(d.n); });
      if (d.on) list.push(Number(d.n));
      list.sort(function (a, b) { return a - b; });
      st.getRange("B3").setValue(list.join(","));
      return json_({ ok: true, done: list });
    }
    // 교사: 전학생 등 명렬표에 한 명 추가 (같은 학번이 있으면 이름 수정)
    if (d.action === "addStudent") {
      if (!teacher()) return json_({ ok: false, error: "교사 키가 맞지 않습니다." });
      const id = String(d.sid || "").trim(), nm = String(d.name || "").trim();
      if (!/^\d{5}$/.test(id) || !nm) return json_({ ok: false, error: "학번 5자리와 이름을 입력하세요." });
      const rs = rosterSheet_(true), last = rs.getLastRow();
      const ids = last > 1 ? rs.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]).replace(/^'/, "").trim(); }) : [];
      const at = ids.indexOf(id);
      if (at >= 0) rs.getRange(at + 2, 2).setValue(nm);
      else { rs.appendRow(["'" + id, nm, d.note || "전학생 추가 " + Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy.M.d")]); }
      if (rs.getLastRow() > 2) rs.getRange(2, 1, rs.getLastRow() - 1, 3).sort({ column: 1, ascending: true });
      return json_({ ok: true, updated: at >= 0, count: Object.keys(roster_() || {}).length });
    }

    if (d.action === "feedback") {
      if (!teacher()) return json_({ ok: false, error: "교사 키가 맞지 않습니다." });
      const sh = ss.getSheetByName(d.n + "차시");
      if (!sh) return json_({ ok: false, error: "차시 탭이 없습니다." });
      const h = headers_(sh), fc = fbCols_(h), rc = redoCols_(h);
      const row = d.sid ? latestRow_(sh, d.sid, d.name) : Number(d.row);
      if (!row) return json_({ ok: false, error: "학생 제출을 찾지 못했어요. 새로고침 후 다시 시도해 주세요." });
      const txt = String(d.text || "").trim();
      if (fc.neu) {
        const cell = sh.getRange(row, fc.f + 1), now = aiText_(cell.getValue());
        if (txt !== now) cell.setValue(txt);                         // 글을 고쳤을 때만 덮어씀 (AI 수식 유지)
        if (fc.s >= 0) sh.getRange(row, fc.s + 1).setValue(d.send === undefined ? !!txt : !!d.send && !!txt);
      } else if (fc.fi >= 0) sh.getRange(row, fc.fi + 1).setValue(txt);
      const cki = h.indexOf(CHK); if (cki >= 0 && d.chk !== undefined) sh.getRange(row, cki + 1).setValue(!!d.chk);
      const on = {}; (d.acts || []).forEach(function (a) { on[Number(a)] = 1; });
      Object.keys(rc).forEach(function (a) { sh.getRange(row, rc[a] + 1).setValue(!!on[a]); });
      return json_({ ok: true });
    }

    // 학생: 학습지 제출
    const items = (d.items || []).map(function (x) { return [String(x[0]), String(x[1] == null ? "" : x[1])]; });
    const nacts = Number(d.nacts) || items.reduce(function (m, x) { const r = x[0].match(/^활동(\d+)/); return r ? Math.max(m, Number(r[1])) : m; }, 0);
    let sh = ss.getSheetByName(d.n + "차시") || makeSheet_(ss, d.n, d.title, nacts, items);
    let h = headers_(sh);
    items.forEach(function (x) {
      if (h.indexOf(x[0]) === -1) {
        h.push(x[0]);
        sh.getRange(1, h.length).setValue(x[0]).setFontWeight("bold").setBackground(C.head).setHorizontalAlignment("center").setWrap(true);
        sh.setColumnWidth(h.length, 260);
      }
    });
    fillRoster_(sh);
    const prev = latestRow_(sh, d.sid, d.name);                  // 이 차시에 이미 낸 행
    const row = new Array(h.length).fill("");
    row[0] = new Date(); row[1] = "'" + d.sid; row[2] = d.name; row[3] = prev ? "재제출" : "";
    const rc = redoCols_(h); Object.keys(rc).forEach(function (k) { row[rc[k]] = false; });
    const sdc = h.indexOf(SEND); if (sdc >= 0) row[sdc] = false;
    const ckc = h.indexOf(CHK); if (ckc >= 0) row[ckc] = false;     // 다시 내면 확인 완료는 다시 체크해야 함
    items.forEach(function (x) { row[h.indexOf(x[0])] = x[1]; });
    // 쓸 행: 명단의 미제출 행 → 없으면 새 행. 다시 제출은 항상 새 행 (학번순 정렬로 그 학생 바로 아래에 붙음)
    let target = 0;
    if (!prev && sh.getLastRow() > 1) {
      const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
      for (let i = 0; i < v.length; i++) if (!isSub_(v[i]) && String(v[i][1]).replace(/^'/, "").trim() === String(d.sid).trim()) { target = i + 2; break; }
    }
    if (target) sh.getRange(target, 1, 1, h.length).setValues([row]);
    else { sh.appendRow(row); target = sh.getLastRow(); }
    styleRow_(sh, target, h);
    sortRows_(sh);   // 학번 오름차순, 같은 학번은 제출 시각 순 → 다시 낸 행이 바로 아래

    let all = ss.getSheetByName("전체 제출 현황");
    if (!all) {
      all = ss.insertSheet("전체 제출 현황", 1);
      all.getRange(1, 1, 1, 5).setValues([["제출 시각", "차시", "주제", "학번", "이름"]]).setFontWeight("bold").setBackground(C.all);
      all.setFrozenRows(1);
      all.setColumnWidth(1, 110); all.setColumnWidth(2, 60); all.setColumnWidth(3, 300); all.setColumnWidth(4, 70); all.setColumnWidth(5, 80);
      all.getRange("A:E").setHorizontalAlignment("center").setVerticalAlignment("middle");
    }
    all.appendRow([new Date(), d.n, d.title || "", "'" + d.sid, d.name]);
    all.getRange(all.getLastRow(), 1).setNumberFormat("M/d HH:mm");
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
