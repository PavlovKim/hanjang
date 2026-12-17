// 「한장 뷰어」 hwp·hwpx 보기 전용: 어떤 조작으로도 문서가 바뀌지 않는지 (node test/view-hwp.test.mjs)
import { open, stop, D, clickAt, bodyPara, allText, screenOf, fs, path, HERE } from "./hwp-help.mjs";
import zlib from "node:zlib";
// 빨간 40×30 PNG(개체 시험용 그림)
const png = (() => {
  const w = 40, h = 30, raw = Buffer.concat(Array.from({ length: h }, () => Buffer.from([0, ...Array(w).fill([220, 30, 30]).flat()])));
  const T = []; for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; T[n] = c >>> 0; }
  const crc = (b) => { let c = 0xffffffff; for (const x of b) c = T[(c ^ x) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const ch = (t, d) => { const l = Buffer.alloc(4); l.writeUInt32BE(d.length); const td = Buffer.concat([Buffer.from(t), d]); const c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([l, td, c]); };
  const ih = Buffer.alloc(13); ih.writeUInt32BE(w, 0); ih.writeUInt32BE(h, 4); ih[8] = 8; ih[9] = 2;
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), ch("IHDR", ih), ch("IDAT", zlib.deflateSync(raw)), ch("IEND", Buffer.alloc(0))]);
})();

let fails = 0;
const ok = (cond, what) => { console.log((cond ? "통과 " : "실패 ") + what); if (!cond) { fails++; process.exitCode = 1; } return !!cond; };
const sleep = (t, ms) => t.page.waitForTimeout(ms);

// 문서 지문: 글자 전체 · 구역마다 용지 · 개체 목록 · 문단 수 · 표 · 쪽 수
const finger = (t) => D(t, `
  const out = { pages: doc.pageCount(), defs: [], paras: [], objs: null };
  for (let s = 0; s < doc.getSectionCount(); s++) { out.defs.push(doc.getPageDef(s)); out.paras.push(doc.getParagraphCount(s)); }
  try { out.objs = doc.getObjects(); } catch {}
  out.layout = []; for (let i = 0; i < doc.pageCount(); i++) { try { out.layout.push(JSON.stringify((JSON.parse(doc.getPageControlLayout(i)).controls || []).map((c) => [c.type, c.x, c.y, c.w, c.h, c.rotationAngle]))); } catch {} }
  return JSON.stringify(out);`);
const snapshot = async (t) => (await allText(t)) + "\n" + (await finger(t));
const press = async (t, keys) => { for (const k of keys) { await t.page.keyboard.press(k); await sleep(t, 30); } await sleep(t, 80); };
const dlgOpen = (t) => t.page.$(".hwpdlgbg").then((x) => !!x);

async function viewer(file) {
  console.log(`\n== ${file} (보기 전용) ==`);
  const t = await open(file, { query: "&view=1" }); await sleep(t, 400);
  ok(await t.page.evaluate(() => document.body.classList.contains("fx-viewonly")), "body 에 fx-viewonly");
  const base = await snapshot(t);
  const P = await bodyPara(t);
  const same = async (what) => ok((await snapshot(t)) === base, what + " → 문서 그대로");

  // 글자 치기 · 한글 · Enter · Backspace · Delete · Tab
  await clickAt(t, P, 1);
  await t.page.keyboard.type("abc가나다"); await sleep(t, 120);
  await t.page.keyboard.insertText("한글"); await sleep(t, 120);
  ok((await t.page.$eval(".hwpime", (e) => e.readOnly)), "입력 칸 readOnly");
  await same("글자 치기");
  await press(t, ["Enter", "Backspace", "Delete", "Tab", "Control+Enter", "Shift+Enter"]);
  await same("Enter · Backspace · Delete · Tab");
  ok(/보기 전용/.test(await t.page.textContent("#status")), "상태 줄에 보기 전용 표시");
  // 고르고 지우기·서식·되돌리기
  await D(t, "T.anchor={sec:0,para:arg,off:0}; T.pos={sec:0,para:arg,off:2}; T.anchor={sec:0,para:arg,off:0}", P);
  await press(t, ["Delete", "Control+b", "Control+i", "Control+u", "Control+]", "Control+Shift+c", "Control+1", "Control+z", "Control+y", "Alt+c", "Control+Insert"]);
  await same("고른 채 Delete · Ctrl+B/I/U · 정렬 · 스타일 · Ctrl+Z/Y");
  // 붙이기 · 잘라내기 (Ctrl+V 와 paste 이벤트)
  await t.page.evaluate(() => { const ime = document.querySelector(".hwpime"); const dt = new DataTransfer(); dt.setData("text/plain", "붙임"); dt.setData("text/html", "<p>붙임<b>굵게</b></p>"); ime.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); });
  await press(t, ["Control+v", "Control+x"]);
  const cut = await t.page.evaluate(() => { const dt = new DataTransfer(); document.querySelector(".hwpime").dispatchEvent(new ClipboardEvent("cut", { clipboardData: dt, bubbles: true, cancelable: true })); return dt.getData("text/plain"); });
  ok(!cut, "잘라내기는 클립보드에도 안 넣음");
  await same("붙이기 · 잘라내기");
  const plen = await D(t, "return doc.getParagraphLength(0, arg)", P);
  if (plen >= 2) {
  // 복사는 된다
  await D(t, "T.anchor={sec:0,para:arg,off:0}; T.pos={sec:0,para:arg,off:2}; T.anchor={sec:0,para:arg,off:0}", P);
  const cp = await t.page.evaluate(() => { const dt = new DataTransfer(); document.querySelector(".hwpime").dispatchEvent(new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true })); return dt.getData("text/plain"); });
  const want = await D(t, "return doc.getTextRange(0, arg, 0, 2)", P);
  ok(cp && cp === want, `복사(copy) 됨 "${cp}"`);
  // Ctrl+A
  await press(t, ["Control+a"]);
  ok(!!(await D(t, "return T.anchor && JSON.stringify(T.anchor) !== JSON.stringify(T.pos)")), "Ctrl+A 모두 고르기");
  await press(t, ["Escape"]);
  } else console.log("  (본문 글이 짧음 — 복사·모두 고르기 건너뜀)");
  // 단축키 창: F7(편집 용지) · F6 · Alt+L · Alt+T · Ctrl+N,T · Ctrl+F2 · F5 · F8 · Ctrl+F10 → 아무 창도 안 뜸
  for (const keys of [["F7"], ["F6"], ["Alt+l"], ["Alt+t"], ["Control+n", "t"], ["Control+k", "h"], ["Control+F2"], ["F5"], ["F8"], ["Control+F10"]]) {
    await clickAt(t, P, 1); await press(t, keys);
    const o = await dlgOpen(t) || !!(await t.page.$(".hwpmenu"));
    ok(!o, `${keys.join(",")} → 창 안 뜸`);
    if (o) { await press(t, ["Escape"]); await D(t, "document.querySelectorAll('.hwpdlgbg,.hwpmenu').forEach(x=>x.remove())"); }
  }
  await same("F7 · 단축키 창들");
  // F1 · Ctrl+Q,I 는 보기용 창(닫기만)
  await clickAt(t, P, 1); await press(t, ["F1"]);
  ok(/보기 전용/.test(await t.page.$eval(".hwpdlgt", (e) => e.textContent).catch(() => "")), "F1 → 보기 전용 단축키 목록");
  ok((await t.page.$$eval(".hwpdlg button", (b) => b.map((x) => x.textContent).join(","))) === "닫기", "보기 창 단추는 닫기 하나");
  await t.page.click(".hwpdlg button"); await sleep(t, 50);
  await press(t, ["Control+q", "i"]);
  ok(/문서 정보/.test(await t.page.$eval(".hwpdlgt", (e) => e.textContent).catch(() => "")), "Ctrl+Q,I → 문서 정보(보기)");
  ok(await t.page.$eval('.hwpdlg [name="title"]', (e) => e.readOnly), "문서 정보 칸은 읽기만");
  await t.page.click(".hwpdlg button"); await sleep(t, 50);
  // 본문 두 번 누르기(낱말 고르기만)
  const pos0 = await clickAt(t, P, 1).then(() => D(t, "return JSON.stringify(T.pos)"));
  const r = JSON.parse(await D(t, "return doc.getCursorRect(0, arg, 1)", P));
  const s = await screenOf(t, r.pageIndex, r.x + 0.5, r.y + r.height / 2);
  await t.page.mouse.dblclick(s.x, s.y); await sleep(t, 100);
  ok(!(await dlgOpen(t)), "본문 두 번 누르기 → 창 안 뜸");
  ok(!!pos0, "본문 누르면 캐럿 생김");
  // 눈금자 두 번 누르기 · 여백 표시
  await t.page.evaluate(() => window.scrollTo(0, 0));
  const rb = await t.page.$eval(".hwpruler", (e) => { const r = e.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2, h: e.hidden }; });
  await t.page.mouse.dblclick(rb.x, rb.y); await sleep(t, 100);
  ok(!(await dlgOpen(t)), "가로 눈금자 두 번 누르기 → 편집 용지 창 안 뜸");
  ok(await t.page.$$eval(".hwprk", (a) => a.every((x) => getComputedStyle(x).display === "none")), "가로 눈금자 끌기 표시 숨김");
  const vb = await t.page.$eval(".fxr-v", (e) => { const r = e.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
  await t.page.mouse.dblclick(vb.x, vb.y); await sleep(t, 100);
  ok(!(await dlgOpen(t)), "세로 눈금자 두 번 누르기 → 창 안 뜸");
  ok(await t.page.$$eval(".fxr-v .fxr-mk", (a) => a.length > 0 && a.every((x) => getComputedStyle(x).display === "none")), "세로 눈금자 여백 표시 숨김");
  // 세로 눈금자 여백 표시를 억지로 끌어도(숨겨져 있어도 이벤트를 쏴서) 안 바뀜
  await t.page.evaluate(() => { const m = document.querySelector(".fxr-v .fxr-mk"); m.dispatchEvent(new MouseEvent("mousedown", { bubbles: true, button: 0, clientX: 5, clientY: 200 })); window.dispatchEvent(new MouseEvent("mousemove", { clientX: 5, clientY: 260 })); window.dispatchEvent(new MouseEvent("mouseup", { clientX: 5, clientY: 260 })); });
  await sleep(t, 100);
  await same("눈금자 두 번 누르기 · 여백 끌기");
  // 개체(그림·도형) 끌기 · 손잡이 · 표 칸 경계 끌기
  const ctrls = JSON.parse(await D(t, "const o=[];for(let i=0;i<doc.pageCount();i++){try{for(const c of (JSON.parse(doc.getPageControlLayout(i)).controls||[]))o.push({...c,page:i})}catch{}}return JSON.stringify(o)"));
  for (const obj of ["image", "shape"].map((k) => ctrls.find((c) => c.type === k || (k === "shape" && c.type === "line"))).filter(Boolean)) {
    await t.page.evaluate(() => window.scrollTo(0, 0));
    const a = await screenOf(t, obj.page, obj.x + obj.w / 2, obj.y + obj.h / 2);
    await t.page.mouse.move(a.x, a.y); await t.page.mouse.down(); await t.page.mouse.move(a.x + 30, a.y + 25, { steps: 5 }); await t.page.mouse.move(a.x + 60, a.y + 40, { steps: 5 }); await t.page.mouse.up(); await sleep(t, 150);
    ok(!(await D(t, "return T.selObj")), `${obj.type} 눌러도 개체 안 골라짐`);
    await press(t, ["Delete", "ArrowRight"]);
    await same(`${obj.type} 끌기 · Delete`);
    // 오른쪽 단추(개체 위)
    await t.page.mouse.click(a.x, a.y, { button: "right" }); await sleep(t, 80);
    const labels = await t.page.$$eval(".hwpmenu .fx-item > span:first-child", (x) => x.map((e) => e.textContent));
    ok(!labels.some((l) => /돌리기|반전|지우기|앞으로|뒤로/.test(l)), "개체 위 오른쪽 메뉴에 개체 고치기 없음");
    // 손잡이 자리(오른쪽 아래 모서리)를 끌어도 크기 안 바뀜
    const c = await screenOf(t, obj.page, obj.x + obj.w, obj.y + obj.h);
    await t.page.mouse.move(c.x, c.y); await t.page.mouse.down(); await t.page.mouse.move(c.x + 50, c.y + 50, { steps: 6 }); await t.page.mouse.up(); await sleep(t, 150);
    await same(`${obj.type} 모서리 끌기`);
    await t.page.mouse.click(5, 5); await press(t, ["Escape"]);
  }
  if (!ctrls.some((c) => c.type === "image" || c.type === "shape" || c.type === "line")) console.log("  (그림·도형 없음 — 개체 끌기 건너뜀)");
  const tbl = ctrls.find((c) => c.type === "table" && c.cells && c.cells.length > 1);
  if (tbl) {
    const edge = tbl.cells.find((c) => c.x + c.w < tbl.x + tbl.w - 2);
    if (edge) {
      await t.page.evaluate(() => window.scrollTo(0, 0));
      const a = await screenOf(t, tbl.page, edge.x + edge.w, edge.y + edge.h / 2);
      await t.page.mouse.move(a.x, a.y); await t.page.mouse.down(); await t.page.mouse.move(a.x + 40, a.y, { steps: 6 }); await t.page.mouse.up(); await sleep(t, 150);
      await same("표 칸 경계 끌기");
    }
  }
  // 오른쪽 단추 메뉴(본문)
  await clickAt(t, P, 1, { button: "right" }); await sleep(t, 100);
  const labels = await t.page.$$eval(".hwpmenu .fx-item > span:first-child", (x) => x.map((e) => e.textContent));
  ok(labels.includes("복사하기") && labels.includes("모두 고르기"), "오른쪽 메뉴: 복사하기 · 모두 고르기 있음 " + JSON.stringify(labels));
  ok(!labels.some((l) => /잘라내기|붙이기|글자 모양|문단 모양|스타일|모양 복사|하이퍼링크|메모 넣기|쪽 나누기|AI|표/.test(l)), "오른쪽 메뉴에 고치기·AI 항목 없음");
  await t.page.mouse.click(5, 5); await press(t, ["Escape"]);
  // 도구 줄: 고치는 단추 없음, 보기 단추 있음
  const bar = await t.page.evaluate(() => {
    const vis = (e) => !!(e.offsetWidth || e.offsetHeight);
    return { titles: [...document.querySelectorAll("#tools button, #tools select, #tools input")].filter(vis).map((b) => b.title || b.placeholder || b.textContent), menus: [...document.querySelectorAll("#tools .hwpmenubar button")].map((b) => b.textContent) };
  });
  const T = bar.titles.join(" | ");
  ok(!/굵게|기울임|밑줄|글꼴|글자 크기|맞춤|되돌리기|다시 하기|그림 넣기|차트 넣기|바꿀 글자|모두 바꾸기|스타일|돌리기|줄 간격/.test(T), "도구 줄에 고치는 단추 없음");
  ok(/찾을 글자/.test(T) && /확대/.test(T) && /다음 쪽/.test(T) && /PDF/.test(T), "도구 줄에 찾기 · 확대 · 쪽 옮기기 · PDF 있음");
  ok(JSON.stringify(bar.menus) === JSON.stringify(["파일", "편집", "보기", "도구"]), "차림표는 파일·편집·보기·도구 " + JSON.stringify(bar.menus));
  // 편집 차림표 안에 되돌리기·찾아 바꾸기 없음
  await t.page.click('button[title="편집 차림표"]'); await sleep(t, 60);
  const em = await t.page.$$eval(".hwpmenu .fx-item > span:first-child", (x) => x.map((e) => e.textContent));
  ok(!em.some((l) => /되돌리기|다시|바꾸기|모양 복사/.test(l)), "편집 차림표에 고치기 없음 " + JSON.stringify(em));
  await t.page.mouse.click(5, 5);
  // 찾기는 된다(Ctrl+F → Enter), 바꾸기는 없다
  const word = (await D(t, "return doc.getTextRange(0, arg, 0, 2)", P)).trim();
  await clickAt(t, P, 0); await press(t, ["Control+f"]);
  ok(await t.page.evaluate(() => document.activeElement && document.activeElement.classList.contains("hwpfind")), "Ctrl+F → 찾기 칸");
  if (word) { await t.page.keyboard.type(word); await press(t, ["Enter"]); ok(/찾음/.test(await t.page.textContent("#status")), `찾기 "${word}" 됨`); }
  await press(t, ["Control+h"]);
  await same("찾기 · Ctrl+H");
  // 확대: 버튼(선택) · Ctrl+휠
  const w0 = await t.page.$eval(".hwppage", (e) => e.getBoundingClientRect().width);
  await t.page.selectOption(".hwpzoom", "0.5"); await sleep(t, 100);
  const w1 = await t.page.$eval(".hwppage", (e) => e.getBoundingClientRect().width);
  ok(w1 < w0 * 0.8, `확대 목록 50% (${Math.round(w0)} → ${Math.round(w1)})`);
  const pb = await t.page.$eval(".hwppage", (e) => { const r = e.getBoundingClientRect(); return { x: r.left + r.width / 2, y: Math.max(r.top + 20, 200) }; });
  await t.page.mouse.move(pb.x, pb.y); await t.page.keyboard.down("Control"); await t.page.mouse.wheel(0, -100); await t.page.keyboard.up("Control"); await sleep(t, 100);
  const w2 = await t.page.$eval(".hwppage", (e) => e.getBoundingClientRect().width);
  ok(w2 > w1 * 1.05, `Ctrl+휠 확대 (${Math.round(w1)} → ${Math.round(w2)})`);
  await t.page.selectOption(".hwpzoom", "width"); await sleep(t, 100);
  // 쪽 옮기기 단추 · PageDown
  const pc = await D(t, "return doc.pageCount()");
  if (pc > 1) {
    await t.page.evaluate(() => window.scrollTo(0, 0));
    await t.page.click('#tools button[title="다음 쪽"]'); await sleep(t, 120);
    ok(/2 \/ \d+쪽/.test(await t.page.textContent("#status")), "다음 쪽 단추 → 2쪽");
  }
  await press(t, ["PageDown", "PageUp", "ArrowDown", "Shift+ArrowRight", "Control+End", "Control+Home"]);
  await same("쪽·캐럿 옮기기");
  // 저장은 거부, 더럽혀짐 없음
  let saved = true; try { await t.save(); } catch { saved = false; }
  ok(!saved, "저장(getBytes) 거부");
  ok((await t.dirtyCount()) === 0, "dirty 0번");
  ok(!(await t.page.evaluate(() => !!window.FxAI)), "AI 안 불러옴");
  ok(!(await t.page.$$eval(".hwpsperr", (a) => a.length)), "맞춤법 물결 없음");
  await same("마지막에 다시 봐도");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | ").slice(0, 300));
  ok(t.external.length === 0, "바깥 요청 없음 " + t.external.join(" ").slice(0, 200));
  await t.close();
}

for (const f of ["t.hwpx", "t.hwp", "hwp-chart.hwpx"]) await viewer(f);

// 그림·도형이 든 문서: 편집기로 t.hwpx · t.hwp 에 도형과 그림을 넣어 저장 → 잠깐 samples 에 두고 보기 전용으로 연다
for (const ext of ["hwpx", "hwp"]) {
  const e = await open("t." + ext); await sleep(e, 300);
  const P = await bodyPara(e);
  await clickAt(e, P, 1);
  await D(e, "T.insertShape('ellipse')"); await D(e, "T.selObj=null");
  await clickAt(e, P, 3);
  await D(e, "return T.insertPictureBytes(new Uint8Array(arg), 'red.png', 'image/png', 1)", [...png]); await sleep(e, 200);
  await D(e, "T.selObj=null");
  const bytes = await e.save(); await e.close();
  const name = `_view${Date.now() % 100000}.${ext}`; fs.writeFileSync(path.join(HERE, "samples", name), bytes);
  try { await viewer(name); } finally { fs.unlinkSync(path.join(HERE, "samples", name)); }
}

// 차트 문서: 차트 두 번 누르기 → 차트 데이터 창 안 뜸
{
  console.log("\n== hwp-chart.hwpx 차트 두 번 누르기 ==");
  const t = await open("hwp-chart.hwpx", { query: "&view=1" }); await sleep(t, 400);
  const ole = JSON.parse(await D(t, "const o=[];for(let i=0;i<doc.pageCount();i++){try{for(const c of (JSON.parse(doc.getPageControlLayout(i)).controls||[]))if(c.type==='ole')o.push({...c,page:i})}catch{}}return JSON.stringify(o)"))[0];
  if (ok(!!ole, "차트 개체 있음")) {
    const before = await snapshot(t);
    await t.page.evaluate(() => window.scrollTo(0, 0));
    const a = await screenOf(t, ole.page, ole.x + ole.w / 2, ole.y + ole.h / 2);
    await t.page.mouse.dblclick(a.x, a.y); await sleep(t, 300);
    ok(!(await dlgOpen(t)), "차트 두 번 누르기 → 창 안 뜸");
    ok((await snapshot(t)) === before, "차트 → 문서 그대로");
  }
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | ").slice(0, 300));
  await t.close();
}

// 편집기(view 없이)는 예전처럼 고쳐진다
{
  console.log("\n== t.hwpx 편집기(보기 전용 아님) ==");
  const t = await open("t.hwpx"); await sleep(t, 300);
  const P = await bodyPara(t);
  const before = await D(t, "return doc.getParagraphLength(0, arg)", P);
  await clickAt(t, P, 1); await t.page.keyboard.type("xyz"); await sleep(t, 600);
  await D(t, "T.flushLag()");
  ok((await D(t, "return doc.getParagraphLength(0, arg)", P)) === before + 3, "글자 치기 됨");
  ok((await t.dirtyCount()) > 0, "dirty 알림 감");
  ok(!(await t.page.evaluate(() => document.body.classList.contains("fx-viewonly"))), "fx-viewonly 없음");
  ok(!!(await t.page.$('#tools button[title="굵게 (Ctrl+B)"]')), "굵게 단추 있음");
  ok(!(await t.page.$('#tools button[title="다음 쪽"]')), "보기 전용 쪽 단추는 없음");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | ").slice(0, 300));
  await t.close();
}

stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
