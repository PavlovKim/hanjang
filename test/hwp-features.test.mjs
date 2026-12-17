// hwp·hwpx 편집기 — 기본 기능 점검(node test/hwp-features.test.mjs)
// 낱말/문단 고르기 · 서식 복사·붙이기 · 찾기/하나씩 바꾸기 · 취소선·첨자 · 배분 · 글자/문단 모양 대화상자 · 글머리표/번호
// · 칸 블록 합치기/나누기/배경/테두리/너비 · 머리말/꼬리말/쪽 번호/각주 · 확대 · 쪽 이동 · 우클릭 메뉴 → 저장 → 다시 열어 확인
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url";
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (cond, what) => { console.log((cond ? "  ok   " : "  FAIL ") + what); if (!cond) fails++; };
const D = (t, src, arg) => t.page.evaluate(([src, arg]) => { const S = window.__fraxgenState(); return (new Function("S", "doc", "arg", src))(S, S.doc, arg); }, [src, arg]);
const T = (t) => t.page.evaluate(() => { const x = window.__fraxgenState()._t; return { pos: x.pos, anchor: x.anchor }; });
const screenOf = (t, page, x, y) => t.page.evaluate(([page, x, y]) => {
  const svg = document.querySelectorAll(".hwppage")[page].querySelector("svg"); const r = svg.getBoundingClientRect();
  const k = r.width / (+svg.getAttribute("width")); return { x: r.left + x * k, y: r.top + y * k, k };
}, [page, x, y]);
async function clickAt(t, para, off, opt = {}) {
  const r = JSON.parse(await D(t, "return doc.getCursorRect(0, arg[0], arg[1])", [para, off]));
  await t.page.evaluate(() => window.scrollTo(0, 0));
  const s = await screenOf(t, r.pageIndex, r.x + 0.5, r.y + r.height / 2);
  await t.page.mouse.click(s.x, s.y, opt);
}
// 칸 [줄, 칸] 을 누른다
const cellClick = async (t, ppi, ci, rc, opt = {}) => {
  const all = JSON.parse(await D(t, "return doc.getTableCellBboxesByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:0,cellParaIndex:0}]))", [ppi, ci]));
  const b = all.find((c) => c.row === rc[0] && c.col === rc[1]);
  const s = await screenOf(t, b.pageIndex, b.x + b.w / 2, b.y + b.h / 2);
  if (opt.shift) { await t.page.keyboard.down("Shift"); await t.page.mouse.click(s.x, s.y); await t.page.keyboard.up("Shift"); }
  else await t.page.mouse.click(s.x, s.y, opt);
};
const fireCopy = (t) => t.page.evaluate(() => { const dt = new DataTransfer(); document.querySelector(".hwpime").dispatchEvent(new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true })); return { text: dt.getData("text/plain"), html: dt.getData("text/html") }; });
const firePaste = (t, text, html) => t.page.evaluate(([text, html]) => { const dt = new DataTransfer(); if (text) dt.setData("text/plain", text); if (html) dt.setData("text/html", html); document.querySelector(".hwpime").dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); }, [text, html]);

async function run(file, out) {
  console.log(`\n== ${file}`);
  const t = await open(file); await t.page.waitForTimeout(400);
  const P = await D(t, "const busy=new Set(JSON.parse(doc.getObjects()).map(o=>o.para));for(let i=0;i<doc.getParagraphCount(0);i++){if(!busy.has(i)&&doc.getParagraphLength(0,i)>2)return i}return 0");
  await clickAt(t, P, 0);
  await t.page.keyboard.insertText("가나다 라마바 사아");
  // 낱말 · 문단 고르기
  await clickAt(t, P, 5, { clickCount: 2 });
  let s = await T(t);
  ok(s.anchor && s.anchor.off === 4 && s.pos.off === 7, `두 번 누르면 낱말 (${s.anchor && s.anchor.off}~${s.pos.off})`);
  await clickAt(t, P, 5, { clickCount: 3 });
  s = await T(t);
  ok(s.anchor && s.anchor.off === 0 && s.pos.off === await D(t, "return doc.getParagraphLength(0,arg)", P), "세 번 누르면 문단");
  // 취소선 · 위 첨자 · 배분 · 글자 모양 대화상자
  await clickAt(t, P, 2, { clickCount: 2 });   // "가나다"
  await t.page.click('button[title="취소선"]');
  await t.page.click('button[title="위 첨자"]');
  let c = JSON.parse(await D(t, "return doc.getCharPropertiesAt(0,arg,1)", P));
  ok(c.strikethrough && c.superscript, `취소선·위 첨자 (${c.strikethrough} ${c.superscript})`);
  await t.page.click('button[title="아래 첨자"]');
  c = JSON.parse(await D(t, "return doc.getCharPropertiesAt(0,arg,1)", P));
  ok(c.subscript && !c.superscript, "아래 첨자로 바꿈");
  await t.page.keyboard.press("Alt+l");
  ok(await t.page.isVisible(".hwpdlg"), "Alt+L 글자 모양 대화상자");
  await t.page.fill('.hwpdlg input[name="size"]', "18");
  await t.page.selectOption('.hwpdlg select[name="script"]', "n");
  await t.page.check('.hwpdlg input[name="italic"]');
  await t.page.click('.hwpdlg button:text("확인")');
  c = JSON.parse(await D(t, "return doc.getCharPropertiesAt(0,arg,1)", P));
  ok(c.fontSize === 1800 && c.italic && !c.subscript && c.strikethrough, `글자 모양 적용 (${c.fontSize} ${c.italic} ${c.subscript})`);
  await t.page.keyboard.press("Control+Shift+T");
  ok(JSON.parse(await D(t, "return doc.getParaPropertiesAt(0,arg)", P)).alignment === "distribute", "Ctrl+Shift+T 배분 맞춤");
  await t.page.keyboard.press("Alt+t");
  await t.page.selectOption('.hwpdlg select[name="first"]', "out"); await t.page.fill('.hwpdlg input[name="fv"]', "20");
  await t.page.fill('.hwpdlg input[name="sb"]', "6"); await t.page.fill('.hwpdlg input[name="sa"]', "4"); await t.page.fill('.hwpdlg input[name="ml"]', "30");
  await t.page.keyboard.press("Enter");
  let pp = JSON.parse(await D(t, "return doc.getParaPropertiesAt(0,arg)", P));
  ok(pp.indentRaw === -4000 && pp.spacingBeforeRaw === 600 && pp.spacingAfterRaw === 400 && pp.marginLeftRaw === 6000, `Alt+T 문단 모양 (내어쓰기 ${pp.indentRaw}, 위 ${pp.spacingBeforeRaw}, 아래 ${pp.spacingAfterRaw}, 왼 ${pp.marginLeftRaw})`);
  // 글머리표 · 번호
  await t.page.click('button[title^="글머리표"]');
  ok(JSON.parse(await D(t, "return doc.getParaPropertiesAt(0,arg)", P)).headType === "Bullet", "글머리표");
  await t.page.click('button[title^="문단 번호"]');
  ok(JSON.parse(await D(t, "return doc.getParaPropertiesAt(0,arg)", P)).headType === "Number", "문단 번호");
  await t.page.click('button[title^="문단 번호"]');
  ok(JSON.parse(await D(t, "return doc.getParaPropertiesAt(0,arg)", P)).headType === "None", "문단 번호 끄기");
  await t.page.click('button[title^="글머리표"]');

  // 서식 그대로 복사 · 붙이기 (취소선·18pt "가나다")
  await clickAt(t, P, 1, { clickCount: 2 });
  const cp = await fireCopy(t);
  ok(cp.text === "가나다" && /<span|<p/.test(cp.html), `복사: 글자+HTML (${cp.text}, html ${cp.html.length}자)`);
  const len0 = await D(t, "return doc.getParagraphLength(0,arg)", P);
  await clickAt(t, P, len0);
  await firePaste(t, cp.text, cp.html);
  const len1 = await D(t, "return doc.getParagraphLength(0,arg)", P);
  c = JSON.parse(await D(t, "return doc.getCharPropertiesAt(0,arg[0],arg[1])", [P, len1 - 2]));
  ok(len1 === len0 + 3 && c.strikethrough && c.fontSize === 1800, `붙인 글자에 서식 남음 (${len1 - len0}자, 취소선 ${c.strikethrough}, ${c.fontSize})`);
  await firePaste(t, "굵은", "<p><b>굵은</b></p>");
  const len2 = await D(t, "return doc.getParagraphLength(0,arg)", P);
  c = JSON.parse(await D(t, "return doc.getCharPropertiesAt(0,arg[0],arg[1])", [P, len2 - 1]));
  ok(len2 === len1 + 2 && c.bold, `바깥 HTML 붙이기 → 굵게 (${len2 - len1}자 ${c.bold})`);

  // 찾기 · 하나씩 바꾸기
  await clickAt(t, P, 0);
  await t.page.keyboard.press("Control+f");
  ok(await t.page.evaluate(() => document.activeElement.classList.contains("hwpfind")), "Ctrl+F → 찾을 글자 칸");
  await t.page.keyboard.type("라마바"); await t.page.keyboard.press("Enter");
  s = await T(t);
  ok(s.anchor && s.anchor.para === P && s.anchor.off === 4 && s.pos.off === 7, `다음 찾기 → 자리 이동 (${s.anchor && s.anchor.off})`);
  await t.page.keyboard.press("Control+h");   // 찾을 글자 칸 안에서는 브라우저로 → 바꿀 칸을 직접
  await t.page.fill("input.hwpfind >> nth=1", "RMB");
  await t.page.click('button[title="하나씩 바꾸기"]');
  ok((await D(t, "return doc.getTextRange(0,arg,4,3)", P)) === "RMB", "하나씩 바꾸기");

  // 표: 3×3 넣기 → 칸 블록(Shift+누름) → 합치기(M) → 나누기 → 배경 · 테두리 · 너비 끌기
  await clickAt(t, P, await D(t, "return doc.getParagraphLength(0,arg)", P));
  await t.page.keyboard.press("Enter");
  await t.page.click('button[title="표"]'); await t.page.click('.hwpgc[data-r="2"][data-c="2"]');
  const tp = (await T(t)).pos; const ppi = tp.ppi, tci = tp.path[0].controlIndex;
  const dims = async () => JSON.parse(await D(t, "return doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:0,cellParaIndex:0}]))", [ppi, tci]));
  await cellClick(t, ppi, tci, [0, 0]);
  await cellClick(t, ppi, tci, [1, 1], { shift: true });
  ok(await t.page.locator(".hwpcellsel").count() === 4, `칸 블록 4칸 (${await t.page.locator(".hwpcellsel").count()})`);
  await t.page.keyboard.press("m");
  ok((await dims()).cellCount === 6, `칸 합치기 9 → ${(await dims()).cellCount}칸`);
  await cellClick(t, ppi, tci, [0, 0], { button: "right" });
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("칸 나누기…"))');
  await t.page.fill('.hwpdlg input[name="rows"]', "2"); await t.page.fill('.hwpdlg input[name="cols"]', "2");
  await t.page.click('.hwpdlg button:text("확인")');
  ok((await dims()).cellCount === 9, `칸 나누기 → ${(await dims()).cellCount}칸`);
  await cellClick(t, ppi, tci, [0, 0], { button: "right" });
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("칸 배경색…"))');
  await t.page.click('.fx-swatches span[data-c="#FFC000"]');
  const cellP = async () => JSON.parse(await D(t, "const p=S._t.pos;return doc.getCellPropertiesByPath(0,p.ppi,JSON.stringify(p.path),p.path[0].cellIndex)"));
  const cellIdx00 = await D(t, "return S._t.pos.path[0].cellIndex");
  let cp0 = await cellP();
  ok(cp0.fillType === "solid" && cp0.fillColor === "#ffc000", `칸 배경색 (${cp0.fillType} ${cp0.fillColor})`);
  await cellClick(t, ppi, tci, [0, 0], { button: "right" });
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("칸 테두리 없애기"))');
  cp0 = await cellP();
  ok(cp0.borderLeft.type === 0 && cp0.borderTop.type === 0, "칸 테두리 없애기");
  // 칸 너비 끌기: 첫 칸 오른쪽 경계를 30px 오른쪽으로
  const lay = JSON.parse(await D(t, "return JSON.stringify(JSON.parse(doc.getPageControlLayout(arg[2])).controls.find(c=>c.type==='table'&&c.paraIdx===arg[0]&&c.controlIdx===arg[1]))", [ppi, tci, (await T(t)).pos ? JSON.parse(await D(t, "const p=arg;return doc.getCursorRectByPath(p.sec,p.ppi,JSON.stringify(p.path),0)", (await T(t)).pos)).pageIndex : 0]));
  const c0 = lay.cells.find((c) => c.row === lay.cells.reduce((m, q) => Math.max(m, q.row), 0) && c.col === 0) || lay.cells[0];
  const w0 = c0.w;
  const pg = JSON.parse(await D(t, "const p=arg;return doc.getCursorRectByPath(p.sec,p.ppi,JSON.stringify(p.path),0)", (await T(t)).pos)).pageIndex;
  const bs = await screenOf(t, pg, c0.x + c0.w, c0.y + c0.h / 2);
  await t.page.mouse.move(bs.x, bs.y); await t.page.mouse.down(); await t.page.mouse.move(bs.x + 30, bs.y, { steps: 5 }); await t.page.mouse.up();
  const lay2 = JSON.parse(await D(t, "return JSON.stringify(JSON.parse(doc.getPageControlLayout(arg[2])).controls.find(c=>c.type==='table'&&c.paraIdx===arg[0]&&c.controlIdx===arg[1]))", [ppi, tci, pg]));
  const c1 = lay2.cells.find((c) => c.cellIdx === c0.cellIdx);
  ok(Math.abs(c1.w - w0 - 30 / bs.k) < 3, `칸 너비 끌기 ${w0.toFixed(1)} → ${c1.w.toFixed(1)}`);
  const colsSame = lay2.cells.filter((c) => c.col === 0 && c.colSpan === 1).every((c) => Math.abs(c.w - c1.w) < 1);
  ok(colsSame, "같은 열 칸은 모두 같은 너비");

  // 머리말 · 꼬리말 · 쪽 번호 · 각주
  await clickAt(t, P, 1);
  await t.page.click('button[title="쪽"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("머리말…"))');
  await t.page.fill('.hwpdlg input[name="text"]', "머리말 시험"); await t.page.keyboard.press("Enter");
  ok(JSON.parse(await D(t, "return doc.getHeaderFooter(0,true,0)")).text === "머리말 시험", "머리말");
  await t.page.click('button[title="쪽"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("꼬리말…"))');
  await t.page.fill('.hwpdlg input[name="text"]', "꼬리말 시험"); await t.page.keyboard.press("Enter");
  ok(JSON.parse(await D(t, "return doc.getHeaderFooter(0,false,0)")).text === "꼬리말 시험", "꼬리말");
  await t.page.click('button[title="쪽"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("쪽 번호…"))');
  await t.page.check('.hwpdlg input[name="dash"]'); await t.page.click('.hwpdlg button:text("확인")');
  ok(/-1-/.test(await D(t, "let t='';for(let i=0;i<doc.pageCount();i++)t+=doc.renderPageSvg(i).replace(/<[^>]+>/g,'');return t.replace(/\\s+/g,'')")), "쪽 번호(- 1 -) 그려짐");
  await clickAt(t, P, 2);
  await t.page.click('button[title="쪽"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("각주…"))');
  await t.page.fill('.hwpdlg input[name="text"]', "각주 내용"); await t.page.keyboard.press("Enter");
  ok((await D(t, "let t='';for(let i=0;i<doc.pageCount();i++)t+=doc.renderPageSvg(i).replace(/<[^>]+>/g,'');return t.replace(/\\s+/g,'')")).includes("각주내용"), "각주 그려짐");

  // 우클릭 메뉴
  await clickAt(t, P, 1, { button: "right" });
  const items = await t.page.$$eval(".fx-menu .fx-item > span:first-child", (x) => x.map((e) => e.textContent));
  ok(["잘라내기", "복사하기", "붙이기", "글자 모양…", "문단 모양…"].every((x) => items.includes(x)), "우클릭 메뉴: " + items.join("·"));
  await t.page.keyboard.press("Escape"); await t.page.mouse.click(5, 300);
  // 확대
  const nat = await t.page.evaluate(() => +document.querySelector(".hwppage svg").getAttribute("width"));
  await t.page.selectOption(".hwpzoom", "1.5");
  let bw = await t.page.evaluate(() => document.querySelector(".hwppage").getBoundingClientRect().width);
  ok(Math.abs(bw - nat * 1.5) < 2, `확대 150% (${Math.round(bw)} / ${Math.round(nat * 1.5)})`);
  await t.page.mouse.move(700, 400); await t.page.keyboard.down("Control"); await t.page.mouse.wheel(0, -100); await t.page.keyboard.up("Control");
  bw = await t.page.evaluate(() => document.querySelector(".hwppage").getBoundingClientRect().width);
  ok(bw > nat * 1.6, `Ctrl+휠 확대 (${Math.round(bw)})`);
  await t.shot(`out/hwp-feat-${out}-zoom.png`);
  await t.page.selectOption(".hwpzoom", "width");
  // 쪽 이동
  await clickAt(t, P, 0);
  const pc = await D(t, "return doc.pageCount()");
  if (pc > 1) {
    const pg0 = JSON.parse(await D(t, "const p=S._t.pos;return doc.getCursorRect(p.sec,p.para,p.off)")).pageIndex;
    await t.page.keyboard.press("PageDown"); await t.page.keyboard.press("PageDown");
    const pg1 = await D(t, "const p=S._t.pos;return JSON.parse(p.path?doc.getCursorRectByPath(p.sec,p.ppi,JSON.stringify(p.path),p.off):doc.getCursorRect(p.sec,p.para,p.off)).pageIndex");
    ok(pg1 > pg0, `PageDown 두 번 → ${pg0 + 1}쪽에서 ${pg1 + 1}쪽`);
  }
  await t.page.keyboard.press("Control+End");
  s = await T(t);
  ok(s.pos.para === await D(t, "return doc.getParagraphCount(0)-1"), "Ctrl+End 문서 끝");
  await t.page.keyboard.press("Control+Home");
  s = await T(t);
  ok(s.pos.para === 0 && s.pos.off === 0, "Ctrl+Home 문서 처음");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
  ok(t.external.length === 0, "바깥 요청 없음");
  await t.shot(`out/hwp-feat-${out}.png`);
  const bytes = await t.save(`out/feat.${out}`);
  const want = { P, ppi, tci, cellIdx00, cells: (await dims()).cellCount };
  await t.close();

  // 다시 열기
  const name = `_feat.${out}`; fs.writeFileSync(path.join(HERE, "samples", name), bytes);
  try {
    const u = await open(name); await u.page.waitForTimeout(400);
    c = JSON.parse(await D(u, "return doc.getCharPropertiesAt(0,arg,1)", P));
    ok(c.strikethrough && c.italic && c.fontSize === 1800, "다시 열기: 취소선·기울임·18pt");
    pp = JSON.parse(await D(u, "return doc.getParaPropertiesAt(0,arg)", P));
    ok(pp.alignment === "distribute" && pp.headType === "Bullet" && pp.indentRaw === -4000, `다시 열기: 배분·글머리표·내어쓰기 (${pp.alignment} ${pp.headType} ${pp.indentRaw})`);
    ok(JSON.parse(await D(u, "return doc.getHeaderFooter(0,true,0)")).text === "머리말 시험" && JSON.parse(await D(u, "return doc.getHeaderFooter(0,false,0)")).text === "꼬리말 시험", "다시 열기: 머리말·꼬리말");
    const txt = await D(u, "let t='';for(let i=0;i<doc.pageCount();i++)t+=doc.renderPageSvg(i).replace(/<[^>]+>/g,'');return t.replace(/\\s+/g,'')");
    ok(txt.includes("각주내용") && /-1-/.test(txt), "다시 열기: 각주·쪽 번호");
    ok(JSON.parse(await D(u, "return doc.getTableDimensionsByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:0,cellParaIndex:0}]))", [want.ppi, want.tci])).cellCount === want.cells, "다시 열기: 합치고 나눈 표");
    const cf = JSON.parse(await D(u, "return doc.getCellPropertiesByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:arg[2],cellParaIndex:0}]),arg[2])", [want.ppi, want.tci, want.cellIdx00]));
    ok(cf.fillColor === "#ffc000", "다시 열기: 칸 배경색");
    ok(u.errors.length === 0, "다시 열기 오류 없음");
    await u.shot(`out/hwp-feat-${out}-reopen.png`);
    await u.close();
  } finally { fs.unlinkSync(path.join(HERE, "samples", name)); }
}

// 차트: 그려지는지 · 두 번 눌러 데이터 창 (hwp-chart.hwpx = 손으로 만든 OOXML 차트 1개)
{
  console.log("\n== hwp-chart.hwpx (차트)");
  const t = await open("hwp-chart.hwpx");
  ok((await D(t, "return (doc.renderPageSvg(0).match(/hwp-chart/g)||[]).length")) > 3, "차트가 쪽에 그려짐");
  const r = await t.page.evaluate(() => { const S = window.__fraxgenState(); const c = JSON.parse(S.doc.getPageControlLayout(0)).controls.find((x) => x.type === "ole"); const svg = document.querySelector(".hwppage svg"); const b = svg.getBoundingClientRect(), k = b.width / +svg.getAttribute("width"); return { x: b.left + (c.x + c.w / 2) * k, y: b.top + (c.y + c.h / 2) * k }; });
  await t.page.mouse.dblclick(r.x, r.y);
  await t.page.waitForSelector(".fx-dlg .fx-dlg-grid", { timeout: 5000 }).catch(() => {});
  const v = await t.page.evaluate(() => [...document.querySelectorAll(".fx-dlg-grid tr")].map((r) => [...r.cells].map((c) => c.textContent).join(", ")).join("\n"));
  ok(v.includes("올해") && v.includes("2분기, 20, 12"), "두 번 누르면 공용 차트 데이터 창");
  ok(!!(await t.page.$(".fx-dlg-preview svg")), "차트 창 미리보기");
  await t.shot("out/hwp-feat-chart.png");
  await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForTimeout(300);
  ok(/차트/.test(await t.page.textContent("#status")), "저장 시도 결과 알림: " + await t.page.textContent("#status"));
  // 새 차트 넣기 — hwpx 는 진짜 차트 개체(자세한 시험은 hwp-chart-new.test.mjs)
  await t.page.locator(".hwppage").first().click({ position: { x: 200, y: 120 } });
  const n0 = await D(t, "return JSON.parse(doc.listCharts()).length");
  await t.page.locator(".fx-btn", { hasText: /^차트$/ }).click(); await t.page.waitForSelector(".fx-dlg");
  await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForTimeout(1200);
  const n1 = await D(t, "return JSON.parse(doc.listCharts()).length");
  ok(n1 === n0 + 1, `차트 넣기 → 차트 개체 하나 더 (${n0}→${n1})`);
  await t.shot("out/hwp-feat-chart-new.png");
  ok(t.errors.length === 0, "오류 없음");
  await t.close();
}
await run("t.hwpx", "hwpx");
await run("t.hwp", "hwp");
stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
