// hwp·hwpx 편집기(ed/hwp.js) 시험 — node test/hwp.test.mjs
// 글자 넣기·서식·문단·표·그림·도형(옮기기·크기)·쪽 나누기·되돌리기·찾아 바꾸기 → 저장 → 다시 열어 확인
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url"; import { execFileSync } from "node:child_process";
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (cond, what) => { console.log((cond ? "  ok   " : "  FAIL ") + what); if (!cond) fails++; };
const RED = path.join(HERE, "samples/_red.png");
// 시험용 빨간 그림(40×30)
{
  const zlib = await import("node:zlib");
  const w = 40, h = 30, raw = Buffer.concat(Array.from({ length: h }, () => Buffer.from([0, ...Array(w).fill([220, 30, 30]).flat()])));
  const crcT = []; for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; crcT[n] = c >>> 0; }
  const crc = (b) => { let c = 0xffffffff; for (const x of b) c = crcT[(c ^ x) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const ch = (t, d) => { const l = Buffer.alloc(4); l.writeUInt32BE(d.length); const td = Buffer.concat([Buffer.from(t), d]); const c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([l, td, c]); };
  const ih = Buffer.alloc(13); ih.writeUInt32BE(w, 0); ih.writeUInt32BE(h, 4); ih[8] = 8; ih[9] = 2;
  fs.writeFileSync(RED, Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), ch("IHDR", ih), ch("IDAT", zlib.deflateSync(raw)), ch("IEND", Buffer.alloc(0))]));
}

// 쪽 좌표 → 화면 좌표
const screenOf = (t, page, x, y) => t.page.evaluate(([page, x, y]) => {
  const box = document.querySelectorAll(".hwppage")[page]; const svg = box.querySelector("svg"); const r = svg.getBoundingClientRect();
  const k = r.width / (+svg.getAttribute("width")); return { x: r.left + x * k, y: r.top + y * k, k };
}, [page, x, y]);
const D = (t, fn, arg) => t.page.evaluate(([src, arg]) => { const S = window.__fraxgenState(); const doc = S.doc; return (new Function("S", "doc", "arg", src))(S, doc, arg); }, [fn, arg]);
// 본문 문단 p 의 글자 off 자리를 누른다
async function clickAt(t, para, off) {
  const r = JSON.parse(await D(t, "return doc.getCursorRect(0, arg[0], arg[1])", [para, off]));
  await t.page.evaluate((y) => window.scrollTo(0, 0), 0);
  const s = await screenOf(t, r.pageIndex, r.x + 0.5, r.y + r.height / 2);
  await t.page.mouse.click(s.x, s.y);
}
const ctrls = (t, page = 0) => D(t, "return JSON.parse(doc.getPageControlLayout(arg)).controls.filter(c=>c.type!=='table').map(c=>({type:c.type,x:c.x,y:c.y,w:c.w,h:c.h,ppi:c.paraIdx,ci:c.controlIdx,z:c.zOrder}))", page);
const objCount = async (t, kind) => JSON.parse(await D(t, "return doc.getObjects()")).filter((o) => o.kind === kind).length;
const bodyText = (t) => D(t, "let s='';for(let i=0;i<doc.getParagraphCount(0);i++){try{s+=doc.getTextRange(0,i,0,doc.getParagraphLength(0,i))+'\\n'}catch{}}return s");
const charAt = async (t, p, o) => JSON.parse(await D(t, "return doc.getCharPropertiesAt(0,arg[0],arg[1])", [p, o]));

async function editSession(file, outName) {
  console.log(`\n== ${file} 편집`);
  const t = await open(file);
  await t.page.waitForTimeout(500);
  // 글자만 있는 첫 문단(표·그림이 없는)
  const P = await D(t, "const busy=new Set(JSON.parse(doc.getObjects()).map(o=>o.para));for(let i=0;i<doc.getParagraphCount(0);i++){if(!busy.has(i)&&doc.getParagraphLength(0,i)>2)return i}return 0");
  console.log("  (본문 문단 " + P + ")");
  // 1) 첫 문단 맨 앞을 누르고 한글 입력
  await clickAt(t, P, 0);
  await t.page.keyboard.insertText("한글시험");
  await t.page.keyboard.type("AB");
  const txt = await D(t, "return doc.getTextRange(0,arg,0,6)", P);
  ok(txt === "한글시험AB", `글자 넣기 → "${txt}"`);
  // 2) 방금 친 6글자 고르기(Shift+←) → 크기 20 · 글꼴 · 색 · 형광펜 · 굵게
  for (let i = 0; i < 6; i++) await t.page.keyboard.press("Shift+ArrowLeft");
  await t.page.fill(".hwpsize", "20"); await t.page.press(".hwpsize", "Enter");
  await t.page.selectOption(".hwpfont", "맑은 고딕");
  await t.page.click('button[title="글자 색 고르기"]'); await t.page.click('.fx-swatches span[data-c="#0070C0"]');
  await t.page.click('button[title="형광펜 고르기"]'); await t.page.click('.fx-swatches span[data-c="#FFFF00"]');
  await t.page.click('button[title^="굵게"]');
  let c = await charAt(t, P, 2);
  ok(c.fontSize === 2000, `글자 크기 20pt (${c.fontSize})`);
  ok(c.fontFamily === "맑은 고딕", `글꼴 맑은 고딕 (${c.fontFamily})`);
  ok(c.textColor === "#0070c0", `글자 색 (${c.textColor})`);
  ok(c.shadeColor === "#ffff00", `형광펜 (${c.shadeColor})`);
  ok(c.bold === true, "굵게");
  await t.page.click('button[title^="글자 크게"]');
  c = await charAt(t, P, 2); ok(c.fontSize === 2400, `크게 → 24pt (${c.fontSize})`);
  const c7 = await charAt(t, P, 7); ok(c7.fontSize !== 2400, "고르지 않은 글자는 그대로");
  // 3) 문단: 가운데 · 줄 간격 200%
  await t.page.click('button[title="가운데 맞춤"]');
  await t.page.selectOption(".hwpls", "200");
  const pp = JSON.parse(await D(t, "return doc.getParaPropertiesAt(0,arg)", P));
  ok(pp.alignment === "center", `가운데 맞춤 (${pp.alignment})`);
  ok(Math.round(pp.lineSpacing) === 200, `줄 간격 200% (${pp.lineSpacing})`);
  await t.page.click('button[title^="왼쪽 여백 늘리기"]');
  ok(JSON.parse(await D(t, "return doc.getParaPropertiesAt(0,arg)", P)).marginLeftRaw === 2000, "왼쪽 여백 늘리기");
  // 고른 것 없이 서식 → 다음 입력에
  await t.page.keyboard.press("End");
  await t.page.click('button[title^="기울임"]');
  await t.page.keyboard.insertText("기울");
  const plen = await D(t, "return doc.getParagraphLength(0,arg)", P);
  ok((await charAt(t, P, plen - 1)).italic === true, "고른 것 없이 기울임 → 다음 글자에 적용");
  await t.shot(`out/hwp-${outName}-1fmt.png`);

  // 4) 표 2×3 넣기 → 칸에 글자 → 오른쪽 단추로 아래 줄 넣기 · 오른쪽 칸 넣기
  const tbl0 = await objCount(t, "table");
  await t.page.keyboard.press("End"); await t.page.keyboard.press("Enter");
  await t.page.click('button[title="표"]');
  await t.page.hover('.hwpgc[data-r="1"][data-c="2"]');
  await t.page.click('.hwpgc[data-r="1"][data-c="2"]');
  ok(await objCount(t, "table") === tbl0 + 1, "표 넣기");
  const tpos = await t.page.evaluate(() => window.__fraxgenState()._t.pos);
  ok(tpos && tpos.path && tpos.path[0].cellIndex === 0, "캐럿이 새 표 첫 칸으로");
  await t.page.keyboard.insertText("칸글");
  const cellTxt = await D(t, "const p=arg;return doc.getTextInCellByPath(p.sec,p.ppi,JSON.stringify(p.path),0,2)", tpos);
  ok(cellTxt === "칸글", `칸에 글자 넣기 → "${cellTxt}"`);
  const dims = () => D(t, "const p=arg;return JSON.parse(doc.getTableDimensionsByPath(p.sec,p.ppi,JSON.stringify(p.path)))", tpos);
  ok((await dims()).rowCount === 2 && (await dims()).colCount === 3, "2×3 표");
  const cr = await t.page.evaluate(() => document.querySelector(".hwpcaret").getBoundingClientRect().toJSON());
  await t.page.mouse.click(cr.x + 3, cr.y + cr.height / 2, { button: "right" });
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("아래에 줄 넣기"))');
  ok((await dims()).rowCount === 3, `아래에 줄 넣기 → ${(await dims()).rowCount}줄`);
  await t.page.mouse.click(cr.x + 3, cr.y + cr.height / 2, { button: "right" });
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("오른쪽에 칸 넣기"))');
  ok((await dims()).colCount === 4, `오른쪽에 칸 넣기 → ${(await dims()).colCount}칸`);
  await t.page.mouse.click(cr.x + 3, cr.y + cr.height / 2, { button: "right" });
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("칸 지우기"))');
  ok((await dims()).colCount === 3, `칸 지우기 → ${(await dims()).colCount}칸`);

  // 5) 그림 넣기 (본문 첫 문단 끝에서)
  await clickAt(t, P, 2);
  const pic0 = await objCount(t, "picture");
  const [fc] = await Promise.all([t.page.waitForEvent("filechooser"), t.page.click('button[title^="그림 넣기"]')]);
  await fc.setFiles(RED);
  await t.page.waitForFunction((n) => JSON.parse(window.__fraxgenState().doc.getObjects()).filter((o) => o.kind === "picture").length > n, pic0);
  ok(await objCount(t, "picture") === pic0 + 1, "그림 넣기");
  ok(await t.page.evaluate(() => { const s = window.__fraxgenState()._t.selObj; return !!(s && s.type === "image"); }), "넣은 그림이 골라짐");
  await t.page.keyboard.press("Escape");

  // 6) 사각형 넣기 → 끌어 옮기기 → 손잡이로 크기 → 맨 뒤로
  await clickAt(t, P, 0);
  const sh0 = await objCount(t, "shape");
  await t.page.click('button[title="도형"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("사각형"))');
  ok(await objCount(t, "shape") === sh0 + 1, "사각형 넣기");
  let sel = await t.page.evaluate(() => { const s = window.__fraxgenState()._t.selObj; return s && { ...s }; });
  ok(sel && sel.type === "shape", "넣은 사각형이 골라짐");
  const props = () => D(t, "const o=arg;return JSON.parse(doc.getShapeProperties(o.sec,o.ppi,o.ci))", sel);
  const before = await props();
  const bx = await t.page.evaluate(() => document.querySelector(".hwpobj").getBoundingClientRect().toJSON());
  ok(bx.width > 20 && bx.height > 20, `고름 상자 보임 ${Math.round(bx.width)}×${Math.round(bx.height)}`);
  // 옮기기
  await t.page.mouse.move(bx.x + bx.width / 2, bx.y + bx.height / 2);
  await t.page.mouse.down(); await t.page.mouse.move(bx.x + bx.width / 2 + 40, bx.y + bx.height / 2 + 30, { steps: 5 }); await t.page.mouse.up();
  const moved = await props();
  const k = (await screenOf(t, 0, 0, 0)).k;
  ok(Math.abs(moved.horzOffset - before.horzOffset - 40 / k * 75) < 200 && Math.abs(moved.vertOffset - before.vertOffset - 30 / k * 75) < 200, `끌어 옮기기 Δ=(${moved.horzOffset - before.horzOffset}, ${moved.vertOffset - before.vertOffset})HU`);
  // 크기(오른쪽 아래 손잡이)
  const hd = await t.page.evaluate(() => document.querySelector(".hwphandle.h-se").getBoundingClientRect().toJSON());
  await t.page.mouse.move(hd.x + 4, hd.y + 4); await t.page.mouse.down(); await t.page.mouse.move(hd.x + 4 + 50, hd.y + 4 + 25, { steps: 5 }); await t.page.mouse.up();
  const sized = await props();
  ok(Math.abs(sized.width - before.width - 50 / k * 75) < 200 && Math.abs(sized.height - before.height - 25 / k * 75) < 200, `크기 바꾸기 ${before.width}×${before.height} → ${sized.width}×${sized.height}`);
  ok(sized.horzOffset === moved.horzOffset, "오른쪽 아래 손잡이는 자리 그대로");
  // 왼쪽 위 손잡이 → 자리와 크기가 같이 바뀜
  const hn = await t.page.evaluate(() => document.querySelector(".hwphandle.h-nw").getBoundingClientRect().toJSON());
  await t.page.mouse.move(hn.x + 4, hn.y + 4); await t.page.mouse.down(); await t.page.mouse.move(hn.x + 4 - 20, hn.y + 4 - 10, { steps: 3 }); await t.page.mouse.up();
  const nw = await props();
  ok(nw.width > sized.width && nw.horzOffset < sized.horzOffset, `왼쪽 위 손잡이 (${nw.horzOffset}, ${nw.width})`);
  // 화살표로 1mm 옮기기
  await t.page.keyboard.press("ArrowRight");
  ok((await props()).horzOffset === nw.horzOffset + 283, "→ 키로 1mm 옮기기");
  // 회전 · 반전 · 채우기 · 선
  await t.page.click('button[title="오른쪽으로 90° 돌리기"]');
  ok((await props()).rotationAngle === 90, `오른쪽으로 90° → ${(await props()).rotationAngle}`);
  await t.page.click('button[title="왼쪽으로 90° 돌리기"]'); await t.page.click('button[title="왼쪽으로 90° 돌리기"]');
  ok((await props()).rotationAngle === 270, `왼쪽으로 90° 두 번 → ${(await props()).rotationAngle}`);
  // 회전 손잡이를 오른쪽 옆으로 끌면 90°
  const box = await t.page.evaluate(() => document.querySelector(".hwpobj").getBoundingClientRect().toJSON());
  const rh = await t.page.evaluate(() => document.querySelector(".hwprot").getBoundingClientRect().toJSON());
  await t.page.mouse.move(rh.x + rh.width / 2, rh.y + rh.height / 2); await t.page.mouse.down();
  await t.page.mouse.move(box.x + box.width / 2 + 200, box.y + box.height / 2, { steps: 6 }); await t.page.mouse.up();
  ok((await props()).rotationAngle === 90, `회전 손잡이로 돌리기 → ${(await props()).rotationAngle}°`);
  await t.page.click('button[title="좌우 반전"]'); await t.page.click('button[title="상하 반전"]');
  ok((await props()).horzFlip === true && (await props()).vertFlip === true, "좌우·상하 반전");
  await t.page.click('button[title="채우기 색"]'); await t.page.click('.fx-swatches span[data-c="#ED7D31"]');
  ok((await props()).fillBgColor === 0x317ded && (await props()).fillType === "solid", `채우기 색 (${(await props()).fillBgColor.toString(16)})`);
  await t.page.click('button[title="선 색·굵기·종류"]'); await t.page.click('.fx-swatches span[data-c="#C00000"]');
  await t.page.click('button[title="선 색·굵기·종류"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("0.5mm"))');
  await t.page.click('button[title="선 색·굵기·종류"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("파선"))');
  const lp = await props();
  ok(lp.borderColor === 0x0000c0 && lp.borderWidth === 142 && lp.lineType === 2, `선 색·굵기·종류 (${lp.borderColor.toString(16)} ${lp.borderWidth} ${lp.lineType})`);
  // 그림: 돌리기 · 반전 · 테두리
  const picSel = await D(t, "const o=JSON.parse(doc.getObjects()).filter(x=>x.kind==='picture');return o[o.length-1]");
  const shotSel = sel;
  {
    // 그림이 있는 쪽을 찾고(표본에 따라 첫 쪽 아래쪽이나 다음 쪽일 수 있음) 화면 가운데로 굴린 뒤 누른다
    const pr = JSON.parse(await D(t, "const o=arg;for(let i=0;i<doc.pageCount();i++){const c=JSON.parse(doc.getPageControlLayout(i)).controls.find(c=>c.type==='image'&&c.paraIdx===o.para&&c.controlIdx===o.controlIndex);if(c)return JSON.stringify({...c,page:i})}return 'null'", picSel));
    if (pr) {
      await t.page.keyboard.press("Escape");
      await t.page.evaluate(([pg, y]) => { const svg = document.querySelectorAll(".hwppage")[pg].querySelector("svg"); const r = svg.getBoundingClientRect(); window.scrollBy(0, r.top + y * (r.width / +svg.getAttribute("width")) - innerHeight / 2); }, [pr.page, pr.y + pr.h / 2]);
      const s2 = await screenOf(t, pr.page, pr.x + pr.w / 2, pr.y + pr.h / 2);
      await t.page.mouse.click(s2.x, s2.y);
      const ps = await t.page.evaluate(() => { const s = window.__fraxgenState()._t.selObj; return s && s.type; });
      ok(ps === "image", "그림 눌러 고르기");
      await t.page.click('button[title="오른쪽으로 90° 돌리기"]'); await t.page.click('button[title="좌우 반전"]');
      const pp2 = JSON.parse(await D(t, "const o=arg;return doc.getPictureProperties(0,o.para,o.controlIndex)", picSel));
      ok(pp2.rotationAngle === 90 && pp2.horzFlip === true, `그림 돌리기·반전 (${pp2.rotationAngle} ${pp2.horzFlip})`);
    } else ok(false, "그림 자리 못 찾음");
    await t.page.evaluate(() => window.scrollTo(0, 0));   // 뒤 단계는 맨 위 화면을 기준으로 누른다
  }
  // 사각형을 다시 고른다
  await t.page.evaluate((o) => { 0; }, shotSel);
  {
    const r2 = JSON.parse(await D(t, "const o=arg;return doc.getShapeBBox(o.sec,o.ppi,o.ci)", sel));
    await t.page.keyboard.press("Escape");
    const s3 = await screenOf(t, r2.pageIndex, r2.x + 3, r2.y + r2.height / 2);
    await t.page.mouse.click(s3.x, s3.y);
  }
  await t.shot(`out/hwp-${outName}-2shape.png`);

  // 7) 타원 넣고 Delete 로 지우기, 되돌리기로 살리기, 다시 하기로 지우기
  await t.page.keyboard.press("Escape");
  await t.page.click('button[title="도형"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("타원"))');
  const n1 = await objCount(t, "shape");
  // 맨 뒤로(오른쪽 단추 메뉴) — 타원이 사각형보다 뒤로
  const el = await t.page.evaluate(() => { const s = window.__fraxgenState()._t.selObj; return s && { ...s }; });
  const zOf = (o) => D(t, "const o=arg;return JSON.parse(doc.getShapeProperties(o.sec,o.ppi,o.ci)).zOrder", o);
  ok(await zOf(el) > await zOf(sel), `새 타원이 앞 (${await zOf(el)} > ${await zOf(sel)})`);
  const bx2 = await t.page.evaluate(() => document.querySelector(".hwpobj").getBoundingClientRect().toJSON());
  await t.page.mouse.click(bx2.x + bx2.width / 2, bx2.y + bx2.height / 2, { button: "right" });
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("맨 뒤로"))');
  ok(await zOf(el) < await zOf(sel), `맨 뒤로 → 타원 z ${await zOf(el)} < 사각형 z ${await zOf(sel)}`);
  await t.page.keyboard.press("Delete");
  ok(await objCount(t, "shape") === n1 - 1, "Delete 로 개체 지우기");
  await t.page.keyboard.press("Control+z");
  ok(await objCount(t, "shape") === n1, "되돌리기(Ctrl+Z)로 살리기");
  await t.page.keyboard.press("Control+y");
  ok(await objCount(t, "shape") === n1 - 1, "다시 하기(Ctrl+Y)");
  // 글상자: 넣고 안쪽 눌러 글자 치기
  await clickAt(t, P, 0);
  await t.page.click('button[title="도형"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("글상자"))');
  const tbx = await t.page.evaluate(() => { const s = window.__fraxgenState()._t.selObj; return s && { ...s }; });
  // 다른 개체와 겹치지 않게 Shift+→/↓ (5mm 씩) 로 옮긴다
  for (let i = 0; i < 20; i++) await t.page.keyboard.press("Shift+ArrowRight");
  for (let i = 0; i < 3; i++) await t.page.keyboard.press("Shift+ArrowDown");
  const tbr = JSON.parse(await D(t, "const o=arg;return doc.getShapeBBox(o.sec,o.ppi,o.ci)", tbx));
  await t.page.keyboard.press("Escape");
  await t.page.waitForTimeout(700);
  const ts = await screenOf(t, tbr.pageIndex, tbr.x + 15, tbr.y + 15);
  await t.page.mouse.click(ts.x, ts.y);
  const tpos2 = await t.page.evaluate(() => window.__fraxgenState()._t.pos);
  ok(tpos2 && tpos2.path && tpos2.path[0].controlIndex === tbx.ci, "글상자 안쪽 누르면 글자 편집");
  await t.page.keyboard.insertText("상자글");
  const tbt = tpos2 && tpos2.path ? await D(t, "const p=arg;return doc.getTextInCellByPath(p.sec,p.ppi,JSON.stringify(p.path),0,3)", tpos2) : "";
  ok(tbt === "상자글", `글상자 글자 → "${tbt}"`);

  // 8) 쪽 나누기 (Ctrl+Enter)
  // 개체가 덮지 않은 문단 끝을 누른다
  await clickAt(t, P, await D(t, "return doc.getParagraphLength(0,arg)", P));
  const pc = await D(t, "return doc.pageCount()");
  const pageOfPos = () => t.page.evaluate(() => { const S = window.__fraxgenState(), p = S._t.pos; return JSON.parse(S.doc.getCursorRect(p.sec, p.para, p.off)).pageIndex; });
  const pg0 = await pageOfPos();
  await t.page.keyboard.press("Control+Enter");
  const pg1 = await pageOfPos();
  ok(pg1 === pg0 + 1 && await D(t, "return doc.pageCount()") >= pc, `쪽 나누기: 캐럿 ${pg0 + 1} → ${pg1 + 1}쪽 (전체 ${pc} → ${await D(t, "return doc.pageCount()")}쪽)`);
  await t.page.keyboard.press("Control+z");
  ok(await D(t, "return doc.pageCount()") === pc && await pageOfPos() === pg0, "쪽 나누기 되돌리기");

  // 9) 모두 고르기 · 복사 글자
  // 문단 끝 두 글자("기울")를 고른다 — 앞쪽에는 그림·도형 자리가 있어 지우면 개체도 지워진다
  const endTxt = () => D(t, "const n=doc.getParagraphLength(0,arg);return doc.getTextRange(0,arg,n-2,2)", P);
  await clickAt(t, P, await D(t, "return doc.getParagraphLength(0,arg)", P));
  await t.page.keyboard.press("Shift+ArrowLeft"); await t.page.keyboard.press("Shift+ArrowLeft");
  const cp = await t.page.evaluate(() => { const ime = document.querySelector(".hwpime"); const dt = new DataTransfer(); const ev = new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true }); ime.dispatchEvent(ev); return dt.getData("text/plain"); });
  ok(cp === "기울", `복사 → "${cp}"`);
  await t.page.evaluate(() => { const ime = document.querySelector(".hwpime"); const dt = new DataTransfer(); dt.setData("text/plain", "붙임"); ime.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); });
  ok(await endTxt() === "붙임", "붙이기(고른 글자 바꿈)");
  await t.page.keyboard.press("Control+a");
  ok(await t.page.evaluate(() => !!window.__fraxgenState()._t.anchor), "모두 고르기");
  await t.page.keyboard.press("ArrowLeft");

  // 10) 찾아 바꾸기
  await t.page.fill('input.hwpfind >> nth=0', "붙임"); await t.page.fill('input.hwpfind >> nth=1', "기울");
  await t.page.click('button[title="모두 바꾸기"]');
  ok(await endTxt() === "기울", "찾아 바꾸기");

  ok((await t.dirtyCount()) > 5, `변경 알림 ${await t.dirtyCount()}번`);
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
  ok(t.external.length === 0, "바깥 요청 없음 " + t.external.join(" "));
  await t.shot(`out/hwp-${outName}-3all.png`);
  const bytes = await t.save(`out/${outName}`);
  ok(bytes.length > 1000, `저장 ${bytes.length}B`);
  const shapeP = await props(); const picP = JSON.parse(await D(t, "const o=JSON.parse(doc.getObjects()).filter(x=>x.kind==='picture');const q=o[o.length-1];return doc.getPictureProperties(0,q.para,q.controlIndex)"));
  const snap = { P, shapeP: { rotationAngle: shapeP.rotationAngle, horzFlip: shapeP.horzFlip, vertFlip: shapeP.vertFlip, fillBgColor: shapeP.fillBgColor, borderColor: shapeP.borderColor, borderWidth: shapeP.borderWidth, lineType: shapeP.lineType }, picP: { rotationAngle: picP.rotationAngle, horzFlip: picP.horzFlip }, sel, text: await bodyText(t), shapes: await objCount(t, "shape"), pics: await objCount(t, "picture"), tables: await objCount(t, "table"), pages: await D(t, "return doc.pageCount()") };
  await t.close();
  return { bytes, snap, P };
}

async function reopen(name, bytes, snap) {
  console.log(`\n== ${name} 다시 열기`);
  const f = path.join(HERE, "samples", name); fs.writeFileSync(f, bytes);
  try {
    const t = await open(name);
    await t.page.waitForTimeout(800);
    const txt = await bodyText(t);
    ok(txt.includes("한글시험AB"), `글자 남음 "${txt.slice(0, 40).replace(/\n/g, "⏎")}"`);
    ok(txt.includes("기울"), "다음 입력 서식 글자 남음");
    const c = await charAt(t, snap.P, 2);
    ok(c.fontSize === 2400 && c.bold && c.textColor === "#0070c0" && c.fontFamily === "맑은 고딕", `서식 남음 ${c.fontSize} ${c.bold} ${c.textColor} ${c.fontFamily} ${c.shadeColor}`);
    const pp = JSON.parse(await D(t, "return doc.getParaPropertiesAt(0,arg)", snap.P));
    ok(pp.alignment === "center" && Math.round(pp.lineSpacing) === 200, `문단 서식 남음 ${pp.alignment} ${pp.lineSpacing}`);
    ok(await objCount(t, "table") === snap.tables, `표 ${snap.tables}개`);
    ok(await objCount(t, "picture") === snap.pics, `그림 ${snap.pics}개`);
    ok(await objCount(t, "shape") === snap.shapes, `도형 ${snap.shapes}개`);
    const cs = await ctrls(t);
    const allc = []; for (let i = 0; i < await D(t, "return doc.pageCount()"); i++) allc.push(...await ctrls(t, i));
    ok(allc.some((x) => x.type === "image" && [30, 40].includes(Math.round(x.w)) && [30, 40].includes(Math.round(x.h))), "넣은 그림(40px) 보임 " + JSON.stringify(allc.filter((x) => x.type === "image").map((x) => [x.w, x.h])));
    const rs = JSON.parse(await D(t, "return JSON.stringify(JSON.parse(doc.getObjects()).filter(o=>o.kind==='shape').map(o=>JSON.parse(doc.getShapeProperties(0,o.para,o.controlIndex))))"));
    const want = snap.shapeP;
    ok(rs.some((p) => Object.keys(want).every((k) => p[k] === want[k])), "회전·반전·채우기·선 남음 " + JSON.stringify(want));
    const rp = JSON.parse(await D(t, "const o=JSON.parse(doc.getObjects()).filter(x=>x.kind==='picture');return JSON.stringify(o.map(q=>JSON.parse(doc.getPictureProperties(0,q.para,q.controlIndex))))"));
    ok(rp.some((p) => p.rotationAngle === snap.picP.rotationAngle && p.horzFlip === snap.picP.horzFlip), "그림 돌리기·반전 남음");
    ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | "));
    await t.shot(`out/hwp-${name}.png`);
    await t.close();
  } finally { fs.unlinkSync(f); }
}

const a = await editSession("t.hwpx", "rt.hwpx");
await reopen("_rt.hwpx", a.bytes, a.snap);
const b = await editSession("t.hwp", "rt.hwp");
await reopen("_rt.hwp", b.bytes, b.snap);

// 빈 틀
for (const f of ["blank.hwpx", "blank.hwp"]) {
  const src = path.join(HERE, "../ext/media/templates", f), dst = path.join(HERE, "samples", "_" + f);
  fs.copyFileSync(src, dst);
  try {
    const t = await open("_" + f);
    await clickAt(t, 0, 0); await t.page.keyboard.insertText("빈 문서");
    ok((await D(t, "return doc.getTextRange(0,0,0,4)")) === "빈 문서", `${f} 열고 글자 넣기`);
    ok(t.errors.length === 0, `${f} 오류 없음`);
    await t.close();
  } finally { fs.unlinkSync(dst); }
}

// LibreOffice(있으면) 로 저장한 hwp 를 읽어 보기
try {
  const out = path.join(HERE, "out"); fs.copyFileSync(path.join(HERE, "out/rt.hwp"), path.join(out, "lo_rt.hwp"));
  execFileSync("soffice", ["--headless", "--convert-to", "txt:Text", "--outdir", out, path.join(out, "lo_rt.hwp")], { stdio: "pipe", timeout: 120000 });
  const tx = fs.readFileSync(path.join(out, "lo_rt.txt"), "utf8");
  ok(tx.includes("한글시험AB"), "LibreOffice 로 저장한 hwp 읽힘");
} catch (e) { console.log("  (LibreOffice 확인 건너뜀 — 이 LibreOffice 는 HWP 5 형식을 못 읽음(원본 t.hwp 도 못 읽음))"); }
for (const f of ["lo_rt.hwp", "lo_rt.txt"]) { try { fs.unlinkSync(path.join(HERE, "out", f)); } catch {} }

fs.unlinkSync(RED);
stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
