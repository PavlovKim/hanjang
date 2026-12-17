// 그림 앞뒤 순서 · 그림 효과(밝기·대비·회색조·흑백·투명도) · 자르기 · 테두리 (node test/hwp-picture.test.mjs)
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen, fs, path, HERE } from "./hwp-help.mjs";
import zlib from "node:zlib";
// 빨간 40×30 PNG
const png = (() => {
  const w = 40, h = 30, raw = Buffer.concat(Array.from({ length: h }, () => Buffer.from([0, ...Array(w).fill([220, 30, 30]).flat()])));
  const T = []; for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; T[n] = c >>> 0; }
  const crc = (b) => { let c = 0xffffffff; for (const x of b) c = T[(c ^ x) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const ch = (t, d) => { const l = Buffer.alloc(4); l.writeUInt32BE(d.length); const td = Buffer.concat([Buffer.from(t), d]); const c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([l, td, c]); };
  const ih = Buffer.alloc(13); ih.writeUInt32BE(w, 0); ih.writeUInt32BE(h, 4); ih[8] = 8; ih[9] = 2;
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), ch("IHDR", ih), ch("IDAT", zlib.deflateSync(raw)), ch("IEND", Buffer.alloc(0))]);
})();
// 쪽 SVG 안에서 그림(<image)과 도형 경로의 앞뒤(나중에 그린 것이 앞)
const order = (t, page) => D(t, "const s=doc.renderPageSvg(arg);const i=s.lastIndexOf('<image'),r=s.lastIndexOf('fill=\"#ed7d31\"');return i>r?'image-front':'shape-front'", page);

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 그림`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, 1);
  // 도형(주황 채우기) 위에 그림을 겹친다
  await t.page.click('button[title="도형"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("사각형"))');
  await t.page.click('button[title="채우기 색"]'); await t.page.click('.fx-swatches span[data-c="#ED7D31"]');
  const shp = await D(t, "return T.selObj");
  await D(t, "return T.insertPictureBytes(new Uint8Array(arg), 'red.png', 'image/png', 0.5)", [...png]);
  await t.page.waitForTimeout(200);
  const pic = await D(t, "return T.selObj");
  ok(pic && pic.type === "image", "그림 넣고 고름");
  // 그림을 도형 자리로 옮겨 겹치게
  const sp = await DJ(t, "return doc.getShapeProperties(0,arg.ppi,arg.ci)", shp);
  await D(t, "return doc.setPictureProperties(0,arg[0].ppi,arg[0].ci,JSON.stringify({horzRelTo:'Paper',vertRelTo:'Paper',horzOffset:arg[1].horzOffset,vertOffset:arg[1].vertOffset,textWrap:'InFrontOfText'}))", [pic, sp]);
  await D(t, "T.renderAll(); T.selObj=arg", pic);
  const page = await D(t, "return T.selObj.page");
  const o0 = await order(t, page);
  // 우클릭 차림표: 맨 뒤로 / 맨 앞으로
  const lay = await DJ(t, "return JSON.stringify(JSON.parse(doc.getPageControlLayout(arg[0])).controls.find(c=>c.type==='image'&&c.paraIdx===arg[1].ppi&&c.controlIdx===arg[1].ci))", [page, pic]);
  const scr = await t.page.evaluate(([pg, x, y]) => { const b = document.querySelectorAll(".hwppage")[pg]; b.scrollIntoView({ block: "center" }); let r = b.getBoundingClientRect(); const S = window.__fraxgenState(), k = r.width / S._t.pages[pg].nat.w; window.scrollBy(0, r.top + y * k - innerHeight / 2); r = b.getBoundingClientRect(); return { x: r.left + x * k, y: r.top + y * k }; }, [page, lay.x + lay.w / 2, lay.y + lay.h / 2]);
  await t.page.mouse.click(scr.x, scr.y, { button: "right" });
  const items = await t.page.$$eval(".fx-menu .fx-item:not(.hwpoff) > span:first-child", (x) => x.map((e) => e.textContent));
  ok(items.includes("맨 뒤로") && items.includes("그림 효과·자르기…"), "그림 우클릭: 순서·효과 메뉴 켜짐");
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("맨 뒤로"))');
  const o1 = await order(t, page);
  // 그림이 도형 밑으로 가 우클릭하면 도형이 잡히므로, 그림을 고른 채 도형 단추 차림표로 맨 앞으로
  await D(t, "T.selObj=arg", pic); await t.page.click('button[title="도형"]');
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("맨 앞으로"))');
  const o2 = await order(t, page);
  ok(o1 === "shape-front" && o2 === "image-front", `그림 맨 뒤로 → 도형이 앞(${o0}→${o1}), 맨 앞으로 → 그림이 앞(${o2})`);
  // 그림 효과
  await D(t, "T.selObj=arg", pic);
  await t.page.click('button[title^="그림 효과"]');
  await t.page.selectOption('.hwpdlg [name="effect"]', "GrayScale");
  await t.page.fill('.hwpdlg [name="bright"]', "25"); await t.page.fill('.hwpdlg [name="contrast"]', "-10"); await t.page.fill('.hwpdlg [name="alpha"]', "30");
  await t.page.fill('.hwpdlg [name="cl"]', "2"); await t.page.fill('.hwpdlg [name="ct"]', "1"); await t.page.fill('.hwpdlg [name="bw"]', "0.5"); await t.page.selectOption('.hwpdlg [name="lt"]', "3");
  await t.page.click(".hwpdlg .fx-primary");
  const pp = await DJ(t, "return doc.getPictureProperties(0,arg.ppi,arg.ci)", pic);
  ok(pp.effect === "GrayScale" && pp.brightness === 25 && pp.contrast === -10, `효과 회색조·밝기·대비 (${pp.effect} ${pp.brightness} ${pp.contrast})`);
  ok(pp.cropLeft === 567 && pp.cropTop === 283, `자르기 (왼 ${pp.cropLeft}, 위 ${pp.cropTop})`);
  ok(pp.borderWidth === 142, `테두리 0.5mm (${pp.borderWidth})`);
  ok(pp.lineType === 3, `테두리 선 종류 파선 (${pp.lineType})`);
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await t.shot(`out/hwp-picture-${ext}.png`);
  await reopen(t, ext, async (u) => {
    const q = JSON.parse(await D(u, "const o=JSON.parse(doc.getObjects()).filter(x=>x.kind==='picture');const r=o.map(x=>JSON.parse(doc.getPictureProperties(0,x.para,x.controlIndex)));return JSON.stringify(r.find(x=>x.effect==='GrayScale')||null)"));
    ok(q && q.brightness === 25 && q.contrast === -10 && q.cropLeft === 567, "다시 열기: 효과·자르기 남음");
    ok(q && q.lineType === 3, "다시 열기: 테두리 선 종류 남음");
  });
  await t.close();
}
finish();
