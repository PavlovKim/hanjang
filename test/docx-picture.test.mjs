// docx 그림 밝기·대비·자르기: 그림을 넣고 고른 뒤 「그림」 메뉴로 밝기 +20%·대비 -20% · 자르기 창(위 10%·왼쪽 20%) → 화면 → 저장(a:lum · a:srcRect) → 다시 열어도 유지 · 원래대로
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import fs from "node:fs";
import { execFileSync } from "node:child_process";
process.chdir(new URL(".", import.meta.url).pathname);   // 어디서 실행해도 test/ 기준 경로로
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const png = "data:image/png;base64," + fs.readFileSync("samples/pptx-img.png").toString("base64");
const t = await open("t.docx"); const p = t.page; await p.waitForTimeout(1200);
await p.getByText("솔숲 도서관 운영 보고서").first().click(); await p.keyboard.press("End"); await p.keyboard.press("Enter");
await p.evaluate((src) => { const v = window.__fxDocx.view; v.dispatch(v.state.tr.replaceSelectionWith(v.state.schema.nodes.image.create({ src, width: 240, height: 180, alt: "시험그림" }))); }, png);
await p.waitForTimeout(600);
const imgEl = () => p.locator('.layout-page img[alt="시험그림"]').first();
const pick = async () => { const b = await imgEl().boundingBox(); await p.mouse.click(b.x + b.width / 2, b.y + b.height / 2); await p.waitForTimeout(500); };
const attrs = () => p.evaluate(() => { let o; window.__fxDocx.view.state.doc.descendants((x) => { if (x.type.name === "image" && x.attrs.alt === "시험그림") o = { ...x.attrs, src: null }; }); return o; });
const menu = async () => { await pick(); await p.locator(".fxd-pop .fxd-btn", { hasText: "그림" }).click(); await p.waitForTimeout(200); };
await menu();
ok(await p.locator(".fxd-lumbtn").count() === 10, "그림을 고르면 「그림」 메뉴(밝기·대비 단추)");
await p.locator('[data-lum="bright:20"]').click(); await p.waitForTimeout(400);
await menu(); await p.locator('[data-lum="contrast:-20"]').click(); await p.waitForTimeout(600);
let a = await attrs();
ok(a.fxLum && a.fxLum.bright === 20 && a.fxLum.contrast === -20, "밝기 +20% · 대비 -20% " + JSON.stringify(a.fxLum));
const filt = await p.evaluate(() => { const i = document.querySelector('.layout-page img[alt="시험그림"]'); for (let e = i; e && !e.classList.contains("layout-page"); e = e.parentElement) if (e.style.filter) return e.style.filter; return ""; });
ok(/url\(["']?#fxlum_200_m200/.test(filt), "화면에 밝기·대비 SVG 필터: " + filt);
// Word 식: c' = (c−0.5)·k + 0.5 + b, k = 1+contrast(음수일 때) → 대비 -20%: k 0.8, 밝기 +20%: 절편 0.3
const fe = await p.evaluate(() => { const f = document.querySelector("#fxlum_200_m200 feFuncR"); return f && { t: f.getAttribute("type"), s: +f.getAttribute("slope"), i: +f.getAttribute("intercept") }; });
ok(fe && fe.t === "linear" && Math.abs(fe.s - 0.8) < 1e-6 && Math.abs(fe.i - 0.3) < 1e-6, "feComponentTransfer 기울기·절편 " + JSON.stringify(fe));
{ // 실제 화면 색 = 필터를 뺀 같은 화면 색에 Word 식을 적용한 값(그림 전체 평균, 허용 2/255)
  await p.getByText("솔숲 도서관 운영 보고서").first().click(); await p.waitForTimeout(400);
  const holder = await p.evaluateHandle(() => { const i = document.querySelector('.layout-page img[alt="시험그림"]'); for (let e = i; e && !e.classList.contains("layout-page"); e = e.parentElement) if (e.style.filter) return e; return i; });
  const shot = (await imgEl().screenshot()).toString("base64");
  const f0 = await holder.evaluate((e) => { const f = e.style.filter; e.style.filter = "none"; return f; });
  const raw = (await imgEl().screenshot()).toString("base64");
  await holder.evaluate((e, f) => { e.style.filter = f; }, f0);
  const r = await p.evaluate(async ({ shot, raw }) => {
    const load = async (b) => { const i = new Image(); i.src = "data:image/png;base64," + b; await i.decode(); const c = document.createElement("canvas"); c.width = i.width; c.height = i.height; const x = c.getContext("2d"); x.drawImage(i, 0, 0); return x.getImageData(0, 0, i.width, i.height).data; };
    const da = await load(shot), dr = await load(raw), f = (v) => Math.max(0, Math.min(255, ((v / 255 - 0.5) * 0.8 + 0.5 + 0.2) * 255));
    let sa = 0, se = 0, so = 0, n = 0, worst = 0;
    for (let i = 0; i < da.length; i += 4) for (let k = 0; k < 3; k++) { sa += da[i + k]; se += f(dr[i + k]); so += dr[i + k]; n++; worst = Math.max(worst, Math.abs(da[i + k] - f(dr[i + k]))); }
    return { got: sa / n, want: se / n, orig: so / n, worst };
  }, { shot, raw });
  ok(Math.abs(r.got - r.want) < 2 && r.worst <= 3, `화면 색이 Word 식대로 (평균 ${r.got.toFixed(1)} / 기대 ${r.want.toFixed(1)}, 원래 ${r.orig.toFixed(1)}, 가장 큰 차이 ${r.worst.toFixed(1)})`);
}
{ // PDF 로 내보내도 밝기·대비가 그대로(필터를 SVG 쪽 그림 안에 함께 넣음): 그림 가운데 색이 화면과 같다
  const geo = await p.evaluate(() => { const i = document.querySelector('.layout-page img[alt="시험그림"]'), pg = i.closest(".layout-page"), a = pg.getBoundingClientRect(), b = i.getBoundingClientRect();
    return { k: [...document.querySelectorAll(".layout-page")].indexOf(pg) + 1, fx: (b.left + b.width / 2 - a.left) / a.width, fy: (b.top + b.height / 2 - a.top) / a.height }; });
  const scr = (await imgEl().screenshot()).toString("base64");
  await p.evaluate(() => { window.__pdfSent = null; window.__onMsg = (m) => { if (m.type === "exportPdf") { window.__pdfSent = Array.from(m.bytes instanceof Uint8Array ? m.bytes : new Uint8Array(m.bytes)); setTimeout(() => window.postMessage({ type: "exportPdfDone", ok: true, path: "/tmp/t.pdf" }, "*"), 10); } }; });
  await p.evaluate(() => globalThis.__fxDocxActions.exportPdf());
  await p.waitForFunction(() => window.__pdfSent, null, { timeout: 120000 });
  fs.writeFileSync("out/docx-picture.pdf", Buffer.from(await p.evaluate(() => window.__pdfSent)));
  execFileSync("pdftoppm", ["-png", "-r", "96", "-f", String(geo.k), "-l", String(geo.k), "-singlefile", "out/docx-picture.pdf", "out/docx-picture-pdf"]);
  const pdfPng = fs.readFileSync("out/docx-picture-pdf.png").toString("base64");
  const c = await p.evaluate(async ({ pdfPng, scr, geo }) => {
    const px = async (b, fx, fy) => { const i = new Image(); i.src = "data:image/png;base64," + b; await i.decode(); const cv = document.createElement("canvas"); cv.width = i.width; cv.height = i.height; const x = cv.getContext("2d"); x.drawImage(i, 0, 0); return [...x.getImageData(Math.round(i.width * fx), Math.round(i.height * fy), 1, 1).data].slice(0, 3); };
    return { pdf: await px(pdfPng, geo.fx, geo.fy), scr: await px(scr, 0.5, 0.5) };
  }, { pdfPng, scr, geo });
  // 화면 색에서 필터를 거꾸로 푼 원래 색과 비교: PDF 색이 원래 색보다 화면(필터 적용) 색에 훨씬 가깝다(쪽 그림 해상도 차이로 몇 px 어긋날 수 있음)
  const raw = c.scr.map((v) => ((v / 255 - 0.7) / 0.8 + 0.5) * 255), d = (a, b) => Math.hypot(...a.map((v, i) => v - b[i]));
  ok(d(c.pdf, c.scr) < 25 && d(c.pdf, c.scr) * 2 < d(c.pdf, raw), `PDF 의 그림 색도 밝기·대비 반영 (PDF ${c.pdf} / 화면 ${c.scr} / 필터 없으면 ${raw.map(Math.round)})`);
}
await menu(); await p.locator(".fxd-crop").click(); await p.waitForTimeout(300);
const rows = p.locator(".fxd-cropdlg .fxd-num");
await rows.nth(0).fill("10"); await rows.nth(2).fill("20");
await t.shot("out/docx-crop.png");
await p.locator(".fxd-cropdlg .fx-btn.primary").click(); await p.waitForTimeout(600);
a = await attrs();
ok(Math.abs(a.cropTop - 0.1) < 1e-6 && Math.abs(a.cropLeft - 0.2) < 1e-6 && a.width === 192 && a.height === 162, `자르기 값·틀 크기(배율 유지) ${a.cropTop}/${a.cropLeft} ${a.width}×${a.height}`);
const vb = await imgEl().evaluate((i) => i.style.getPropertyValue("object-view-box"));
ok(/inset\(10% 0% 0% 20%\)/.test(vb), "화면에서 정확히 잘라 보임(object-view-box) " + vb);
await t.shot("out/docx-picture.png");
const b = await t.save("out/docx-picture.docx");
const x = await (await JSZip.loadAsync(b)).file("word/document.xml").async("string");
const blip = (x.match(/<pic:blipFill>[\s\S]*?<\/pic:blipFill>/) || [""])[0];
ok(/<a:lum bright="20000" contrast="-20000"\/>/.test(blip), "저장: a:lum " + blip.slice(0, 160));
ok(/<a:srcRect [^>]*l="20000"[^>]*\/>/.test(blip) && /t="10000"/.test(blip), "저장: a:srcRect");
fs.copyFileSync("out/docx-picture.docx", "samples/picture-rt.docx");
const t2 = await open("picture-rt.docx"); const p2 = t2.page; await p2.waitForTimeout(1500);
const a2 = await p2.evaluate(() => { let o; window.__fxDocx.view.state.doc.descendants((x) => { if (x.type.name === "image") o = { lum: x.attrs.fxLum, t: x.attrs.cropTop, l: x.attrs.cropLeft }; }); return o; });
ok(a2 && a2.lum && a2.lum.bright === 20 && a2.lum.contrast === -20 && Math.abs(a2.t - 0.1) < 1e-6 && Math.abs(a2.l - 0.2) < 1e-6, "다시 열어도 밝기·대비·자르기 " + JSON.stringify(a2));
ok(await p2.evaluate(() => [...document.querySelectorAll(".layout-page *")].some((e) => /fxlum_200_m200/.test(e.style.filter))), "다시 연 화면에도 밝기 반영");
await t2.close(); fs.unlinkSync("samples/picture-rt.docx");
// 원래대로
await menu(); await p.locator(".fxd-imgreset").click(); await p.waitForTimeout(500);
a = await attrs();
ok(!a.fxLum && !a.cropTop && !a.cropLeft && a.width === 240 && a.height === 180, `원래대로 ${a.width}×${a.height}`);
// 자르기 손잡이(Word·pptx 처럼): 그림 고르고 「자르기」 → 검은 손잡이 8개 + 원래 그림 흐리게 → 왼쪽 막대를 20% 끌기 → 위 막대 10% → Shift+오른쪽 아래 꺾쇠(비율 유지) → Esc
await pick();
await p.locator(".fxd-cropbtn").click(); await p.waitForTimeout(300);
ok(await p.locator(".fxd-croph").count() === 8 && await p.locator(".fxd-cropghost").count() === 1, "「자르기」 → 검은 손잡이 8개 · 원래 그림(흐리게)");
const hb = async (h) => { const b = await p.locator(".fxd-croph-" + h).boundingBox(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; };
const fb = async () => p.locator(".fxd-cropframe").boundingBox();
const dragBy = async (h, dx, dy, shift) => { const c = await hb(h); if (shift) await p.keyboard.down("Shift"); await p.mouse.move(c.x, c.y); await p.mouse.down(); await p.mouse.move(c.x + dx / 2, c.y + dy / 2, { steps: 3 }); await p.mouse.move(c.x + dx, c.y + dy, { steps: 3 }); await p.mouse.up(); if (shift) await p.keyboard.up("Shift"); await p.waitForTimeout(500); };
const f0 = await fb();
await dragBy("w", f0.width * 0.2, 0);
a = await attrs();
ok(Math.abs(a.cropLeft - 0.2) < 0.01 && Math.abs(a.width - 192) <= 2 && a.height === 180, `왼쪽 손잡이 끌기 → 왼쪽 20% 잘림, 틀 ${a.width}×${a.height} (${a.cropLeft})`);
ok(await p.locator(".fxd-croph").count() === 8, "끈 뒤에도 자르기 모드 유지");
const f1 = await fb();
await dragBy("n", 0, f1.height * 0.1);
a = await attrs();
ok(Math.abs(a.cropTop - 0.1) < 0.01 && Math.abs(a.height - 162) <= 2, `위 손잡이 → 위 10% (${a.cropTop?.toFixed(3)}, 높이 ${a.height})`);
const asp0 = a.width / a.height, f2 = await fb();
await dragBy("se", -f2.width * 0.25, -f2.height * 0.05, true);
a = await attrs();
ok(a.cropRight > 0.05 && a.cropBottom > 0.05 && Math.abs(a.width / a.height - asp0) < 0.03, `Shift+모서리 → 비율 유지 (${asp0.toFixed(3)} → ${(a.width / a.height).toFixed(3)}, 오른쪽 ${a.cropRight.toFixed(3)} 아래 ${a.cropBottom.toFixed(3)})`);
const vb2 = await imgEl().evaluate((i) => i.style.getPropertyValue("object-view-box"));
ok(/inset\(10(\.\d+)?% /.test(vb2), "쪽 화면도 잘린 그림: " + vb2);
await t.shot("out/docx-crophandles.png");
await p.keyboard.press("Escape"); await p.waitForTimeout(300);
ok(await p.locator(".fxd-croph").count() === 0, "Esc → 자르기 끝(손잡이 사라짐)");
{ const x3 = await (await JSZip.loadAsync(await t.save("out/docx-picture2.docx"))).file("word/document.xml").async("string");
  const sr = /<a:srcRect ([^>]*)\/>/.exec(x3); ok(sr && /l="2\d{4}"/.test(sr[1]) && /t="1\d{4}"/.test(sr[1]) && /r="\d+"/.test(sr[1]) && /b="\d+"/.test(sr[1]), "저장: 손잡이로 자른 값 a:srcRect " + (sr && sr[1])); }
await pick(); await p.locator(".fxd-cropbtn").click(); await p.waitForTimeout(300);
await p.mouse.click(5, 400); await p.waitForTimeout(300);
ok(await p.locator(".fxd-croph").count() === 0, "그림 밖을 누르면 자르기 끝");
ok(t.errors.length === 0 && t2.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.concat(t2.errors).join("|").slice(0, 300));
await t.close(); stop();
