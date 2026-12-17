// 표 편집기 도형 · 차트 시험: node test/sheet-shapes.test.mjs
// 원래 도형·차트 읽기 → 옮기기·크기·회전·대칭·색 → 새 도형·차트 → 저장 → JSZip·LibreOffice 확인 → 다시 열기
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(a === b, `${msg} (${JSON.stringify(a)}${a === b ? "" : " ≠ " + JSON.stringify(b)})`);
function lo(file, to) {
  const out = path.join(HERE, "out", "lo"); fs.mkdirSync(out, { recursive: true });
  execFileSync("soffice", ["--headless", "--convert-to", to, "--outdir", out, file], { stdio: "ignore", timeout: 120000 });
  return path.join(out, path.basename(file).replace(/\.[^.]+$/, "." + to.split(":")[0]));
}
const objs = (t) => t.page.evaluate(() => window.__fxSheet.objs().map((o) => ({ kind: o.kind, prst: o.prst, w: Math.round(o.w), h: Math.round(o.h), col: o.col, row: o.row, rot: o.rot || 0, flipH: !!o.flipH, fill: o.fill, line: o.line, name: o.name })));
const orect = (t, i) => t.page.evaluate((i) => window.__fxSheet.objRect(i), i);
const crect = (t, a) => t.page.evaluate((a) => window.__fxSheet.rect(a), a);

console.log("[1] 원래 도형 · 차트 읽기");
const t = await open("shapes.xlsx");
let L = await objs(t);
eq(L.map((o) => o.kind).join(","), "shape,shape,line,group,chart", "개체 5개 읽음");
eq(L[0].rot, 30, "회전 30° 읽음");
ok(await t.page.$$eval(".xs-obj.k-chart svg", (n) => n.length) > 0, "차트 그림");
// 차트가 칸 값 따라 바뀜
await t.page.evaluate(() => window.__fxSheet.select("B5"));
await t.page.keyboard.type("300"); await t.page.keyboard.press("Enter");
await t.page.waitForTimeout(100);
const live = await t.page.evaluate(() => { const o = window.__fxSheet.objs()[4]; return o.live && o.live.series[0].values[3]; });
eq(live, 300, "차트가 고친 값(300) 반영");

console.log("[2] 옮기기 · 크기 · 회전 · 대칭 · 색");
// 타원(1번) 옮기기: 끌기
let r = await orect(t, 1);
await t.page.mouse.move(r.x + r.w / 2, r.y + 8); await t.page.mouse.down(); await t.page.mouse.move(r.x + r.w / 2 + 64, r.y + 8 + 60, { steps: 6 }); await t.page.mouse.up();
L = await objs(t); eq(L[1].col, 8, "타원 오른쪽으로 한 칸 옮김(I열)");
// 크기: se 손잡이
const se = await t.page.$(".xs-obj.on .xs-h.h-se"); const sb = await se.boundingBox();
await t.page.mouse.move(sb.x + 4, sb.y + 4); await t.page.mouse.down(); await t.page.mouse.move(sb.x + 44, sb.y + 24, { steps: 5 }); await t.page.mouse.up();
L = await objs(t); ok(L[1].w >= 155 && L[1].w <= 165 && L[1].h >= 95 && L[1].h <= 105, `타원 크기 조절 ${L[1].w}x${L[1].h}`);
// 회전 손잡이 (Shift: 15°씩)
const rot = await t.page.$(".xs-obj.on .xs-h.h-rot"); const rb = await rot.boundingBox(); r = await orect(t, 1);
await t.page.mouse.move(rb.x + 6, rb.y + 6); await t.page.mouse.down(); await t.page.keyboard.down("Shift");
await t.page.mouse.move(r.x + r.w + 80, r.y + r.h / 2, { steps: 8 }); await t.page.mouse.up(); await t.page.keyboard.up("Shift");
L = await objs(t); eq(L[1].rot, 90, "회전 손잡이 90°(Shift 15° 단위)");
// 도형 서식 도구: 채우기 · 대칭
ok(await t.page.$eval(".xs-objtools", (n) => n.style.display !== "none"), "도형 고르면 도형 서식 도구 보임");
await t.page.click('#tools button[title="도형 채우기"]'); await t.page.click('.fx-swatches span[title="#FFFF00"]');
await t.page.click('#tools button[title="회전 · 대칭"]'); await t.page.click('.fx-menu .fx-item:has-text("좌우 대칭")');
L = await objs(t); eq(L[1].fill, "#FFFF00", "채우기 노랑"); eq(L[1].flipH, true, "좌우 대칭");
// 되돌리기
await t.page.keyboard.press("Control+z"); L = await objs(t); eq(L[1].flipH, false, "Ctrl+Z 대칭 되돌림");
await t.page.keyboard.press("Control+y"); L = await objs(t); eq(L[1].flipH, true, "Ctrl+Y 다시");

console.log("[3] 새 도형 · 글상자 · 차트");
await t.page.click('#tools button[title="도형 넣기"]'); await t.page.click('.fx-shapebtn[title="별"]');
let a = await crect(t, "K2"), b = await crect(t, "M8");
await t.page.mouse.move(a.x, a.y); await t.page.mouse.down(); await t.page.mouse.move(b.x, b.y, { steps: 6 }); await t.page.mouse.up();
await t.page.click('#tools button[title="도형 넣기"]'); await t.page.click('.fx-shapebtn[title="오른쪽 화살표"]');
a = await crect(t, "K10"); b = await crect(t, "M13");
await t.page.mouse.move(a.x, a.y); await t.page.mouse.down(); await t.page.mouse.move(b.x, b.y, { steps: 6 }); await t.page.mouse.up();
await t.page.click('#tools button[title="도형 넣기"]'); await t.page.click('.fx-shapebtn[title="글상자"]');
a = await crect(t, "H12"); b = await crect(t, "J14");
await t.page.mouse.move(a.x, a.y); await t.page.mouse.down(); await t.page.mouse.move(b.x, b.y, { steps: 6 }); await t.page.mouse.up();
await t.page.waitForTimeout(100);
await t.page.keyboard.type("새 글상자"); await t.page.keyboard.press("Escape");
L = await objs(t);
eq(L.slice(5).map((o) => o.prst + ":" + o.kind).join(","), "star5:shape,rightArrow:shape,rect:text", "새 도형 3개");
// 차트: A1:C5 골라서
await t.page.evaluate(() => window.__fxSheet.select("A1:C5"));
await t.page.click('#tools button[title^="차트 넣기"]');
await t.page.waitForTimeout(300);
L = await objs(t); eq(L[8] && L[8].kind, "chart", "새 차트 넣음");
const ns = await t.page.evaluate(() => window.__fxSheet.objs()[8].spec.series.map((s) => s.name + "=" + s.valRef).join(" | "));
eq(ns, "매출=매출!$B$2:$B$5 | 비용=매출!$C$2:$C$5", "차트 계열 참조");
// 새 차트를 끌어 아래(G27 근처)로
{ const cr = await orect(t, 8); const to = await crect(t, "H28"); await t.page.mouse.move(cr.x + 30, cr.y + 30); await t.page.mouse.down(); await t.page.mouse.move(to.x, to.y, { steps: 8 }); await t.page.mouse.up(); }
L = await objs(t); ok(L[8].row >= 24, "새 차트 끌어 옮김 (행 " + (L[8].row + 1) + ")");
// 빈 곳 눌러 선택 풀기
await t.page.mouse.click((await crect(t, "S30")).x, (await crect(t, "S30")).y);
await t.shot("out/sheet-shapes-edit.png");
ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
const bytes = await t.save("out/sheet-shapes.xlsx");
await t.close();

console.log("[4] 저장 파일 검사");
const z = await JSZip.loadAsync(bytes);
const names = Object.keys(z.files);
const dr = names.filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n));
eq(dr.length, 1, "그림판 하나");
const dx = await z.file(dr[0]).async("string");
eq((dx.match(/<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b/g) || []).length, 9, "앵커 9개(원래 5 + 새 4)");
const ids = [...dx.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((m) => m[1]);
eq(new Set(ids).size, ids.length, "cNvPr id 겹치지 않음");
ok(/원래 도형/.test(dx), "원래 도형 글자 보존");
ok(/prst="star5"/.test(dx) && /prst="rightArrow"/.test(dx), "새 도형 저장");
ok(/새 글상자/.test(dx), "글상자 글자 저장");
ok(/rot="5400000"/.test(dx) && /flipH="1"/.test(dx), "회전 90°·좌우 대칭 저장");
ok(/FFFF00/i.test(dx), "채우기 노랑 저장");
const charts = names.filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n));
eq(charts.length, 2, "차트 부품 2개");
const c1 = await z.file(charts.find((n) => /chart1\.xml$/.test(n))).async("string");
ok(/<c:v>300<\/c:v>/.test(c1), "원래 차트 캐시가 새 값(300)으로");
const ct = await z.file("[Content_Types].xml").async("string");
ok(charts.every((n) => ct.includes("/" + n)), "차트 콘텐츠 형식 등록");
const drel = await z.file(dr[0].replace("drawings/", "drawings/_rels/") + ".rels").async("string");
eq((drel.match(/relationships\/chart"/g) || []).length, 2, "그림판 → 차트 관계 2개");
// XML 모양 검사
for (const n of [...dr, ...charts, "xl/worksheets/sheet1.xml", "[Content_Types].xml", dr[0].replace("drawings/", "drawings/_rels/") + ".rels"]) { try { execFileSync("python3", ["-c", "import sys,xml.dom.minidom as m; m.parseString(sys.stdin.buffer.read())"], { input: await z.file(n).async("string") }); ok(true, n + " XML 올바름"); } catch { ok(false, n + " XML 오류"); } }

console.log("[5] LibreOffice 로 그리기 · 다시 열기");
const png = lo(path.join(HERE, "out/sheet-shapes.xlsx"), "png");
ok(fs.existsSync(png) && fs.statSync(png).size > 20000, "LibreOffice PNG " + png);
fs.copyFileSync(png, path.join(HERE, "out/sheet-shapes-lo.png"));
const t2 = await open("../out/sheet-shapes.xlsx");
const L2 = await objs(t2);
eq(L2.length, 9, "다시 열어도 개체 9개");
eq(L2.filter((o) => o.kind === "chart").length, 2, "다시 열어도 차트 2개");
await t2.shot("out/sheet-shapes-reopen.png");
ok(t2.errors.length === 0, "페이지 오류 없음 " + t2.errors.join(" | "));
await t2.close();
stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과"); process.exit(fails ? 1 : 0);
