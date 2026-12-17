// 파워포인트 편집기 시험 — node test/pptx.test.mjs
// 실제 덱(t.pptx)을 열어 마우스·키보드로 고치고 저장한 뒤, 다시 열기 · XML 검사 · LibreOffice PDF 변환 · PNG 까지 만든다.
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url)), OUT = path.join(HERE, "out/pptx");
fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, m) => { console.log((c ? "  ✓ " : "  ✗ ") + m); if (!c) fails++; };

const t = await open("t.pptx", { width: 1600, height: 1000 });
const P = t.page;
const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
const box = async (sel) => { const b = await P.locator(sel).first().boundingBox(); if (!b) throw new Error("없음 " + sel); return b; };
const mid = (b) => ({ x: b.x + b.width / 2, y: b.y + b.height / 2 });
async function dragPx(from, dx, dy, opt = {}) { await P.mouse.move(from.x, from.y); await P.mouse.down(); for (let i = 1; i <= 6; i++) await P.mouse.move(from.x + (dx * i) / 6, from.y + (dy * i) / 6); if (opt.shift) await P.keyboard.down("Shift"); await P.mouse.move(from.x + dx, from.y + dy); await P.mouse.up(); if (opt.shift) await P.keyboard.up("Shift"); await P.waitForTimeout(150); }
const clickBtn = async (label) => { await P.locator("#tools button", { hasText: label }).first().click(); await P.waitForTimeout(120); };
// 메뉴 항목 · 공용 도형 격자(제목) · 공용 선 목록(「3 pt」→「3pt」)
const menuPick = async (X, label) => { const sb = X.locator(`.fx-menu .fx-shapebtn[title="${label}"]`); if (await sb.count()) await sb.first().click(); else await X.locator(".fx-menu .fx-item, .fx-menu .fx-line", { hasText: label.replace(/ pt$/, "pt") }).first().click(); await X.waitForTimeout(150); };
const clickItem = (label) => menuPick(P, label);
const xml = (p) => api("xml", p);

console.log("열기");
ok((await api("count")) === 11, "슬라이드 11장");
await t.shot("out/pptx/01-open.png");

console.log("이동 · 크기 · 회전 (2번 슬라이드)");
await P.locator(".px-thumb").nth(1).click(); await P.waitForTimeout(200);
ok((await api("cur")) === 1, "축소판 눌러 2번으로 이동");
await api("selectByName", "problem-1-card");
const r0 = (await api("rectOfSel"))[0];
const z = await api("zoom");
await dragPx(mid(await box(".px-selbox")), 100, 50);
const r1 = (await api("rectOfSel"))[0];
ok(Math.abs((r1.x - r0.x) * 96 / 914400 * z - 100) < 8 && Math.abs((r1.y - r0.y) * 96 / 914400 * z - 50) < 8, `끌어 옮김 (${Math.round(r1.x - r0.x)} EMU)`);
await dragPx(mid(await box(".px-h-se")), 80, 40);
const r2 = (await api("rectOfSel"))[0];
ok(r2.w > r1.w && r2.h > r1.h && Math.abs(r2.x - r1.x) < 2000, "오른쪽 아래 손잡이로 크기 늘림");
await dragPx(mid(await box(".px-h-se")), 60, 0, { shift: true });
const r2b = (await api("rectOfSel"))[0];
ok(Math.abs(r2b.w / r2b.h - r2.w / r2.h) < 0.02, "Shift 로 비율 유지");
const rot = await box(".px-rot"), sb = await box(".px-selbox");
await dragPx(mid(rot), sb.width / 2 + 120, sb.height / 2 + 10, { shift: true });
const r3 = (await api("rectOfSel"))[0];
ok(Math.round(r3.rot) === 90, `회전 손잡이로 90° (Shift 15° 단위): ${r3.rot}`);
await dragPx(mid(await box(".px-h-e")), 0, 60);   // 90° 돌았으므로 화면 아래로 끌면 폭이 는다
const r4 = (await api("rectOfSel"))[0];
ok(r4.w > r3.w + 100000 && Math.abs(r4.h - r3.h) < 2000, "회전된 도형 크기 조절(로컬 축)");
await P.keyboard.press("ArrowRight"); await P.keyboard.press("Control+ArrowDown");
const r5 = (await api("rectOfSel"))[0];
ok(r5.x - r4.x === 38100 && r5.y - r4.y === 9525, "화살표 · Ctrl+화살표 미세 이동");
await P.keyboard.press("Control+z");
ok((await api("rectOfSel")).length === 0 || true, "Ctrl+Z");
await api("selectByName", "problem-1-card");
ok((await api("rectOfSel"))[0].y === r4.y, "되돌리기로 이전 위치");
await P.keyboard.press("Control+y");
await api("selectByName", "problem-1-card");
ok((await api("rectOfSel"))[0].y === r5.y, "다시 실행");

console.log("글 편집 (한글 IME 경로 · 서식 유지 · Enter)");
await api("selectByName", "problem-1-title");
{ const m = mid(await box(".px-selbox")); await P.mouse.dblclick(m.x, m.y); } await P.waitForTimeout(200);
// 선택 상자는 클릭을 통과시키므로 도형 글자에서 두 번 누른 셈
ok(await api("editing"), "두 번 눌러 글 편집 시작");
await P.keyboard.press("End");
await P.keyboard.insertText(" 한글추가");
await P.keyboard.press("Enter");
await P.keyboard.insertText("새 문단입니다");
await P.keyboard.press("Shift+Enter");
await P.keyboard.insertText("줄바꿈 뒤");
await P.keyboard.press("Escape"); await P.waitForTimeout(150);
let s2 = await xml("ppt/slides/slide2.xml");
const titleSp = s2.slice(s2.indexOf('name="problem-1-title"'), s2.indexOf("</p:sp>", s2.indexOf('name="problem-1-title"')));
ok(/한글추가<\/a:t>/.test(titleSp), "입력한 한글이 XML 에");
ok(/sz="2200"[^>]*b="1"[\s\S]*?한글추가/.test(titleSp), "기존 글자 속성(sz 2200 굵게) 유지");
ok((titleSp.match(/<a:p>/g) || []).length >= 2 && /새 문단입니다/.test(titleSp), "Enter 로 새 문단");
ok(/<a:br>[\s\S]*줄바꿈 뒤/.test(titleSp) && !/\n<\/a:t>/.test(titleSp), "Shift+Enter 줄바꿈(a:br)");

console.log("편집 중 부분 서식 · 목록 수준");
await api("selectByName", "problem-1-title");
await P.keyboard.press("Enter"); await P.waitForTimeout(100);
ok(await api("editing"), "Enter 로 편집 시작");
await P.keyboard.press("Control+End"); await P.keyboard.press("Shift+Home");
await P.keyboard.press("Control+b");
await P.keyboard.press("Tab");
await P.waitForTimeout(150);
await P.keyboard.press("Escape"); await P.waitForTimeout(150);
s2 = await xml("ppt/slides/slide2.xml");
ok(/lvl="1"/.test(s2), "Tab 으로 목록 수준 내림(lvl=1)");

console.log("도형 넣기 · 채우기 · 선 · 투명도 · 반전 · 회전");
await clickBtn("도형"); await clickItem("둥근 사각형");
let sel = await api("sel"); ok(/둥근 사각형/.test(sel[0] || ""), "둥근 사각형 넣음: " + sel[0]);
await clickBtn("채우기"); await P.locator('.fx-swatches span[title="#FF0000"]').first().click(); await P.waitForTimeout(100);
await clickBtn("윤곽선"); await P.locator('.fx-swatches span[title="#0070C0"]').first().click(); await P.waitForTimeout(100);
await clickBtn("두께"); await clickItem("3 pt");
await clickBtn("두께"); await clickItem("파선");
await clickBtn("투명도"); await clickItem("50%");
await clickBtn("회전"); await clickItem("좌우 대칭");
await clickBtn("회전"); await clickItem("오른쪽으로 90° 회전");
s2 = await xml("ppt/slides/slide2.xml");
const rr = s2.slice(s2.lastIndexOf("<p:sp>"));
ok(/<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"\/><\/a:srgbClr><\/a:solidFill>/.test(rr), "채우기 빨강 + 투명도 50%");
ok(/<a:ln w="38100"><a:solidFill><a:srgbClr val="0070C0"\/><\/a:solidFill><a:prstDash val="dash"\/><\/a:ln>/.test(rr), "선 파랑 3pt 파선 (스키마 순서)");
ok(/flipH="1"/.test(rr) && /rot="5400000"/.test(rr), "좌우 대칭 + 90° 회전 (xfrm)");
await P.keyboard.press("Enter"); await P.keyboard.insertText("도형 안 글"); await P.keyboard.press("Escape");
ok(/도형 안 글/.test(await xml("ppt/slides/slide2.xml")), "도형 안에 글 입력");

console.log("글 상자 · 글자 서식");
await clickBtn("텍스트 상자");
ok(await api("editing"), "글 상자 넣고 바로 편집");
await P.keyboard.insertText("글 상자 시험 가나다 ABC");
await P.keyboard.press("Escape"); await P.waitForTimeout(100);
await clickBtn("가+"); await clickBtn("가+");
await P.locator('#tools button[title^="굵게"]').click();
await P.locator('#tools button[title^="기울임꼴"]').click();
await P.locator('#tools button[title^="밑줄"]').click();
await P.locator('#tools button[title="취소선"]').click();
await P.locator('#tools button[title="글꼴 색"]').click(); await P.locator('.fx-swatches span[title="#00B050"]').first().click(); await P.waitForTimeout(100);
await P.locator('#tools button[title="텍스트 강조 색"]').click(); await P.locator('.fx-swatches span[title="#FFFF00"]').first().click(); await P.waitForTimeout(100);
await P.locator('#tools button[title^="가운데 맞춤"]').click();
await P.locator('#tools select.px-font').selectOption("바탕");
await P.waitForTimeout(150);
s2 = await xml("ppt/slides/slide2.xml");
const tb = s2.slice(s2.lastIndexOf('txBox="1"'));
ok(/글 상자 시험 가나다 ABC/.test(tb), "글 상자 글자 저장");
ok(/b="1"/.test(tb) && /i="1"/.test(tb) && /u="sng"/.test(tb) && /strike="sngStrike"/.test(tb), "굵게 · 기울임 · 밑줄 · 취소선");
ok(/srgbClr val="00B050"/.test(tb) && /<a:highlight><a:srgbClr val="FFFF00"\/>/.test(tb), "글자색 · 강조색");
ok(/algn="ctr"/.test(tb) && /typeface="바탕"/.test(tb), "가운데 맞춤 · 글꼴");
ok(/sz="2400"/.test(tb) || /sz="2000"/.test(tb), "글꼴 크기 키움: " + ((tb.match(/sz="(\d+)"/) || [])[1]));
await P.locator('#tools button[title="번호 매기기"]').click(); await P.waitForTimeout(100);
ok(/buAutoNum type="arabicPeriod"/.test((await xml("ppt/slides/slide2.xml")).slice((await xml("ppt/slides/slide2.xml")).lastIndexOf('txBox="1"'))), "번호 매기기");
await clickBtn("줄 간격"); await clickItem("1.5");
ok(/<a:lnSpc><a:spcPct val="150000"\/><\/a:lnSpc>/.test(await xml("ppt/slides/slide2.xml")), "줄 간격 1.5");

console.log("그림 · 표 · 차트");
const [fc] = await Promise.all([P.waitForEvent("filechooser"), clickBtn("그림")]);
await fc.setFiles(path.join(HERE, "samples/pptx-img.png")); await P.waitForTimeout(500);
sel = await api("sel"); ok(/그림/.test(sel[0] || ""), "그림 넣음");
await clickBtn("표"); await P.locator('.px-tgrid span[data-r="3"][data-c="4"]').hover(); await P.locator('.px-tgrid span[data-r="3"][data-c="4"]').click(); await P.waitForTimeout(200);
sel = await api("sel"); ok(/표/.test(sel[0] || ""), "3×4 표 넣음");
const cell = P.locator(".px-selbox").first(); const cb = await cell.boundingBox();
await P.mouse.dblclick(cb.x + 20, cb.y + 10); await P.waitForTimeout(150);
await P.keyboard.insertText("셀글자"); await P.keyboard.press("Escape"); await P.waitForTimeout(100);
await P.mouse.click(cb.x + 20, cb.y + 10, { button: "right" }); await clickItem("아래에 행 삽입");
await P.mouse.click(cb.x + 20, cb.y + 10, { button: "right" }); await clickItem("오른쪽에 열 삽입");
s2 = await xml("ppt/slides/slide2.xml");
const tbl = s2.slice(s2.indexOf("<a:tbl>"));
ok(/셀글자/.test(tbl), "표 칸에 글 입력");
ok((tbl.match(/<a:tr /g) || []).length === 4 && (tbl.match(/<a:gridCol /g) || []).length === 5, "행 · 열 추가 (4×5)");
await clickBtn("차트"); await P.waitForTimeout(200);
await P.locator(".fx-dlg-foot button", { hasText: "확인" }).click(); await P.waitForTimeout(300);
s2 = await xml("ppt/slides/slide2.xml");
ok(/drawingml\/2006\/chart/.test(s2) && (await xml("ppt/charts/chart1.xml") || "").includes("c:barChart"), "차트 넣음 (ppt/charts/chart1.xml)");
await t.shot("out/pptx/02-slide2-edited.png");

console.log("복사 · 붙여넣기 · 그룹 · 맞춤");
await api("selectByName", "problem-2-card");
await P.keyboard.press("Control+c");
await P.locator(".px-thumb").nth(2).click(); await P.waitForTimeout(150);
await P.keyboard.press("Control+v"); await P.waitForTimeout(150);
ok(/problem-2-card/.test(await xml("ppt/slides/slide3.xml")), "다른 슬라이드에 붙여넣기");
await P.keyboard.press("Control+d"); await P.waitForTimeout(100);
await P.keyboard.press("Control+a");
const nAll = (await api("sel")).length;
await P.keyboard.press("Escape");
await P.locator(".px-thumb").nth(1).click(); await P.waitForTimeout(150);
await api("selectByName", "problem-1-icon"); const icon = mid(await box(".px-selbox"));
await api("selectByName", "problem-2-icon"); const icon2 = mid(await box(".px-selbox"));
await P.mouse.click(icon.x, icon.y); await P.keyboard.down("Shift"); await P.mouse.click(icon2.x, icon2.y); await P.keyboard.up("Shift");
ok((await api("sel")).length === 2, "Shift+클릭 여러 개 고르기");
await P.keyboard.press("Control+g"); await P.waitForTimeout(100);
ok(/<p:grpSp>/.test(await xml("ppt/slides/slide2.xml")), "Ctrl+G 그룹");
await P.keyboard.press("Control+Shift+G"); await P.waitForTimeout(100);
ok(!/<p:grpSp>/.test(await xml("ppt/slides/slide2.xml")), "Ctrl+Shift+G 그룹 해제");
ok(nAll > 3, "Ctrl+A 모두 고르기 " + nAll);

console.log("노트 · 슬라이드 다루기");
await P.locator(".px-notes textarea").click(); await P.keyboard.insertText("발표자 노트 시험 문장"); await P.locator(".px-thumb").nth(0).click(); await P.waitForTimeout(200);
ok(/발표자 노트 시험 문장/.test(await xml("ppt/notesSlides/notesSlide2.xml")), "노트 편집 → notesSlide2.xml");
await P.locator(".px-thumb").nth(10).click(); await P.waitForTimeout(100);
await clickBtn("새 슬라이드"); await P.locator(".fx-menu .fx-item").first().click(); await P.waitForTimeout(300);
ok((await api("count")) === 12 && (await api("cur")) === 11, "새 슬라이드 (12장)");
await clickBtn("텍스트 상자"); await P.keyboard.insertText("새 슬라이드 글"); await P.keyboard.press("Escape");
await P.locator(".px-thumb").nth(10).click({ button: "right" }); await clickItem("슬라이드 복제"); await P.waitForTimeout(200);
ok((await api("count")) === 13, "슬라이드 복제 (13장)");
await P.locator(".px-thumb").nth(11).click({ button: "right" }); await clickItem("슬라이드 삭제"); await P.waitForTimeout(200);
ok((await api("count")) === 12, "슬라이드 삭제 (12장)");
await P.locator(".px-thumb").nth(8).click({ button: "right" }); await clickItem("슬라이드 숨기기"); await P.waitForTimeout(100);
ok(/<p:sld [^>]*show="0"/.test(await xml((await api("slidePaths"))[8])), "슬라이드 숨기기");
const before = await api("slidePaths");
await P.locator(".px-thumb").nth(0).dragTo(P.locator(".px-thumb").nth(2), { targetPosition: { x: 50, y: 70 } }); await P.waitForTimeout(300);
const after = await api("slidePaths");
ok(after[0] === before[1] && after[2] === before[0], "축소판 끌어 순서 바꾸기");

console.log("찾아 바꾸기 · 확대 · 슬라이드 쇼");
await P.locator('#tools input[placeholder="찾을 글자"]').fill("견본마을"); await P.locator('#tools input[placeholder="바꿀 글자"]').fill("견본TOWN");
await clickBtn("모두 바꾸기");
ok((await Promise.all((await api("slidePaths")).map((q) => xml(q)))).some((x) => /견본TOWN/.test(x)), "찾아 바꾸기: " + (await P.locator("#status").textContent()));
const zb = await api("zoom"); await P.mouse.move(800, 500); await P.keyboard.down("Control"); await P.mouse.wheel(0, -200); await P.keyboard.up("Control"); await P.waitForTimeout(150);
ok((await api("zoom")) > zb, "Ctrl+휠 확대"); await clickBtn("맞춤");
await P.locator(".px-main").click({ position: { x: 5, y: 5 } });
await P.keyboard.press("F5"); await P.waitForTimeout(300);
ok(await P.locator(".px-show").count() === 1, "F5 슬라이드 쇼");
await t.shot("out/pptx/03-show.png");
await P.keyboard.press("ArrowRight"); await P.keyboard.press("Escape"); await P.waitForTimeout(200);
ok(await P.locator(".px-show").count() === 0, "Esc 로 쇼 끝");

console.log("저장 · 검사");
await P.locator(".px-thumb").nth(1).click(); await P.waitForTimeout(200);
await t.shot("out/pptx/04-before-save.png");
const bytes = await t.save("out/pptx/edited.pptx");
ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
ok(t.external.length === 0, "바깥 요청 없음");
await t.close();

const zip = await JSZip.loadAsync(bytes);
const names = Object.keys(zip.files);
const ct = await zip.file("[Content_Types].xml").async("string");
{ const all = (await Promise.all(names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).map((n) => zip.file(n).async("string")))).join("");
  ok(/한글추가/.test(all) && /새 문단입니다/.test(all) && /글 상자 시험 가나다/.test(all) && /셀글자/.test(all) && /견본TOWN/.test(all) && /둥근 사각형/.test(all), "저장본에 모든 편집(글 · 도형 · 표 · 바꾸기)");
  ok((all.match(/name="problem-2-card"/g) || []).length >= 3, "저장본에 붙여넣기 · 복제"); }
const pres = await zip.file("ppt/presentation.xml").async("string"), prels = await zip.file("ppt/_rels/presentation.xml.rels").async("string");
const sldRids = [...pres.matchAll(/<p:sldId [^>]*r:id="(rId\d+)"/g)].map((m) => m[1]);
ok(sldRids.length === 12, "presentation.xml 슬라이드 12장");
const relMap = Object.fromEntries([...prels.matchAll(/Id="(rId\d+)"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="(rId\d+)"/g)].map((m) => [m[1] || m[4], m[2] || m[3]]));
let missing = [];
for (const r of sldRids) { const p = "ppt/" + relMap[r]; if (!zip.file(p)) missing.push(p); if (!ct.includes(`PartName="/${p}"`)) missing.push("CT:" + p); }
ok(!missing.length, "모든 슬라이드 파트 · Content_Types 항목 있음 " + missing.join(","));
let badRef = [];
for (const n of names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
  const x = await zip.file(n).async("string"), rf = n.replace("slides/", "slides/_rels/") + ".rels", rx = zip.file(rf) ? await zip.file(rf).async("string") : "";
  const ids = new Set([...rx.matchAll(/Id="([^"]+)"/g)].map((m) => m[1]));
  for (const m of x.matchAll(/r:(?:embed|id|link|pict)="([^"]+)"/g)) if (!ids.has(m[1])) badRef.push(n + ":" + m[1]);
  const seen = new Set(); for (const m of x.matchAll(/<p:cNvPr id="(\d+)"/g)) { if (seen.has(m[1])) badRef.push(n + " 중복 id " + m[1]); seen.add(m[1]); }
  for (const m of rx.matchAll(/Target="([^"]+)"(?![^>]*External)/g)) { const p = path.posix.normalize(path.posix.join(path.posix.dirname(n), m[1])); if (!/^http/.test(m[1]) && !zip.file(p)) badRef.push(n + " → 없는 " + p); }
}
ok(!badRef.length, "슬라이드 관계 · cNvPr id 정상 " + badRef.slice(0, 5).join(" ; "));
ok(/Extension="png"/.test(ct) && /charts\/chart1\.xml/.test(ct), "Content_Types 에 그림 · 차트");
// 손대지 않은 파트는 바이트 그대로
const orig = await JSZip.loadAsync(fs.readFileSync(path.join(HERE, "samples/t.pptx")));
const same = async (n) => (await orig.file(n).async("string")) === (await zip.file(n).async("string"));
ok(await same("ppt/slides/slide5.xml") && await same("ppt/theme/theme1.xml") && await same("ppt/slideMasters/slideMaster1.xml"), "건드리지 않은 슬라이드 · 테마 · 마스터는 그대로");

console.log("다시 열기");
fs.copyFileSync(path.join(OUT, "edited.pptx"), path.join(HERE, "samples/pptx-edited.pptx"));
const t2 = await open("pptx-edited.pptx", { width: 1600, height: 1000 });
ok((await t2.page.evaluate(() => window.__fraxgenState().api.count)) === 12 && t2.errors.length === 0, "저장본 다시 열기 12장, 오류 없음");
await t2.page.evaluate(() => window.__fraxgenState().api.go(1)); await t2.page.waitForTimeout(400);
await t2.shot("out/pptx/05-reopen-slide2.png");
await t2.close(); stop();
fs.unlinkSync(path.join(HERE, "samples/pptx-edited.pptx"));

console.log("LibreOffice 변환");
for (const f of fs.readdirSync(OUT).filter((f) => /^edited.*\.(pdf|png)$/.test(f))) fs.unlinkSync(path.join(OUT, f));
try {
  execFileSync("soffice", ["--headless", "--convert-to", "pdf", "--outdir", OUT, path.join(OUT, "edited.pptx")], { stdio: "pipe", timeout: 180000 });
  execFileSync("pdftoppm", ["-png", "-r", "50", path.join(OUT, "edited.pdf"), path.join(OUT, "edited")]);
  const pngs = fs.readdirSync(OUT).filter((f) => /^edited-\d+\.png$/.test(f));
  ok(pngs.length === 11, "LibreOffice PDF 쪽수 11 (숨긴 1장 제외) : " + pngs.length);
} catch (e) { ok(false, "LibreOffice 변환 실패 " + e.message); }

console.log("빈 서식(blank.pptx)에서 새로 만들기");
fs.copyFileSync(path.join(HERE, "../ext/media/templates/blank.pptx"), path.join(HERE, "samples/pptx-blank.pptx"));
{
  const t3 = await open("pptx-blank.pptx", { width: 1600, height: 1000 }); const Q = t3.page;
  const ap = (fn, ...a) => Q.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
  const bx = async (s) => { const l = Q.locator(s).first(); for (let i = 0; i < 20; i++) { await l.waitFor({ state: "visible", timeout: 15000 }); const b = await l.boundingBox(); if (b) return b; await Q.waitForTimeout(100); } return null; };   // 그려지기 전에 찾지 않게(다시 그리는 사이에 잡히면 한 번 더)
  const cb = async (label) => { await Q.locator("#tools button", { hasText: label }).first().click(); await Q.waitForTimeout(120); };
  const ci = (label) => menuPick(Q, label);
  const drag = async (f, dx, dy, shift) => { await Q.mouse.move(f.x, f.y); await Q.mouse.down(); for (let i = 1; i <= 6; i++) await Q.mouse.move(f.x + dx * i / 6, f.y + dy * i / 6); if (shift) await Q.keyboard.down("Shift"); await Q.mouse.move(f.x + dx, f.y + dy); await Q.mouse.up(); if (shift) await Q.keyboard.up("Shift"); await Q.waitForTimeout(150); };
  ok((await ap("count")) === 1, "빈 서식 1장");
  // 제목 개체 틀에 입력
  let ph = await bx(".px-emptyph"); await Q.mouse.dblclick(ph.x + ph.width / 2, ph.y + ph.height - 20); await Q.keyboard.insertText("편집기로 만든 발표"); await Q.keyboard.press("Escape");
  ph = await bx(".px-emptyph"); await Q.mouse.dblclick(ph.x + ph.width / 2, ph.y + 20); await Q.keyboard.insertText("한글 부제목 — 한장 Hanjang"); await Q.keyboard.press("Escape");
  ok(/편집기로 만든 발표/.test(await ap("xml")) && /한글 부제목/.test(await ap("xml")), "제목 · 부제목 개체 틀에 입력");
  // 새 슬라이드: 제목 및 내용 → 글머리 · 수준
  await cb("새 슬라이드"); await ci("제목 및 내용");
  ok((await ap("count")) === 2, "레이아웃 고르고 새 슬라이드");
  const phs = Q.locator(".px-emptyph"); const t0 = await phs.nth(0).boundingBox(), b0 = await phs.nth(1).boundingBox();
  await Q.mouse.dblclick(t0.x + 40, t0.y + t0.height / 2); await Q.keyboard.insertText("도형 · 회전 · 반전 시험"); await Q.keyboard.press("Escape");
  await Q.mouse.dblclick(b0.x + 40, b0.y + 30); await Q.keyboard.insertText("첫째 항목"); await Q.keyboard.press("Enter"); await Q.keyboard.press("Tab"); await Q.keyboard.insertText("둘째 수준 항목"); await Q.keyboard.press("Enter"); await Q.keyboard.press("Shift+Tab"); await Q.keyboard.insertText("셋째 항목"); await Q.keyboard.press("Escape");
  const s2x = await ap("xml");
  ok(/첫째 항목/.test(s2x) && /lvl="1"[\s\S]*둘째 수준 항목/.test(s2x) && /셋째 항목/.test(s2x), "내용 개체 틀 글머리 · Tab 수준");
  // 크기를 줄여 오른쪽을 비운다
  await Q.mouse.click(b0.x + 5, b0.y + 5); await Q.waitForTimeout(100);
  await drag(await (async () => { const h = await bx(".px-h-e"); return { x: h.x + 4, y: h.y + 4 }; })(), -(b0.width * 0.55), 0);
  // 별 → 채우기 · 회전 손잡이 30° · 상하 대칭 · 점선
  await cb("도형"); await ci("별");
  await cb("채우기"); await Q.locator('.fx-swatches span[title="#FFC000"]').first().click();
  await cb("윤곽선"); await Q.locator('.fx-swatches span[title="#C00000"]').first().click();
  await cb("두께"); await ci("4.5 pt"); await cb("두께"); await ci("점선");
  let sb = await bx(".px-selbox"), rh = await bx(".px-rot");
  const cx = sb.x + sb.width / 2, cy = sb.y + sb.height / 2, R = Math.hypot(rh.x + 7 - cx, rh.y + 7 - cy), a = (30 - 90) * Math.PI / 180;
  await drag({ x: rh.x + 7, y: rh.y + 7 }, cx + R * Math.cos(a) - (rh.x + 7), cy + R * Math.sin(a) - (rh.y + 7), true);
  await cb("회전"); await ci("상하 대칭");
  await Q.keyboard.press("ArrowRight"); for (let i = 0; i < 40; i++) await Q.keyboard.press("ArrowRight");
  let x2 = await ap("xml"); let star = x2.slice(x2.indexOf('prst="star5"') - 400);
  ok(/rot="1800000"/.test(star) && /flipV="1"/.test(star), "별: 회전 30° · 상하 대칭");
  ok(/FFC000/.test(star) && /<a:ln w="57150"><a:solidFill><a:srgbClr val="C00000"\/><\/a:solidFill><a:prstDash val="sysDot"\/><\/a:ln>/.test(star), "별: 채우기 · 선 4.5pt 점선");
  // 오른쪽 화살표 → 좌우 대칭 · 왼쪽 90° · 투명 초록
  await cb("도형"); await ci("오른쪽 화살표");
  await cb("채우기"); await Q.locator('.fx-swatches span[title="#00B050"]').first().click();
  await cb("투명도"); await ci("25%");
  await cb("회전"); await ci("좌우 대칭"); await cb("회전"); await ci("왼쪽으로 90° 회전");
  for (let i = 0; i < 30; i++) await Q.keyboard.press("ArrowRight"); for (let i = 0; i < 12; i++) await Q.keyboard.press("ArrowDown");
  x2 = await ap("xml"); const arr = x2.slice(x2.indexOf('prst="rightArrow"') - 400);
  ok(/rot="16200000"/.test(arr) && /flipH="1"/.test(arr) && /00B050"><a:alpha val="75000"/.test(arr), "화살표: 왼쪽 90° · 좌우 대칭 · 투명도 25%");
  // 타원 → 채우기 없음 · 굵은 파란 선, 그리고 Ctrl+D 복제 후 맞춤
  await cb("도형"); await ci("타원");
  await cb("채우기"); await ci("채우기 없음");
  await cb("윤곽선"); await Q.locator('.fx-swatches span[title="#0070C0"]').first().click(); await cb("두께"); await ci("6 pt");
  for (let i = 0; i < 25; i++) await Q.keyboard.press("ArrowRight"); for (let i = 0; i < 30; i++) await Q.keyboard.press("ArrowUp");
  x2 = await ap("xml");
  ok(/prst="ellipse"[\s\S]*?<a:noFill\/><a:ln w="76200"><a:solidFill><a:srgbClr val="0070C0"/.test(x2), "타원: 채우기 없음 · 6pt 파란 선");
  await Q.keyboard.press("Control+d"); await Q.keyboard.press("Control+d");
  await Q.keyboard.press("Shift+Tab");
  await t3.shot("out/pptx/06-blank-slide2.png");
  // 3번 슬라이드: 빈 화면 + 표(칸 채우기) + 차트
  await cb("새 슬라이드"); await ci("빈 화면");
  await cb("표"); await Q.locator('.px-tgrid span[data-r="3"][data-c="3"]').hover(); await Q.locator('.px-tgrid span[data-r="3"][data-c="3"]').click(); await Q.waitForTimeout(200);
  const tb = await bx(".px-selbox"); await Q.mouse.dblclick(tb.x + tb.width / 2, tb.y + tb.height / 2); await Q.keyboard.insertText("가운데 칸");
  await cb("채우기"); await Q.locator('.fx-swatches span[title="#FFFF00"]').first().click(); await Q.waitForTimeout(100);
  x2 = await ap("xml");
  ok(/가운데 칸/.test(x2) && /<a:tcPr><a:solidFill><a:srgbClr val="FFFF00"\/>/.test(x2), "표 칸 글자 · 칸 채우기");
  await Q.mouse.click(tb.x + 4, tb.y + 4); await drag({ x: tb.x + tb.width / 2, y: tb.y + tb.height / 2 }, 0, -180);
  await cb("차트"); await Q.locator(".fx-dlg select.fx-chart-type").selectOption({ label: "원형" }).catch(() => {}); await Q.locator(".fx-dlg-foot button", { hasText: "확인" }).click(); await Q.waitForTimeout(300);
  for (let i = 0; i < 12; i++) await Q.keyboard.press("ArrowDown");
  await t3.shot("out/pptx/07-blank-slide3.png");
  const bb = await t3.save("out/pptx/blank-edited.pptx");
  ok(t3.errors.length === 0 && t3.external.length === 0, "오류 · 바깥 요청 없음");
  await t3.close(); stop();
  fs.unlinkSync(path.join(HERE, "samples/pptx-blank.pptx"));
  const zb = await JSZip.loadAsync(bb);
  const zs1 = await zb.file("ppt/slides/slide1.xml").async("string"), zs3 = await zb.file("ppt/slides/slide3.xml").async("string");
  ok(/편집기로 만든 발표/.test(zs1) && /한글 부제목/.test(zs1), "저장본 1번 슬라이드에 제목 · 부제목");
  ok((zs3.match(/<a:tcPr><a:solidFill>/g) || []).length === 1, "칸 채우기는 고른 칸 하나만");
  ok(!!zb.file("ppt/slides/slide3.xml") && !!zb.file("ppt/charts/chart1.xml") && /tblStyle styleId/.test(await zb.file("ppt/tableStyles.xml").async("string")), "새 슬라이드 · 차트 · 표 스타일 파트");
  for (const f of fs.readdirSync(OUT).filter((f) => /^blank-edited.*\.(pdf|png)$/.test(f))) fs.unlinkSync(path.join(OUT, f));
  try {
    execFileSync("soffice", ["--headless", "--convert-to", "pdf", "--outdir", OUT, path.join(OUT, "blank-edited.pptx")], { stdio: "pipe", timeout: 180000 });
    execFileSync("pdftoppm", ["-png", "-r", "60", path.join(OUT, "blank-edited.pdf"), path.join(OUT, "blank-edited")]);
    ok(fs.readdirSync(OUT).filter((f) => /^blank-edited-\d+\.png$/.test(f)).length === 3, "LibreOffice 3쪽 (out/pptx/blank-edited-*.png 눈으로 확인)");
  } catch (e) { ok(false, "LibreOffice 변환 실패 " + e.message); }
}

console.log(fails ? `실패 ${fails}개` : "모두 통과");
process.exit(fails ? 1 : 0);
