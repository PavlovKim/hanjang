// PowerPoint 그 밖의 기능 시험 — node test/pptx-more.test.mjs
// 슬라이드 크기 · 배경 · 테마 색/글꼴 · 머리글/바닥글 · 구역 · 표 칸 범위 서식/테두리 · 그림 자르기/보정 · 효과 · 자동 맞춤 · 하이퍼링크 · 조절점 · 눈금 · 찾기 · 마스터 보기 · 그림 글머리 · EMF 넣기
import { open, stop } from "./lib.mjs";
import { validatePptx } from "./pptx-validate.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
JSZip.defaults.date = new Date(Date.UTC(2026, 0, 1));   // 견본을 다시 만들어도 바이트가 같게(zip 안 시각 고정)
const HERE = path.dirname(fileURLToPath(import.meta.url)), OUT = path.join(HERE, "out/pptx-more"), SAM = path.join(HERE, "samples");
fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, m) => { console.log((c ? "  ✓ " : "  ✗ ") + m); if (!c) fails++; };

// 표본: 기능 표본 + 그림 글머리(buBlip) + 4번 슬라이드에 PNG 그림
execFileSync("node", [path.join(HERE, "gen/make-pptx-features.mjs")]);
{
  const z = await JSZip.loadAsync(fs.readFileSync(path.join(SAM, "pptx-features.pptx")));
  z.file("ppt/media/image9.png", fs.readFileSync(path.join(SAM, "pptx-img.png")));
  let ct = await z.file("[Content_Types].xml").async("string"); if (!/Extension="png"/.test(ct)) ct = ct.replace("<Default ", '<Default Extension="png" ContentType="image/png"/><Default '); z.file("[Content_Types].xml", ct);
  let r1 = await z.file("ppt/slides/_rels/slide1.xml.rels").async("string"); r1 = r1.replace("</Relationships>", '<Relationship Id="rIdBu" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image9.png"/></Relationships>'); z.file("ppt/slides/_rels/slide1.xml.rels", r1);
  let s1 = await z.file("ppt/slides/slide1.xml").async("string");
  const i7 = s1.indexOf('name="문단 상자"'), ip = s1.indexOf("<a:p>", i7);
  s1 = s1.slice(0, ip) + '<a:p><a:pPr marL="342900" indent="-342900"><a:buBlip><a:blip r:embed="rIdBu"/></a:buBlip></a:pPr>' + s1.slice(ip + 5);
  z.file("ppt/slides/slide1.xml", s1);
  let r4 = await z.file("ppt/slides/_rels/slide4.xml.rels").async("string"); r4 = r4.replace("</Relationships>", '<Relationship Id="rIdPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image9.png"/></Relationships>'); z.file("ppt/slides/_rels/slide4.xml.rels", r4);
  let s4 = await z.file("ppt/slides/slide4.xml").async("string");
  s4 = s4.replace("</p:spTree>", '<p:pic><p:nvPicPr><p:cNvPr id="90" name="사진"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="1000000" y="1500000"/><a:ext cx="4000000" cy="3000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree>');
  z.file("ppt/slides/slide4.xml", s4);
  fs.writeFileSync(path.join(SAM, "pptx-more.pptx"), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

const t = await open("pptx-more.pptx", { width: 1600, height: 1000 }); const P = t.page;
const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
const xml = (p) => api("xml", p);
const wait = (ms = 200) => P.waitForTimeout(ms);
const slideBg = () => P.evaluate(() => getComputedStyle(document.querySelector(".px-main-slide")).backgroundColor + "|" + getComputedStyle(document.querySelector(".px-main-slide")).backgroundImage.slice(0, 15));

console.log("그림 글머리 기호(buBlip)");
await wait(800);
ok(await P.evaluate(() => { const i = document.querySelector(".px-main-slide .px-buimg"); return !!i && /^blob:/.test(i.src); }), "글머리 자리에 그림");

console.log("슬라이드 크기");
await api("selectByName", "날아오는 상자"); const r0 = (await api("rectOfSel"))[0];
const w0 = await P.evaluate(() => parseFloat(document.querySelector(".px-main-slide").style.width));
await api("setSlideSize", 9144000, 6858000); await wait();
const pres = await xml("ppt/presentation.xml");
ok(/<p:sldSz cx="9144000" cy="6858000" type="screen4x3"\/>/.test(pres), "sldSz 4:3 (type=screen4x3)");
await api("selectByName", "날아오는 상자"); const r1 = (await api("rectOfSel"))[0];
const oy = (6858000 - 6858000 * 0.75) / 2;
ok(Math.abs(r1.x - r0.x * 0.75) < 2 && Math.abs(r1.y - (r0.y * 0.75 + oy)) < 2 && Math.abs(r1.w - r0.w * 0.75) < 2, `도형 위치·크기 맞춤 확인 비율(0.75) ${r0.x}→${r1.x}`);
const w1 = await P.evaluate(() => parseFloat(document.querySelector(".px-main-slide").style.width));
ok(Math.abs(w1 / w0 - 0.75) < 0.01, "편집 화면 슬라이드 너비도 4:3");
const thW = await P.evaluate(() => { const b = document.querySelector(".px-tbox"); return b.offsetWidth / b.offsetHeight; });
ok(Math.abs(thW - 4 / 3) < 0.02, "축소판도 4:3");
const lay = await xml("ppt/slideLayouts/slideLayout2.xml");
ok(/<a:off x="\d+"/.test(lay), "레이아웃도 함께 조정");
await api("undo"); await wait();
ok(/<p:sldSz cx="12192000" cy="6858000"/.test(await xml("ppt/presentation.xml")) && Math.abs((await P.evaluate(() => parseFloat(document.querySelector(".px-main-slide").style.width))) - w0) < 1, "실행 취소 → 16:9 로 돌아옴");

console.log("배경 서식");
await api("go", 0); await api("setBackground", "solid", "FF0000", false); await wait();
ok(/<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill><a:effectLst\/><\/p:bgPr><\/p:bg>/.test(await xml("ppt/slides/slide1.xml")), "p:bg 단색 (cSld 맨 앞)");
ok((await slideBg()).startsWith("rgb(255, 0, 0)"), "화면 배경 빨강");
await api("setBackground", "grad", ["FFFFFF", "1F4E78", 90], true); await wait();
const allBg = await Promise.all((await api("slidePaths")).map((q) => xml(q)));
ok(allBg.every((s) => /<p:bg><p:bgPr><a:gradFill/.test(s)), "모두 적용 → 4장 모두 그라데이션");
ok((await slideBg()).includes("linear-gradient"), "화면 그라데이션");
await api("setBackground", "reset", null, false); await wait();
ok(!/<p:bg>/.test(await xml("ppt/slides/slide1.xml")), "배경 원래대로");

console.log("테마 색 · 글꼴");
const thPath = "ppt/theme/theme1.xml";
await api("setThemeColors", 3); await wait();
ok(/<a:accent1><a:srgbClr val="0F6FC6"\/><\/a:accent1>/.test(await xml(thPath)) && /clrScheme name="파랑"/.test(await xml(thPath)), "테마 색 파랑 → clrScheme");
await api("setThemeFonts", 3); await wait();
ok(/<a:majorFont><a:latin typeface="Noto Sans KR"/.test(await xml(thPath)) && /script="Hang" typeface="Noto Sans KR"/.test(await xml(thPath)), "테마 글꼴 → major/minor · Hang");
await api("undo"); await api("undo"); await wait();
ok(/<a:accent1><a:srgbClr val="4472C4"\/>|<a:accent1><a:srgbClr val="156082"\/>/.test(await xml(thPath)), "실행 취소 → 원래 테마 색");

console.log("머리글/바닥글");
await api("setHeaderFooter", { sldNum: true, ftr: true, ftrText: "한장 견본 발표", dt: true, notTitle: false }, true); await wait();
const hs = await Promise.all((await api("slidePaths")).map((q) => xml(q)));
ok(hs.every((s) => /<p:ph type="sldNum"[^>]*\/>/.test(s) && /type="slidenum"/.test(s) && /한장 견본 발표/.test(s) && /type="datetime1"/.test(s)), "4장 모두 날짜 · 바닥글 · 번호 자리표시자");
await api("go", 1); await wait();
ok(await P.evaluate(() => [...document.querySelectorAll(".px-main-slide .px-fld")].some((e) => e.textContent === "2")), "2번 슬라이드에 번호 2 표시");
await api("setHeaderFooter", { sldNum: false, ftr: false, dt: false }, true); await wait();
ok(!/type="sldNum"/.test(await xml("ppt/slides/slide2.xml")), "끄면 지움");

console.log("구역");
await api("addSectionNamed", 2, "둘째 구역"); await wait();
let secs = await api("sections");
ok(secs.length === 2 && secs[0].n === 2 && secs[1].name === "둘째 구역" && secs[1].n === 2, "구역 둘: " + JSON.stringify(secs));
ok(/<p14:sectionLst xmlns:p14="http:\/\/schemas.microsoft.com\/office\/powerpoint\/2010\/main">/.test(await xml("ppt/presentation.xml")) && /uri="\{521415D9-36F7-43E2-AB2F-B90AF26B5E84\}"/.test(await xml("ppt/presentation.xml")), "p14:sectionLst (확장 uri)");
ok(await P.locator(".px-sechead").count() === 2 && (await P.locator(".px-thumb").count()) === 4, "축소판 사이 구역 머리 2개 · 축소판 4장 그대로");
await api("go", 3); await wait(); ok(await P.evaluate(() => document.querySelectorAll(".px-thumb")[3].classList.contains("on")), "구역 머리가 있어도 현재 축소판 표시 정확");
await api("moveSlide", 3, 0); await wait();
secs = await api("sections"); ok(secs[0].n === 3 && secs[1].n === 1, "슬라이드 옮기면 구역 목록도 따라감 " + JSON.stringify(secs));
await api("undo"); await wait();
await api("removeSection", 1); await wait();
secs = await api("sections"); ok(secs.length === 1 && secs[0].n === 4, "구역 제거 → 슬라이드는 앞 구역으로");

console.log("표 — 칸 범위 음영 · 테두리");
await api("go", 3); await wait();
await api("insertTable", 3, 3); await wait();
await api("setCellSel", 0, 0, 1, 1);
await api("cellFill", "FF0000"); await wait();
let sx = await xml("ppt/slides/slide4.xml");
const tbl = sx.slice(sx.indexOf("<a:tbl>"));
ok((tbl.match(/<a:tcPr><a:solidFill><a:srgbClr val="FF0000"\/>/g) || []).length === 4, "2×2 범위 4칸만 빨강");
await api("setCellSel", 0, 0, 1, 1);
await api("cellBorder", "outer", "0000FF", 2); await wait();
sx = await xml("ppt/slides/slide4.xml");
const cnt = (tag) => (sx.match(new RegExp(`<a:${tag} w="25400"[^>]*><a:solidFill><a:srgbClr val="0000FF"`, "g")) || []).length;
ok(cnt("lnT") === 2 && cnt("lnB") === 2 && cnt("lnL") === 2 && cnt("lnR") === 2, `바깥 테두리만 (위${cnt("lnT")} 아래${cnt("lnB")} 왼${cnt("lnL")} 오른${cnt("lnR")})`);
ok(/<a:tcPr><a:lnL [^>]*>(?:(?!<\/a:tcPr>)[\s\S])*?<\/a:lnL><a:lnT [^>]*>(?:(?!<\/a:tcPr>)[\s\S])*?<\/a:lnT><a:solidFill><a:srgbClr val="FF0000"/.test(sx), "tcPr 스키마 순서 (lnL → lnT → 채우기)");
const bTop = await P.evaluate(() => { const td = document.querySelector(".px-main-slide td[data-tx]"); return getComputedStyle(td).borderTopColor; });
ok(bTop === "rgb(0, 0, 255)", "화면 표 위 테두리 파랑 " + bTop);

console.log("그림 — 자르기 · 회색조 · 밝기");
await api("selectByName", "사진"); const pr0 = (await api("rectOfSel"))[0];
await api("cropSel", 10, 0, 10, 20); await wait();
sx = await xml("ppt/slides/slide4.xml");
ok(/<a:blip r:embed="rIdPic"\/><a:srcRect l="10000" r="10000" b="20000"\/>/.test(sx), "srcRect (blip 바로 뒤)");
await api("selectByName", "사진"); const pr1 = (await api("rectOfSel"))[0];
ok(Math.abs(pr1.w - pr0.w * 0.8) < 2 && Math.abs(pr1.h - pr0.h * 0.8) < 2 && Math.abs(pr1.x - (pr0.x + pr0.w * 0.1)) < 2, "보이는 크기도 잘린 만큼 줄어듦");
await api("picAdjust", "gray"); await api("selectByName", "사진"); await api("picAdjust", "lum", { bright: 20 }); await wait();
sx = await xml("ppt/slides/slide4.xml");
ok(/<a:blip r:embed="rIdPic"><a:grayscl\/><a:lum bright="20000"\/><\/a:blip>/.test(sx), "blip 안 grayscl · lum");
const flt = await P.evaluate(() => [...document.querySelectorAll(".px-main-slide image")].map((i) => i.style.filter).join("|"));
ok(/grayscale\(1\) brightness\(1\.2/.test(flt), "화면에 회색조 · 밝기 " + flt);

console.log("효과 — 네온 · 반사 · 그림자");
await api("go", 0); await wait(); await api("selectByName", "날아오는 상자");
await api("setEffect", "glow", 0); await api("selectByName", "날아오는 상자"); await api("setEffect", "reflection", 0); await api("selectByName", "날아오는 상자"); await api("setEffect", "shadow", 0); await wait();
let s1 = await xml("ppt/slides/slide1.xml");
ok(/<a:effectLst><a:glow rad="63500">[\s\S]*?<\/a:glow><a:outerShdw[\s\S]*?<\/a:outerShdw><a:reflection [^>]*\/><\/a:effectLst>/.test(s1), "effectLst 스키마 순서 glow → outerShdw → reflection");
const fx = await P.evaluate(() => { const d = document.querySelector('.px-main-slide [data-spid="4"]'); const s = d.querySelector("svg"); return { f: s.style.filter, r: d.style.webkitBoxReflect }; });
ok(/drop-shadow/.test(fx.f) && (fx.f.match(/drop-shadow/g) || []).length === 3 && /below/.test(fx.r), "화면: 그림자 + 네온 + 반사");
await api("selectByName", "날아오는 상자"); await api("setEffect", "none"); await wait();
ok(/<a:effectLst\/>/.test(await xml("ppt/slides/slide1.xml")), "효과 모두 지우기 → 빈 effectLst(테마 효과도 끔)");

console.log("자동 맞춤");
await api("insertShape", "rect"); await wait();
// 첫 글자는 키 이벤트가 있는 글자로(Playwright 는 한글을 insertText 로만 보냄)
await P.keyboard.type("A 가나다라마바사 아자차카타파하 "); for (let i = 0; i < 9; i++) { await P.keyboard.press("Enter"); await P.keyboard.type("줄 " + i + " 넘치게 길게 씁니다"); }
await P.keyboard.press("Escape"); await wait();
await api("setAutofit", "shrink"); await wait();
const fi = await api("fitInfo");
ok(fi && fi.fontScale && +fi.fontScale < 100000, "넘치면 글자 줄이기 → fontScale " + (fi && fi.fontScale));
const over = await P.evaluate(() => { const st = window.__fraxgenState().api; const d = [...document.querySelectorAll(".px-main-slide .px-front > [data-top]")].pop(); const w = d.querySelector(".px-tx"); const cs = getComputedStyle(w); return Math.max(w.firstChild.offsetHeight, w.firstChild.scrollHeight) - (w.clientHeight - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom)); });
ok(over <= 1, "줄인 뒤 넘침 없음 (" + over.toFixed(1) + "px)");
const hBefore = (await api("rectOfSel"))[0].h;
await api("setAutofit", "grow"); await wait();
const hAfter = (await api("rectOfSel"))[0].h;
ok(/<a:spAutoFit\/>/.test(await xml("ppt/slides/slide1.xml")) && hAfter > hBefore * 1.3, `도형을 텍스트에 맞추기 → 높이 ${Math.round(hBefore)}→${Math.round(hAfter)}`);
await api("undo"); await wait();

console.log("하이퍼링크 (Ctrl+K)");
await api("selectByName", "페이드 원"); await P.locator(".px-main").focus().catch(() => {});
await P.keyboard.press("Control+k"); await wait();
ok(await P.locator(".px-more-dlg").count() === 1, "Ctrl+K → 하이퍼링크 창");
await P.locator(".px-more-dlg input[type=text]").first().fill("example.org/hanjang");
await P.locator(".px-more-dlg button", { hasText: "확인" }).click(); await wait();
s1 = await xml("ppt/slides/slide1.xml"); const rl = await xml("ppt/slides/_rels/slide1.xml.rels");
const m = /name="페이드 원"[\s\S]*?<a:hlinkClick r:id="(rId\d+)"/.exec(s1);
ok(m && new RegExp(`Id="${m[1]}"[^>]*Target="https://example.org/hanjang"[^>]*TargetMode="External"|Target="https://example.org/hanjang" TargetMode="External"`).test(rl), "주소 링크 + 관계(External)");
await api("selectByName", "날아오는 상자");
await P.keyboard.press("Control+k"); await wait();
await P.locator(".px-more-dlg select").first().selectOption("slide"); await P.locator(".px-more-dlg select").nth(1).selectOption("#ppt/slides/slide3.xml");
await P.locator(".px-more-dlg button", { hasText: "확인" }).click(); await wait();
s1 = await xml("ppt/slides/slide1.xml");
ok(/name="날아오는 상자"[\s\S]*?<a:hlinkClick r:id="rId\d+" action="ppaction:\/\/hlinksldjump"\/>/.test(s1), "슬라이드 이동 링크 (hlinksldjump)");

console.log("조절점(노란 손잡이)");
await api("insertShape", "roundRect"); await wait();
ok(await P.locator(".px-adj").count() === 1, "둥근 사각형에 조절점 1개");
{ const b = await P.locator(".px-adj").boundingBox(); await P.mouse.move(b.x + 4, b.y + 4); await P.mouse.down(); await P.mouse.move(b.x + 40, b.y + 4, { steps: 5 }); await P.mouse.up(); await wait(); }
s1 = await xml("ppt/slides/slide1.xml");
const adj = /prst="roundRect"><a:avLst><a:gd name="adj" fmla="val (\d+)"\/>/.exec(s1);
ok(adj && +adj[1] > 16667, "끌면 avLst adj 커짐 " + (adj && adj[1]));
await api("insertShape", "rightArrow"); await wait();
ok(await P.locator(".px-adj").count() === 2, "오른쪽 화살표 조절점 2개(굵기 · 머리)");

console.log("눈금 · 맞춰 붙기");
await api("setGrid", true); await wait();
ok(/linear-gradient/.test(await P.evaluate(() => getComputedStyle(document.querySelector(".px-stage")).backgroundImage)), "눈금선 보임");
await api("selectByName", "페이드 원");
{ const b = await P.locator(".px-selbox").first().boundingBox(); await P.mouse.move(b.x + b.width / 2, b.y + b.height / 2); await P.mouse.down(); await P.mouse.move(b.x + b.width / 2 + 37, b.y + b.height / 2 + 23, { steps: 6 }); await P.mouse.up(); await wait(); }
await api("selectByName", "페이드 원"); const gr = (await api("rectOfSel"))[0];
ok(gr.x % 180000 === 0 || gr.y % 180000 === 0, `옮긴 뒤 눈금(0.5cm)에 붙음 x=${gr.x} y=${gr.y}`);
await api("setGrid", false);

console.log("찾기 (다음 찾기 · Ctrl+F)");
await api("go", 2); await wait();
await P.keyboard.press("Control+f"); await wait();
ok(await P.evaluate(() => document.activeElement && document.activeElement.placeholder === "찾을 글자"), "Ctrl+F → 찾을 글자 칸");
await P.keyboard.type("문단"); await P.keyboard.press("Enter"); await wait();
ok((await api("cur")) === 0 && (await api("sel")).join() === "문단 상자", "다음 찾기 → 1번 슬라이드 「문단 상자」 (끝에서 처음으로 돌아감)");

console.log("슬라이드 마스터 보기");
await api("toggleMaster"); await wait(300);
const mp = await api("slidePaths");
ok(await api("masterMode") && mp[0] === "ppt/slideMasters/slideMaster1.xml" && mp.length === 5, "마스터 + 레이아웃 4개 " + mp.length);
await api("newSlide"); await wait(200); ok((await api("slidePaths")).length === 6, "마스터 보기에서 새 슬라이드(Ctrl+M) → 레이아웃 삽입");
await api("undo"); await wait(200); ok((await api("slidePaths")).length === 5, "실행 취소 → 레이아웃 4개");
await api("go", 0); await api("setBackground", "solid", "00AA00", false); await wait();
ok(/<p:bg><p:bgPr><a:solidFill><a:srgbClr val="00AA00"/.test(await xml("ppt/slideMasters/slideMaster1.xml")), "마스터 배경 고침");
ok(await P.evaluate(() => document.querySelector(".px-main-slide .px-front").children.length) > 0, "마스터 도형이 편집 층에 그려짐");
await api("toggleMaster"); await wait(300);
await api("go", 0); await wait();   // 1번은 배경을 원래대로 돌렸다(2~4번은 자기 그라데이션 배경)
ok(!(await api("masterMode")) && (await api("count")) === 4 && (await slideBg()).startsWith("rgb(0, 170, 0)"), "기본 보기로 → 슬라이드에 마스터 배경 반영");

console.log("EMF 그림 넣기");
await P.evaluate(async () => { const b = await (await fetch("/test/samples/pptx-pic.emf")).arrayBuffer(); await window.__fraxgenState().api.insertImage({ name: "도면.emf", type: "", bytes: new Uint8Array(b) }); });
await wait(800);
const ctx = await xml("[Content_Types].xml");
ok(/Extension="emf" ContentType="image\/x-emf"/.test(ctx) && /\.emf"/.test(await xml("ppt/slides/_rels/slide1.xml.rels")), "EMF 넣기 → Default emf · 관계");

await t.shot("out/pptx-more/final.png");
console.log("저장 · 검사");
ok(t.errors.length === 0, "페이지 오류 0 " + t.errors.slice(0, 2).join(" | "));
ok(t.external.length === 0, "바깥 요청 0");
const bytes = await t.save("out/pptx-more/more-edited.pptx");
await t.close();
const v = await validatePptx(bytes, { lo: true, png: path.join(OUT, "lo") });
ok(!v.problems.length, "OOXML 구조 검사 " + (v.problems.slice(0, 5).join(" / ") || "문제 없음"));
ok(/^4 /.test(v.info.python || ""), "python-pptx 로 열림: " + v.info.python);
ok(v.info.loPages === 4, "LibreOffice 변환 4쪽 " + v.info.loPages);
await stop();
console.log(fails ? `실패 ${fails}개` : "모두 통과");
process.exit(fails ? 1 : 0);
