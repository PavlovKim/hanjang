// PowerPoint 남은 기능 시험 — node test/pptx-full.test.mjs
// EMF 안 글자 · deflate TIFF · 조절점(일반 도형·회전·대칭) · 부드러운 가장자리 · 끌어 자르기 · 안내선(viewProps) · 마스터 레이아웃 작업 · 이동 경로 · 소리/동영상
import { open, stop } from "./lib.mjs";
import { validatePptx } from "./pptx-validate.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
JSZip.defaults.date = new Date(Date.UTC(2026, 0, 1));   // 견본을 다시 만들어도 바이트가 같게(zip 안 시각 고정)
const HERE = path.dirname(fileURLToPath(import.meta.url)), OUT = path.join(HERE, "out/pptx-full"), SAM = path.join(HERE, "samples");
fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, m) => { console.log((c ? "  ✓ " : "  ✗ ") + m); if (!c) fails++; };

// 표본: 기능 표본 + 4번 슬라이드에 PNG 그림 「사진」
execFileSync("node", [path.join(HERE, "gen/make-pptx-features.mjs")]);
{
  const z = await JSZip.loadAsync(fs.readFileSync(path.join(SAM, "pptx-features.pptx")));
  z.file("ppt/media/image9.png", fs.readFileSync(path.join(SAM, "pptx-img.png")));
  let ct = await z.file("[Content_Types].xml").async("string"); if (!/Extension="png"/.test(ct)) ct = ct.replace("<Default ", '<Default Extension="png" ContentType="image/png"/><Default '); z.file("[Content_Types].xml", ct);
  let r4 = await z.file("ppt/slides/_rels/slide4.xml.rels").async("string"); r4 = r4.replace("</Relationships>", '<Relationship Id="rIdPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image9.png"/></Relationships>'); z.file("ppt/slides/_rels/slide4.xml.rels", r4);
  let s4 = await z.file("ppt/slides/slide4.xml").async("string");
  s4 = s4.replace("</p:spTree>", '<p:pic><p:nvPicPr><p:cNvPr id="90" name="사진"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="1000000" y="1500000"/><a:ext cx="4000000" cy="3000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree>');
  z.file("ppt/slides/slide4.xml", s4);
  // 3번 슬라이드: 조직도 SmartArt(모든 수준에 상자) + Word 문서 OLE
  const G = (n) => `{10000000-0000-4000-8000-${String(n).padStart(12, "0")}}`, DGN = 'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const T = (s) => `<dgm:t><a:bodyPr/><a:lstStyle/><a:p>${s ? `<a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>${s}</a:t></a:r>` : '<a:endParaRPr lang="ko-KR"/>'}</a:p></dgm:t>`;
  const org = [["대표", null], ["개발", 0], ["영업", 0]];
  let pts = `<dgm:pt modelId="${G(1)}" type="doc"><dgm:prSet loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/orgChart1" loCatId="hierarchy" qsTypeId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1" qsCatId="simple" csTypeId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2" csCatId="accent1"/><dgm:spPr/>${T("")}</dgm:pt>`, cxs = "", dsp = "";
  const pos = [[900000, 0], [0, 1500000], [1900000, 1500000]];
  org.forEach(([s, par], i) => {
    pts += `<dgm:pt modelId="${G(10 + i)}"><dgm:prSet phldrT="[텍스트]"/><dgm:spPr/>${T(s)}</dgm:pt><dgm:pt modelId="${G(20 + i)}" type="parTrans" cxnId="${G(40 + i)}"><dgm:prSet/><dgm:spPr/>${T("")}</dgm:pt><dgm:pt modelId="${G(30 + i)}" type="sibTrans" cxnId="${G(40 + i)}"><dgm:prSet/><dgm:spPr/>${T("")}</dgm:pt><dgm:pt modelId="${G(50 + i)}" type="pres"><dgm:prSet presAssocID="${G(10 + i)}" presName="rootText" presStyleLbl="node0" presStyleIdx="${i}" presStyleCnt="3"/><dgm:spPr/></dgm:pt>`;
    cxs += `<dgm:cxn modelId="${G(40 + i)}" srcId="${par == null ? G(1) : G(10 + par)}" destId="${G(10 + i)}" srcOrd="${par == null ? 0 : i - 1}" destOrd="0" parTransId="${G(20 + i)}" sibTransId="${G(30 + i)}"/><dgm:cxn modelId="${G(60 + i)}" type="presOf" srcId="${G(10 + i)}" destId="${G(50 + i)}" srcOrd="0" destOrd="0"/>`;
    dsp += `<dsp:sp modelId="${G(50 + i)}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="${pos[i][0]}" y="${pos[i][1]}"/><a:ext cx="1700000" cy="800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2E75B6"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="2000"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>${s}</a:t></a:r></a:p></dsp:txBody></dsp:sp>`;
  });
  const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  z.file("ppt/diagrams/data2.xml", `${H}<dgm:dataModel ${DGN}><dgm:ptLst>${pts}</dgm:ptLst><dgm:cxnLst>${cxs}</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId26" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`);
  for (const k of ["layout", "quickStyle", "colors"]) { let s = await z.file(`ppt/diagrams/${k}1.xml`).async("string"); if (k === "layout") s = s.replace(/layout\/process1/, "layout/orgChart1"); z.file(`ppt/diagrams/${k}2.xml`, s); }
  z.file("ppt/diagrams/drawing2.xml", `${H}<dsp:drawing xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${dsp}</dsp:spTree></dsp:drawing>`);
  z.file("ppt/embeddings/Microsoft_Word_Document1.docx", fs.readFileSync(path.join(SAM, "notes.docx")));
  ct = await z.file("[Content_Types].xml").async("string");
  const ov = (pn, ty) => `<Override PartName="/${pn}" ContentType="${ty}"/>`;
  ct = ct.replace("</Types>", ov("ppt/diagrams/data2.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml") + ov("ppt/diagrams/layout2.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml") + ov("ppt/diagrams/quickStyle2.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml") + ov("ppt/diagrams/colors2.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml") + ov("ppt/diagrams/drawing2.xml", "application/vnd.ms-office.drawingml.diagramDrawing+xml") + "</Types>");
  if (!/Extension="docx"/.test(ct)) ct = ct.replace("<Default ", '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/><Default ');
  z.file("[Content_Types].xml", ct);
  const RTp = (s) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + s;
  let r3 = await z.file("ppt/slides/_rels/slide3.xml.rels").async("string");
  r3 = r3.replace("</Relationships>", [["rId20", RTp("package"), "../embeddings/Microsoft_Word_Document1.docx"], ["rId22", RTp("diagramData"), "../diagrams/data2.xml"], ["rId23", RTp("diagramLayout"), "../diagrams/layout2.xml"], ["rId24", RTp("diagramQuickStyle"), "../diagrams/quickStyle2.xml"], ["rId25", RTp("diagramColors"), "../diagrams/colors2.xml"], ["rId26", "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", "../diagrams/drawing2.xml"]].map(([i, ty, tg]) => `<Relationship Id="${i}" Type="${ty}" Target="${tg}"/>`).join("") + "</Relationships>");
  z.file("ppt/slides/_rels/slide3.xml.rels", r3);
  let s3 = await z.file("ppt/slides/slide3.xml").async("string");
  s3 = s3.replace("</p:spTree>", `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="OLE 워드"/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="8300000" y="500000"/><a:ext cx="3000000" cy="2250000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Document" r:id="rId20" imgW="400" imgH="300" progId="Word.Document.12"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="8300000" y="500000"/><a:ext cx="3000000" cy="2250000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:oleObj></a:graphicData></a:graphic></p:graphicFrame><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="31" name="조직도"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="8300000" y="3000000"/><a:ext cx="3700000" cy="3500000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId22" r:lo="rId23" r:qs="rId24" r:cs="rId25"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree>`);
  z.file("ppt/slides/slide3.xml", s3);
  fs.writeFileSync(path.join(SAM, "pptx-full.pptx"), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

const t = await open("pptx-full.pptx", { width: 1600, height: 1000 }); const P = t.page;
const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
const xml = (p) => api("xml", p);
const wait = (ms = 200) => P.waitForTimeout(ms);
const insertFile = (fn, file, name) => P.evaluate(async ([fn, file, name]) => { const b = await (await fetch("/test/samples/" + file)).arrayBuffer(); await window.__fraxgenState().api[fn]({ name, type: "", bytes: new Uint8Array(b) }); }, [fn, file, name]);
const center = (sel) => P.evaluate((s) => { const e = document.querySelector(s); if (!e) return null; const r = e.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; }, sel);
async function dragFrom(sel, dx, dy, opt) { const c = await center(sel); if (!c) return false; await P.mouse.move(c.x, c.y); await P.mouse.down(); for (let i = 1; i <= 5; i++) await P.mouse.move(c.x + (dx * i) / 5, c.y + (dy * i) / 5); await P.mouse.up(); await wait(opt || 150); return true; }

console.log("EMF 안의 글자");
await api("go", 0); await wait(300);
await insertFile("insertImage", "pptx-pic-text.emf", "글자도면.emf"); await wait(1200);
const emfTxt = await P.evaluate(async () => { const ims = Array.from(document.querySelectorAll(".px-main-slide image")); const u = ims.map((i) => i.getAttribute("href") || i.getAttribute("xlink:href")).filter(Boolean).pop(); if (!u) return ""; return await (await fetch(u)).text(); });
ok(/<text/.test(emfTxt) && /Hanjang/.test(emfTxt), "EMF → SVG 에 <text> 와 「Hanjang」 글자가 살아 있음");

console.log("deflate 압축 TIFF");
await insertFile("insertImage", "pptx-pic-deflate.tif", "압축.tif"); await wait(1200);
const tif = await P.evaluate(async () => { const ims = Array.from(document.querySelectorAll(".px-main-slide image")); const u = ims.map((i) => i.getAttribute("href") || i.getAttribute("xlink:href")).filter(Boolean).pop(); const im = new Image(); im.src = u; try { await im.decode(); } catch { return null; } return [im.naturalWidth, im.naturalHeight]; });
ok(tif && tif[0] === 320 && tif[1] === 200, "deflate TIFF 풀어서 320×200 으로 그림 " + JSON.stringify(tif));
ok(/Extension="tif"/.test(await xml("[Content_Types].xml")), "Content_Types 에 tif");

console.log("조절점 — 모든 조절값 도형 · 회전 · 대칭");
const adjVal = async (nm) => { const m = new RegExp(`<a:gd name="${nm || "adj"}" fmla="val (-?\\d+)"`).exec(await xml()); return m ? +m[1] : null; };
await api("insertShape", "star5"); await wait();
ok((await P.locator(".px-adj").count()) >= 1, "별(star5) 조절점 보임 — 표에 없는 도형도 경로로 찾음");
await dragFrom(".px-adj", 0, -15); const sa = await adjVal("adj");
ok(sa != null, "별 조절점 끌기 → avLst adj " + sa + " " + ((/star5"><a:avLst>.*?<\/a:avLst>|star5"><a:avLst\/>/.exec(await xml()) || [""])[0]));
await api("insertShape", "wedgeRectCallout"); await wait();
const nAdj = await P.locator(".px-adj").count();
ok(nAdj >= 1, "설명선 조절점 " + nAdj + "개");
await api("rotate90", 90); await wait();
ok((await P.locator(".px-adj").count()) === nAdj, "90° 회전 뒤에도 조절점 그대로");
const before1 = await xml();
await dragFrom(".px-adj", 30, 10);
const after1 = await xml();
ok(before1 !== after1 && /wedgeRectCallout"><a:avLst><a:gd name="adj1"/.test(after1), "회전된 설명선 조절점 끌기 → adj1/adj2 기록");
await api("flip", "H"); await wait();
ok((await P.locator(".px-adj").count()) === nAdj, "좌우 대칭 뒤에도 조절점");
const b2 = await xml(); await dragFrom(".px-adj", -20, 0); ok(b2 !== await xml(), "대칭 도형 조절점 끌기 → 값 바뀜");
await api("undo"); await wait(); ok(b2 === await xml(), "실행 취소");

console.log("부드러운 가장자리");
await api("insertShape", "ellipse"); await wait();
await api("setEffect", "softEdge", 1); await wait(300);
const se = await P.evaluate(() => { const b = document.querySelector(".px-main-slide [data-softedge]"); if (!b) return null; const f = b.querySelector("filter"); return { r: +b.dataset.softedge, morph: !!(f && f.querySelector("feMorphology")), blur: !!(f && f.querySelector("feGaussianBlur")), comp: !!(f && f.querySelector("feComposite")) }; });
ok(se && se.r > 5 && se.morph && se.blur && se.comp, "softEdge 10pt → SVG 필터(침식 + 흐림 + 합성) " + JSON.stringify(se));
ok(/<a:softEdge rad="127000"\/>/.test(await xml()), "XML a:softEdge");

console.log("끌어 자르기");
await api("go", 3); await wait(300); await api("selectByName", "사진");
const rc0 = (await api("rectOfSel"))[0];
await P.dblclick(".px-main-slide .px-front > [data-top]:last-child").catch(() => {}); await wait();
if (!(await api("cropping"))) await api("cropMode", true);
await wait();
ok((await api("cropping")) && (await P.locator(".px-crop").count()) === 8 && (await P.locator(".px-cropghost").count()) === 1, "자르기 모드 — 검은 손잡이 8개 + 원래 그림 테두리");
await dragFrom(".px-crop-w", 60, 0);
await dragFrom(".px-crop-s", 0, -40);
const cx1 = await xml(), rc1 = (await api("rectOfSel"))[0];
const srm = /<a:srcRect l="(\d+)" b="(\d+)"\/>/.exec(cx1);
ok(srm && +srm[1] > 5000 && +srm[2] > 5000, "왼쪽·아래 손잡이 끌기 → srcRect " + (srm && srm[0]));
ok(rc1.x > rc0.x && rc1.w < rc0.w && rc1.h < rc0.h && Math.abs(rc1.y - rc0.y) < 2, "보이는 그림 틀이 줄어듦(왼쪽 x 오른쪽으로, 위는 그대로)");
await P.keyboard.press("Escape"); await wait();
ok(!(await api("cropping")) && (await P.locator(".px-crop").count()) === 0, "Esc → 자르기 끝");
await api("undo"); await api("undo"); await wait();
ok(!/<a:srcRect l=/.test(await xml()), "실행 취소 두 번 → 자르기 없음");

console.log("안내선 (viewProps 저장)");
await api("addGuide", true); await wait();
let vp = await xml("ppt/viewProps.xml");
ok(/<p:guide pos="\d+" userDrawn="1"\/>/.test(vp) && /showGuides="1"/.test(vp), "세로 안내선 → viewProps guideLst");
ok(/viewProps/.test(await xml("ppt/_rels/presentation.xml.rels")) && /viewProps\+xml/.test(await xml("[Content_Types].xml")), "viewProps 관계·형식");
await api("addGuide", false); await wait();
ok((await P.locator(".px-sguide").count()) === 2, "안내선 2개 화면에");
const g0 = (await api("guides"))[0].p;
{ const r = await P.evaluate(() => { const q = document.querySelector(".px-sguide.v").getBoundingClientRect(); return { x: q.left + q.width / 2, y: q.top + q.height * 0.2 }; }); await P.mouse.move(r.x, r.y); await P.mouse.down(); for (let i = 1; i <= 5; i++) await P.mouse.move(r.x + 24 * i, r.y); await P.mouse.up(); await wait(); }
const g1 = (await api("guides")).find((g) => g.v).p;
ok(g1 > g0 + 300000, `세로 안내선 끌기 ${g0} → ${g1}`);
// 안내선에 맞춰 붙기
await api("selectByName", "사진"); const rr = (await api("rectOfSel"))[0];
const box0 = await P.evaluate(() => { const r = document.querySelector(".px-selbox").getBoundingClientRect(); return { l: r.left, t: r.top, w: r.width, h: r.height }; });
const gx = await P.evaluate(() => document.querySelector(".px-sguide.v").getBoundingClientRect().left + 3);
const sx0 = box0.l + box0.w / 2, sy0 = box0.t + box0.h / 2, ddx = gx + 3 - box0.l;
await P.mouse.move(sx0, sy0); await P.mouse.down();
for (let i = 1; i <= 6; i++) await P.mouse.move(sx0 + (ddx * i) / 6, sy0 + 2);
await P.mouse.up(); await wait();
const rr2 = (await api("rectOfSel"))[0];
ok(Math.abs(rr2.x - g1) < 2 || Math.abs(rr2.x + rr2.w / 2 - g1) < 2 || Math.abs(rr2.x + rr2.w - g1) < 2, `끌어 옮기면 안내선(${g1})에 붙음 → x ${rr2.x}`);
void rr;
await api("undo"); await wait();
await dragFrom(".px-sguide.h", 0, -2000);
ok((await api("guides")).length === 1 && (await P.locator(".px-sguide").count()) === 1, "슬라이드 밖으로 끌면 안내선 삭제");
await P.click(".px-sguide.v", { button: "right" }); await wait();
ok(await P.locator(".fx-menu .fx-item", { hasText: "안내선 삭제" }).count() === 1, "안내선 우클릭 메뉴");
await P.keyboard.press("Escape");

console.log("마스터 보기 — 레이아웃 삽입 · 이름 · 개체 틀 · 복제 · 삭제");
await api("toggleMaster"); await wait(300);
const n0 = (await api("slidePaths")).length;
await api("go", 1); await wait();
await api("addLayout"); await wait(300);
const lp = (await api("slidePaths"));
const newL = lp.find((q) => !/slideMaster/.test(q) && /slideLayout5\.xml$/.test(q));
ok(lp.length === n0 + 1 && !!newL, "레이아웃 삽입 → " + newL);
ok(/<p:sldLayout [^>]*preserve="1"/.test(await xml(newL)) && /type="title"/.test(await xml(newL)) && /type="sldNum"/.test(await xml(newL)), "새 레이아웃 — 제목·날짜·바닥글·번호 자리");
const mxml = await xml("ppt/slideMasters/slideMaster1.xml");
ok((mxml.match(/<p:sldLayoutId /g) || []).length === 5 && /slideLayout5\.xml/.test(await xml("ppt/slideMasters/_rels/slideMaster1.xml.rels")) && /slideLayout5\.xml" ContentType="application\/vnd.openxmlformats-officedocument.presentationml.slideLayout\+xml"/.test(await xml("[Content_Types].xml")), "마스터 sldLayoutIdLst · 관계 · 형식");
const li = (await api("slidePaths")).indexOf(newL);
await api("renameLayoutTo", li, "제품 소개"); await wait();
ok(/<p:cSld name="제품 소개">/.test(await xml(newL)), "레이아웃 이름 바꾸기");
await api("insertPlaceholder", "pic"); await wait();
ok(/<p:ph type="pic" idx="13"\/>/.test(await xml(newL)), "그림 개체 틀 넣기 (idx 13)");
await api("insertPlaceholder", "body"); await wait();
ok(/<p:ph type="body" idx="14" sz="quarter"\/>/.test(await xml(newL)), "텍스트 개체 틀 넣기");
await api("dupLayout", li); await wait(300);
const lp2 = await api("slidePaths");
ok(lp2.length === n0 + 2 && /1_제품 소개/.test(await xml(lp2[li + 1])), "레이아웃 복제 → 「1_제품 소개」");
await api("delLayout", li + 1); await wait(300);
ok((await api("slidePaths")).length === n0 + 1, "쓰지 않는 레이아웃 삭제");
const usedIdx = (await api("slidePaths")).findIndex((q) => /slideLayout2\.xml$/.test(q));
const uses = await api("layoutUsers", "ppt/slideLayouts/slideLayout2.xml");
await api("delLayout", usedIdx); await wait();
ok(uses.length === 0 || (await api("slidePaths")).length === n0 + 1, `쓰는 레이아웃(${uses.length}장)은 지우지 않음`);
await api("toggleMaster"); await wait(300);
const lays = await api("layouts");
ok(lays.some((l) => l.name === "제품 소개"), "기본 보기 「새 슬라이드」 목록에 새 레이아웃");
await api("newSlide", newL); await wait(300);
const nsp = (await api("slidePaths"))[await api("cur")];
ok(/<p:ph type="pic" idx="13"\/>/.test(await xml(nsp)), "새 레이아웃으로 만든 슬라이드에 그림 개체 틀");
ok(/slideLayout5\.xml/.test(await xml(nsp.replace("slides/", "slides/_rels/") + ".rels")), "슬라이드 → 새 레이아웃 관계");

console.log("이동 경로");
await api("go", 0); await wait(300);
await api("insertShape", "rect"); await wait();
const rectName = (await api("sel"))[0];
await api("addEffect", "path", "right"); await wait();
const effs = await api("effects");
ok(effs.some((e) => e.cls === "path"), "이동 경로 효과 (presetClass=path) " + effs.map((e) => e.cls).join(","));
ok((await api("motionPaths")).includes("M 0 0 L 0.25 0 E"), "경로 M 0 0 L 0.25 0 E");
ok((await P.locator(".px-mpath").count()) === 1 && (await P.locator(".px-mpt").count()) === 2, "경로 선 + 점 2개(시작·끝)");
await dragFrom(".px-mpt:last-of-type", 0, 60);
const mp1 = (await api("motionPaths")).find((q) => /^M 0 0 L 0\.25 0\.\d+/.test(q));
ok(!!mp1, "끝점 끌기 → 경로 고침 " + (await api("motionPaths")).join(" | "));
await api("reverseMotion"); await wait();
ok((await api("motionPaths")).some((q) => /^M 0 0 L -0\.25 -0\.\d+ E$/.test(q)), "경로 반대로 " + (await api("motionPaths")).join(" | "));
await api("undo"); await wait();
await api("selectByName", rectName);
await api("addEffect", "path", "circle"); await wait();
ok((await api("motionPaths")).some((q) => /C .* Z$/.test(q)), "원 경로(곡선)");
const tm = await xml();
ok(/<p:animMotion origin="layout" path="[^"]+" pathEditMode="relative"/.test(tm) && /<p:attrName>ppt_x<\/p:attrName><p:attrName>ppt_y<\/p:attrName>/.test(tm), "animMotion 모양 (PowerPoint 와 같은 속성)");
// 쇼에서 재생: 첫 클릭에 오른쪽(+아래)으로 움직임
await api("slideShow", 0); await wait(600);
const spid = /<p:animMotion [^>]*><p:cBhvr><p:cTn [^>]*\/><p:tgtEl><p:spTgt spid="(\d+)"/.exec(tm)[1];
let guard = 0; while ((await api("showState")).si < (await api("showState")).steps && guard++ < 10) {
  const st = await api("showState"); const ef = await P.evaluate((sp) => { const e = document.querySelector(`.px-show [data-spid="${sp}"]`); return e ? e.getBoundingClientRect().left : null; }, spid);
  await api("showNext"); await wait(2300);
  const ef2 = await P.evaluate((sp) => { const e = document.querySelector(`.px-show [data-spid="${sp}"]`); return e ? e.getBoundingClientRect().left : null; }, spid);
  if (ef != null && ef2 != null && ef2 - ef > 50) { ok(true, `쇼에서 이동 경로 재생 — ${Math.round(ef)} → ${Math.round(ef2)}px`); guard = 99; break; }
  void st;
}
if (guard !== 99) ok(false, "쇼에서 이동 경로 재생");
await api("showStop"); await wait(300);

console.log("소리 · 동영상");
await api("setGuidesOn", false);
await api("go", 1); await wait(300);
await insertFile("insertMedia", "pptx-tone.wav", "알림음.wav"); await wait(800);
const s2 = await xml(), s2r = await xml((await api("slidePaths"))[1].replace("slides/", "slides/_rels/") + ".rels");
ok(/<a:audioFile r:link="rId\d+"\/>/.test(s2) && /<p14:media [^>]*r:embed="rId\d+"\/>/.test(s2) && /action="ppaction:\/\/media"/.test(s2), "소리 개체 (audioFile + p14:media)");
ok(/relationships\/media" Target="..\/media\/media\d+\.wav"/.test(s2r) && /relationships\/audio" Target="..\/media\/media\d+\.wav"/.test(s2r) && /relationships\/image" Target="..\/media\/image\d+\.png"/.test(s2r), "관계 media · audio · 아이콘 그림");
ok(/Extension="wav" ContentType="audio\/wav"/.test(await xml("[Content_Types].xml")), "Content_Types wav");
ok((await P.locator(".px-main-slide .px-mplay").count()) === 1, "편집 화면 ▶ 단추");
await P.click(".px-main-slide .px-mplay"); await wait(500);
ok((await api("playersPlaying")) === 1, "▶ 누르면 재생 중");
await P.click(".px-main-slide .px-mplay"); await wait(200);
ok((await api("playersPlaying")) === 0, "다시 누르면 일시 정지");
await api("addEffect", "mediacall", "play"); await wait();
const s2b = await xml();
ok(/presetClass="mediacall"/.test(s2b) && /<p:cmd type="call" cmd="playFrom\(0\.0\)">/.test(s2b) && /<p:audio><p:cMediaNode vol="80000">/.test(s2b), "미디어 재생 효과 + p:audio 노드");
await insertFile("insertMedia", "pptx-clip.webm", "화면.webm"); await wait(1500);
const s2c = await xml();
ok(/<a:videoFile r:link="rId\d+"\/>/.test(s2c), "동영상 개체 (videoFile)");
const poster = await P.evaluate(async () => { const b = Array.from(document.querySelectorAll(".px-main-slide .px-media")).pop(); const im = b && b.querySelector("image"); if (!im) return null; const i2 = new Image(); i2.src = im.getAttribute("href"); await i2.decode(); return [i2.naturalWidth, i2.naturalHeight]; });
ok(poster && poster[0] === 320 && poster[1] === 180, "동영상 첫 장면을 미리보기 그림으로 " + JSON.stringify(poster));
await api("slideShow", 1); await wait(600);
await api("showNext"); await wait(700);
ok((await api("playersPlaying")) >= 1, "쇼에서 클릭 → 소리 재생");
await P.click(".px-show .px-media:last-of-type .px-mplay").catch(() => {}); await wait(600);
const vplay = await P.evaluate(() => Array.from(document.querySelectorAll(".px-show video")).some((v) => !v.paused));
ok(vplay, "쇼에서 동영상 ▶ → 재생");
await api("showStop"); await wait(300);
ok((await api("playersPlaying")) === 0, "쇼를 마치면 소리·동영상 멈춤");


console.log("SmartArt 여러 수준 — 목록형(프로세스)");
const dlgOpen = async (name) => { await api("selectByName", name); const b = await P.locator(".px-selbox").first().boundingBox(); await P.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2); await wait(250); return (await P.locator(".px-dgm-dlg").count()) === 1; };
const dlgOk = async () => { await P.locator(".px-dgm-dlg .fx-dlg-foot button", { hasText: "확인" }).click(); await wait(350); };
const dtexts = (x) => [...x.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]);
const goPath = async (pp) => { await api("go", (await api("slidePaths")).indexOf(pp)); await wait(300); };
await goPath("ppt/slides/slide2.xml");
ok(await dlgOpen("SmartArt 프로세스"), "텍스트 창 열림");
await P.locator(".px-dgm-in").nth(1).click(); await P.keyboard.press("Tab"); await wait();
ok((await P.locator(".px-dgm-row").nth(1).getAttribute("data-level")) === "1", "Tab → 「실행」 한 수준 아래");
await P.locator(".px-dgm-row").nth(2).locator("button", { hasText: "↳" }).click(); await P.keyboard.insertText("세부 점검");
ok((await P.locator(".px-dgm-row").nth(3).getAttribute("data-level")) === "1", "↳ 하위 항목 추가");
await dlgOk();
let dd1 = await xml("ppt/diagrams/data1.xml"), dw1 = await xml("ppt/diagrams/drawing1.xml");
const nodeId = (x, s) => { const m = new RegExp(`<dgm:pt modelId="([^"]+)"[^>]*>(?:(?!<\\/dgm:pt>).)*<a:t>${s}</a:t>`).exec(x); return m && m[1]; };
const parOf = (x, s) => { const id = nodeId(x, s); const m = id && new RegExp(`<dgm:cxn [^>]*srcId="([^"]+)" destId="${id.replace(/[{}]/g, "\\$&")}"`).exec(x); return m && m[1]; };
ok(parOf(dd1, "실행") === nodeId(dd1, "계획") && parOf(dd1, "세부 점검") === nodeId(dd1, "점검"), "데이터: 실행 ⊂ 계획, 세부 점검 ⊂ 점검 (parOf 연결)");
ok(!/type="pres"/.test(dd1) || !/presAssocID="[^"]*"[^>]*presName="node"/.test(dd1), "구조가 바뀐 노드의 표시 점은 지움(PowerPoint 가 다시 만듦)");
const boxes1 = [...dw1.matchAll(/<dsp:sp modelId="[^"]+">[\s\S]*?<\/dsp:sp>/g)].map((m) => m[0]);
const rr1 = boxes1.filter((b) => /prst="roundRect"/.test(b)), ar1 = boxes1.filter((b) => /prst="rightArrow"/.test(b));
ok(rr1.length === 2 && ar1.length === 1, `그림: 맨 위 상자 2 · 화살표 1 (${rr1.length}/${ar1.length})`);
ok(/<a:t>계획<\/a:t>[\s\S]*<a:pPr marL="228600" lvl="1" indent="-114300" algn="l"><a:buChar char="•"\/><\/a:pPr><a:r>[\s\S]*?<a:t>실행<\/a:t>/.test(rr1[0]), "첫 상자 안에 「실행」 글머리(lvl 1)");
ok(/<a:t>세부 점검<\/a:t>/.test(rr1[1]), "둘째 상자 안에 「세부 점검」");
ok(await P.evaluate(() => Array.from(document.querySelectorAll(".px-main-slide .px-front [data-top] *")).some((e) => e.textContent === "세부 점검")), "화면에도 그려짐");
ok(await dlgOpen("SmartArt 프로세스") && (await P.locator(".px-dgm-row").nth(1).getAttribute("data-level")) === "1", "다시 열면 수준 그대로 읽음");
await P.locator(".px-dgm-in").nth(1).click(); await P.keyboard.press("Shift+Tab");
await P.locator(".px-dgm-row").nth(3).locator("button", { hasText: "✕" }).click();
await dlgOk();
dd1 = await xml("ppt/diagrams/data1.xml"); dw1 = await xml("ppt/diagrams/drawing1.xml");
ok(dtexts(dd1).join() === "계획,실행,점검" && (dw1.match(/prst="roundRect"/g) || []).length === 3 && (dw1.match(/prst="rightArrow"/g) || []).length === 2, "Shift+Tab · ✕ → 다시 상자 3 · 화살표 2 " + dtexts(dd1).join());
await api("undo"); await wait();
ok(/<a:t>세부 점검<\/a:t>/.test(await xml("ppt/diagrams/data1.xml")), "실행 취소 → 여러 수준으로");
await api("redo"); await wait();

console.log("SmartArt 여러 수준 — 조직도(나무)");
await goPath("ppt/slides/slide3.xml");
ok(await dlgOpen("조직도"), "조직도 텍스트 창");
ok((await P.locator(".px-dgm-row").count()) === 3 && (await P.locator(".px-dgm-row").nth(2).getAttribute("data-level")) === "1", "대표 / 개발 · 영업(수준 1)");
await P.locator(".px-dgm-in").nth(1).click(); await P.keyboard.press("End"); await P.keyboard.press("Enter"); await P.keyboard.insertText("인사");
await P.locator(".px-dgm-in").nth(3).click(); await P.keyboard.press("Tab");
await dlgOk();
const dd2 = await xml("ppt/diagrams/data2.xml"), dw2 = await xml("ppt/diagrams/drawing2.xml");
ok(parOf(dd2, "인사") === nodeId(dd2, "대표") && parOf(dd2, "영업") === nodeId(dd2, "인사"), "데이터: 인사 ⊂ 대표, 영업 ⊂ 인사");
const tb = [...dw2.matchAll(/<dsp:sp modelId="[^"]+">(?:(?!<\/dsp:sp>)[\s\S])*?<a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>(?:(?!<\/dsp:sp>)[\s\S])*?prst="rect"(?:(?!<\/dsp:sp>)[\s\S])*?<a:t>([^<]+)<\/a:t>/g)].map((m) => ({ x: +m[1], y: +m[2], w: +m[3], t: m[5] }));
const by = Object.fromEntries(tb.map((b) => [b.t, b]));
ok(tb.length === 4 && by["대표"].y < by["개발"].y && by["개발"].y === by["인사"].y && by["인사"].y < by["영업"].y, "나무 배치: 대표 위 → 개발·인사 → 영업 " + tb.map((b) => b.t + "@" + b.y).join(" "));
ok(Math.abs(by["영업"].x - by["인사"].x) < 2 && by["개발"].x + by["개발"].w <= by["인사"].x, "자식 하나면 부모 바로 아래, 형제는 겹치지 않음");
ok((dw2.match(/<a:custGeom>/g) || []).length === 3, "이음선 3개 (꺾은선)");
await P.keyboard.press("Escape");

console.log("EMF 곡선(타원) 매끈하게");
{
  const circ = await P.evaluate(async () => {
    const im = document.querySelectorAll(".px-main-slide image")[0]; const i = new Image(); i.src = im.getAttribute("href"); await i.decode();
    const c = document.createElement("canvas"); c.width = 400; c.height = 300; const g = c.getContext("2d"); g.drawImage(i, 0, 0, 400, 300);
    const d = g.getImageData(0, 0, 400, 300).data, blue = (x, y) => { const k = (y * 400 + x) * 4; return d[k + 2] > 140 && d[k] < 90; };
    const rows = []; for (let y = 0; y < 300; y++) { let l = -1, r = -1; for (let x = 0; x < 400; x++) if (blue(x, y)) { if (l < 0) l = x; r = x; } if (l >= 0) rows.push([y, l, r]); }
    if (!rows.length) return null;
    const y0 = rows[0][0], y1 = rows[rows.length - 1][0], x0 = Math.min(...rows.map((q) => q[1])), x1 = Math.max(...rows.map((q) => q[2]));
    const cx = (x0 + x1) / 2, cy = (y0 + y1) / 2, rx = (x1 - x0) / 2, ry = (y1 - y0) / 2; let dev = 0;
    for (const [y, l, r] of rows) { const u = (y - cy) / ry; if (Math.abs(u) > 0.9) continue; const hw = rx * Math.sqrt(1 - u * u); dev = Math.max(dev, Math.abs(cx - hw - l), Math.abs(cx + hw - r)); }
    return { w: x1 - x0 + 1, h: y1 - y0 + 1, dev };
  });
  ok(circ && circ.w > 50 && circ.dev < 3, `EMF 원(베지어 경로)이 매끈한 원 — 테두리가 원에서 벗어난 최대 ${circ && circ.dev.toFixed(1)}px · ${circ && circ.w}×${circ && circ.h}`);
}

console.log("OLE — 포함된 엑셀을 한장 시트로 고치기");
const banner0 = await P.evaluate(() => { const b = document.querySelector("#banner"); return b ? (b.hidden ? "" : b.textContent) : ""; });
{
  const tg = await P.evaluate(() => Array.from(document.querySelectorAll(".px-main-slide .px-oletag")).map((e) => { const r = e.getBoundingClientRect(), f = e.parentElement.getBoundingClientRect(); return { tb: r.bottom, ft: f.top }; }));
  ok(tg.length === 2 && tg.every((q) => q.tb <= q.ft + 1), "OLE 꼬리표는 개체 틀 바깥 위쪽(미리보기와 안 겹침)");
}
await api("selectByName", "OLE 엑셀");
const relOle = async () => (/Id="rId5" Type="[^"]+" Target="([^"]+)"/.exec(await xml("ppt/slides/_rels/slide3.xml.rels")) || [])[1];
const oleRid = async (nm) => { const s = await xml(); const i = s.indexOf(`name="${nm}"`); return (/<p:oleObj [^>]*r:id="([^"]+)"/.exec(s.slice(i)) || [])[1]; };
const targetOf = async (rid) => (new RegExp(`Id="${rid}" Type="[^"]+" Target="([^"]+)"`).exec(await xml("ppt/slides/_rels/slide3.xml.rels")) || [])[1];
const t0 = await targetOf(await oleRid("OLE 엑셀"));
{ const b = await P.locator(".px-selbox").first().boundingBox(); await P.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2); }
await P.waitForSelector(".px-oleov .xs", { timeout: 20000 }).catch(() => {});
ok((await P.locator(".px-oleov .xs").count()) === 1, "두 번 누르면 덮개 창에 한장 시트 편집기");
await P.locator(".px-oleov .xs-name").click(); await P.keyboard.press("Control+a"); await P.keyboard.type("A1"); await P.keyboard.press("Enter"); await wait(200);
await P.keyboard.type("777"); await P.keyboard.press("Enter"); await wait(300);
ok((await api("slidePaths"))[await api("cur")] === "ppt/slides/slide3.xml", "시트에서 입력하는 동안 발표 편집기 키 처리 멈춤(슬라이드 그대로)");
await P.locator(".px-ole-ok").click(); await wait(800);
ok((await P.locator(".px-oleov").count()) === 0 && !(await api("subOpen")), "슬라이드에 넣고 닫기 → 덮개 닫힘");
const banner1 = await P.evaluate(() => { const b = document.querySelector("#banner"); return b ? (b.hidden ? "" : b.textContent) : ""; });
ok(banner1 === banner0 && !/슬라이서|ActiveX/.test(banner1), `닫은 뒤 배너가 pptx 것 그대로 「${banner1}」`);
ok(await P.evaluate(() => document.body.dataset.kind === "pptx" && !document.querySelector(".xs-host, .xs")), "body 종류 pptx · 시트 화면 남지 않음");
const t1 = await targetOf(await oleRid("OLE 엑셀"));
ok(t1 && t1 !== t0 && /\.xlsx$/.test(t1), `관계가 새 개체 파트로 ${t0} → ${t1}`);
{ const zb = await JSZip.loadAsync(Buffer.from(await api("partBytes", "ppt/" + t1.replace(/^\.\.\//, "")))); const sx = await zb.file("xl/worksheets/sheet1.xml").async("string"); const ssx = zb.file("xl/sharedStrings.xml") ? await zb.file("xl/sharedStrings.xml").async("string") : ""; ok(/<c r="A1"[^>]*>(?:<f>[^<]*<\/f>)?<v>777<\/v>/.test(sx) || /777/.test(ssx), "다시 넣은 xlsx 의 A1 = 777"); }
const s3a = await xml(); const ib = /name="OLE 엑셀"[\s\S]*?<a:blip r:embed="([^"]+)"/.exec(s3a)[1];
ok(/\.png$/.test(await targetOf(ib)), "미리보기 그림을 새로 그려 PNG 로");
await api("undo"); await wait();
ok((await targetOf(await oleRid("OLE 엑셀"))) === t0, "실행 취소 → 원래 개체");
await api("redo"); await wait();
const keysOk = await (async () => { await api("selectByName", "OLE 엑셀"); await P.keyboard.press("Escape"); return (await api("sel")).length === 0; })();
ok(keysOk, "덮개를 닫은 뒤 발표 편집기 키 다시 동작");

console.log("OLE — 포함된 Word 문서");
await api("selectByName", "OLE 워드");
const w0 = await targetOf(await oleRid("OLE 워드"));
await api("oleEdit"); await P.waitForSelector(".px-oleov .docxhost", { timeout: 30000 }).catch(() => {});
ok((await P.locator(".px-oleov .docxhost").count()) === 1, "Word 개체 → 한장 문서 편집기");
await wait(1500);
await api("oleCommit"); await wait(800);
const w1 = await targetOf(await oleRid("OLE 워드"));
ok(w1 && w1 !== w0 && /\.docx$/.test(w1) && (await P.locator(".px-oleov").count()) === 0 && !(await P.evaluate(() => document.body.classList.contains("fx-docx"))), `문서 다시 넣기 → ${w1}, 화면 원래대로`);
ok(await P.evaluate(() => getComputedStyle(document.querySelector("#top")).display !== "none"), "발표 도구 줄 다시 보임");

console.log("OLE — 내보내기 · 바꿔 넣기");
await api("selectByName", "OLE 엑셀");
const dl = P.waitForEvent("download", { timeout: 5000 }).catch(() => null);
const ex = await api("oleExport"); const dlv = await dl;
ok(ex && /\.xlsx$/.test(ex.name) && ex.size > 1000 && (!dlv || /\.xlsx$/.test(dlv.suggestedFilename())), "개체 내보내기 → " + (ex && ex.name) + (dlv ? " (내려받기 " + dlv.suggestedFilename() + ")" : ""));
await P.evaluate(async () => { const b = await (await fetch("/test/samples/formulas.xlsx")).arrayBuffer(); await window.__fraxgenState().api.oleReplace({ name: "formulas.xlsx", bytes: new Uint8Array(b) }); }); await wait(500);
const t2 = await targetOf(await oleRid("OLE 엑셀"));
ok(t2 && t2 !== t1, "바꿔 넣기 (xlsx) → " + t2);
await P.evaluate(async () => { const b = await (await fetch("/test/samples/notes.docx")).arrayBuffer(); await window.__fraxgenState().api.oleReplace({ name: "notes.docx", bytes: new Uint8Array(b) }); }); await wait(500);
const s3b = await xml(), i3 = s3b.indexOf('name="OLE 엑셀"');
ok(/\.docx$/.test(await targetOf(await oleRid("OLE 엑셀"))) && /progId="Word\.Document\.12"/.test(s3b.slice(i3, i3 + 900)), "엑셀 개체를 Word 문서로 바꿔 넣기 → progId 도 Word");

await t.shot("out/pptx-full/final.png");
console.log("저장 · 검사");
ok(t.errors.length === 0, "페이지 오류 0 " + t.errors.slice(0, 2).join(" | "));
ok(t.external.length === 0, "바깥 요청 0");
const bytes = await t.save("out/pptx-full/full-edited.pptx");
await t.close();
const z2 = await JSZip.loadAsync(bytes);
ok(!!z2.file(/ppt\/media\/media\d+\.wav/)[0] && !!z2.file(/ppt\/media\/media\d+\.webm/)[0], "저장 파일에 소리·동영상 포함");
ok(/<p:guide /.test(await z2.file("ppt/viewProps.xml").async("string")), "저장 파일 viewProps 안내선");
const v = await validatePptx(bytes, { lo: true, png: path.join(OUT, "lo") });
ok(!v.problems.length, "OOXML 구조 검사 " + (v.problems.slice(0, 5).join(" / ") || "문제 없음"));
ok(/^5 /.test(v.info.python || ""), "python-pptx 로 열림: " + v.info.python);
const z3 = await JSZip.loadAsync(bytes);
const emb = Object.keys(z3.files).filter((n) => /^ppt\/embeddings\//.test(n));
const relAll = (await Promise.all(Object.keys(z3.files).filter((n) => /\.rels$/.test(n)).map((n) => z3.file(n).async("string")))).join("");
ok(emb.every((n) => relAll.includes(n.split("/").pop())), "저장 파일에 버려진 개체 파트 없음: " + emb.join(", "));
const xl = emb.find((n) => /Worksheet\d*\.xlsx$/.test(n) && relAll.includes(n.split("/").pop()));
void xl;
ok(v.info.loPages === 5, "LibreOffice 변환 5쪽 " + v.info.loPages);
await stop();
console.log(fails ? `실패 ${fails}개` : "모두 통과");
process.exit(fails ? 1 : 0);
