// 기능 시험용 덱 만들기 — node test/gen/make-pptx-features.mjs → test/samples/pptx-features.pptx
// 빈 서식(blank.pptx)에 손으로 OOXML 을 넣는다(그림은 make-pptx-media.mjs, 내장 엑셀은 make-pptx-gen.mjs 결과): 전환 · 애니메이션(클릭/함께/다음에 · 문단별) · SmartArt(기본 프로세스) · OLE(EMF 미리보기) · EMF/WMF/TIFF 그림 · 하이퍼링크
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url"; import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const JSZip = require("../../build/node_modules/jszip");
JSZip.defaults.date = new Date(Date.UTC(2026, 0, 1));   // 견본을 다시 만들어도 바이트가 같게(zip 안 시각 고정)
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, "../..");
// 재료(그림 · 차트 덱)가 없으면 먼저 만든다
import { execFileSync } from "node:child_process";
if (!fs.existsSync(path.join(ROOT, "test/samples/pptx-pic.emf"))) execFileSync("node", [path.join(HERE, "make-pptx-media.mjs")], { stdio: "inherit" });
if (!fs.existsSync(path.join(ROOT, "test/samples/pptx-gen.pptx"))) execFileSync("node", [path.join(HERE, "make-pptx-gen.mjs")], { stdio: "inherit" });
const zip = await JSZip.loadAsync(fs.readFileSync(path.join(ROOT, "ext/media/templates/blank.pptx")));
const NS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const RT = (s) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + s;
const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`;
const GRP = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
const xf = (x, y, w, h) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
const box = (id, name, x, y, w, h, fill, text, prst = "rect") => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xf(x, y, w, h)}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>${(Array.isArray(text) ? text : [text]).map((t) => `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="2000"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>${t}</a:t></a:r></a:p>`).join("")}</p:txBody></p:sp>`;
const sld = (body, extra = "") => `${HEAD}<p:sld ${NS}><p:cSld><p:spTree>${GRP}${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${extra}</p:sld>`;
const rels = (list) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, t, tg, ext]) => `<Relationship Id="${id}" Type="${t}" Target="${tg}"${ext ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`;
const LAY = [RT("slideLayout"), "../slideLayouts/slideLayout2.xml"];
let ct = await zip.file("[Content_Types].xml").async("string");
const override = (p, t) => { ct = ct.replace("</Types>", `<Override PartName="/${p}" ContentType="${t}"/></Types>`); };
const deflt = (e, t) => { if (!ct.includes(`Extension="${e}"`)) ct = ct.replace(/<Override/, `<Default Extension="${e}" ContentType="${t}"/><Override`); };
const SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";

// 1) 애니메이션 · 전환(페이드, p14:dur) · 하이퍼링크
const eff = (id, cls, sub, node, delay, spid, body, grp = 0) => `<p:par><p:cTn id="0" presetID="${id}" presetClass="${cls}" presetSubtype="${sub}" fill="hold" grpId="${grp}" nodeType="${node}"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst><p:childTnLst>${body}</p:childTnLst></p:cTn></p:par>`;
const T = (spid, p) => `<p:tgtEl><p:spTgt spid="${spid}">${p != null ? `<p:txEl><p:pRg st="${p}" end="${p}"/></p:txEl>` : ""}</p:spTgt></p:tgtEl>`;
const vis = (spid, p, v = "visible", d = 0) => `<p:set><p:cBhvr><p:cTn id="0" dur="1" fill="hold"><p:stCondLst><p:cond delay="${d}"/></p:stCondLst></p:cTn>${T(spid, p)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${v}"/></p:to></p:set>`;
const fx = (spid, p, f, tr = "in", dur = 500) => `<p:animEffect transition="${tr}" filter="${f}"><p:cBhvr><p:cTn id="0" dur="${dur}"/>${T(spid, p)}</p:cBhvr></p:animEffect>`;
const an = (spid, n, a, b, dur = 500) => `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="0" dur="${dur}" fill="hold"/>${T(spid)}<p:attrNameLst><p:attrName>${n}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${a}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${b}"/></p:val></p:tav></p:tavLst></p:anim>`;
const grp = (delay, effs) => `<p:par><p:cTn id="0" fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst><p:childTnLst>${effs}</p:childTnLst></p:cTn></p:par>`;
const click = (subs, auto) => `<p:par><p:cTn id="0" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>${auto ? '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' : ""}</p:stCondLst><p:childTnLst>${subs}</p:childTnLst></p:cTn></p:par>`;
let timing = `<p:timing><p:tnLst><p:par><p:cTn id="0" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="0" dur="indefinite" nodeType="mainSeq"><p:childTnLst>` +
  click(grp(0, eff(2, "entr", 4, "clickEffect", 0, 4, vis(4) + an(4, "ppt_x", "#ppt_x", "#ppt_x") + an(4, "ppt_y", "1+#ppt_h/2", "#ppt_y"))
    + eff(10, "entr", 0, "withEffect", 0, 5, vis(5) + fx(5, null, "fade"))) + grp(500, eff(22, "entr", 4, "afterEffect", 0, 6, vis(6) + fx(6, null, "wipe(up)")))) +
  click(grp(0, eff(10, "entr", 0, "clickEffect", 0, 7, vis(7, 0) + fx(7, 0, "fade"))) ) +
  click(grp(0, eff(10, "entr", 0, "clickEffect", 0, 7, vis(7, 1) + fx(7, 1, "fade")))) +
  click(grp(0, eff(8, "emph", 0, "clickEffect", 0, 4, `<p:animRot by="21600000"><p:cBhvr><p:cTn id="0" dur="1000" fill="hold"/>${T(4)}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>`, 1))) +
  click(grp(0, eff(10, "exit", 0, "clickEffect", 0, 5, fx(5, null, "fade", "out") + vis(5, null, "hidden", 499), 1))) +
  `</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="4" grpId="0" animBg="1"/><p:bldP spid="5" grpId="0" animBg="1"/><p:bldP spid="5" grpId="1" animBg="1"/><p:bldP spid="6" grpId="0" animBg="1"/><p:bldP spid="7" grpId="0" build="p"/></p:bldLst></p:timing>`;
let n = 0; timing = timing.replace(/<p:cTn id="0"/g, () => `<p:cTn id="${++n}"`);
const trFade = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition spd="slow" p14:dur="1200"><p:fade/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`;
const link = `<p:sp><p:nvSpPr><p:cNvPr id="8" name="링크 글"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xf(500000, 5900000, 6000000, 500000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" sz="1800"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>3번 슬라이드로</a:t></a:r><a:r><a:rPr lang="ko-KR" sz="1800"/><a:t> · </a:t></a:r><a:r><a:rPr lang="en-US" sz="1800"><a:hlinkClick r:id="rId3"/></a:rPr><a:t>example.com</a:t></a:r></a:p></p:txBody></p:sp>`;
const s1 = sld(`<p:sp><p:nvSpPr><p:cNvPr id="2" name="제목 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR"/><a:t>애니메이션 시험</a:t></a:r></a:p></p:txBody></p:sp>` +
  box(4, "날아오는 상자", 600000, 1600000, 2400000, 1200000, "4472C4", "날아오기") + box(5, "페이드 원", 3400000, 1600000, 2400000, 1200000, "ED7D31", "페이드", "ellipse") + box(6, "닦아내기 상자", 6200000, 1600000, 2400000, 1200000, "70AD47", "닦아내기") +
  box(7, "문단 상자", 600000, 3200000, 8000000, 2400000, "5B9BD5", ["첫째 문단", "둘째 문단"]) + link, trFade + timing);
zip.file("ppt/slides/slide1.xml", s1);
zip.file("ppt/slides/_rels/slide1.xml.rels", rels([["rId1", ...LAY], ["rId2", RT("slide"), "slide3.xml"], ["rId3", RT("hyperlink"), "https://example.com/", true]]));

// 2) SmartArt 기본 프로세스(항목 3개)
const G = (k) => `{00000000-0000-4000-8000-${String(k).padStart(12, "0")}}`;
const DG = `xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
const items = ["계획", "실행", "점검"];
let pts = `<dgm:pt modelId="${G(1)}" type="doc"><dgm:prSet loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/process1" loCatId="process" qsTypeId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1" qsCatId="simple" csTypeId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2" csCatId="accent1"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></dgm:t></dgm:pt>`;
let cx = "", dsp = "";
const W = 7000000, bw = 1700000, bh = 1000000, gap = (W - bw * 3) / 2;
items.forEach((t, i) => {
  const nd = G(10 + i), par = G(20 + i), sib = G(30 + i), pres = G(40 + i), spres = G(50 + i);
  pts += `<dgm:pt modelId="${nd}"><dgm:prSet phldrT="[텍스트]"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" altLang="en-US"/><a:t>${t}</a:t></a:r></a:p></dgm:t></dgm:pt>`;
  pts += `<dgm:pt modelId="${par}" type="parTrans" cxnId="${G(60 + i)}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></dgm:t></dgm:pt>`;
  pts += `<dgm:pt modelId="${sib}" type="sibTrans" cxnId="${G(60 + i)}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></dgm:t></dgm:pt>`;
  pts += `<dgm:pt modelId="${pres}" type="pres"><dgm:prSet presAssocID="${nd}" presName="node" presStyleLbl="node1" presStyleIdx="${i}" presStyleCnt="3"/><dgm:spPr/></dgm:pt>`;
  if (i < 2) pts += `<dgm:pt modelId="${spres}" type="pres"><dgm:prSet presAssocID="${sib}" presName="sibTrans" presStyleLbl="sibTrans2D1" presStyleIdx="${i}" presStyleCnt="2"/><dgm:spPr/></dgm:pt>`;
  cx += `<dgm:cxn modelId="${G(60 + i)}" srcId="${G(1)}" destId="${nd}" srcOrd="${i}" destOrd="0" parTransId="${par}" sibTransId="${sib}"/><dgm:cxn modelId="${G(70 + i)}" type="presOf" srcId="${nd}" destId="${pres}" srcOrd="0" destOrd="0"/>`;
  const x = i * (bw + gap);
  dsp += `<dsp:sp modelId="${pres}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="${bw}" cy="${bh}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 10000"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></dsp:spPr><dsp:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style><dsp:txBody><a:bodyPr spcFirstLastPara="0" vert="horz" wrap="square" lIns="76200" tIns="76200" rIns="76200" bIns="76200" numCol="1" spcCol="1270" anchor="ctr" anchorCtr="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ko-KR" sz="2400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>${t}</a:t></a:r></a:p></dsp:txBody><dsp:txXfrm><a:off x="${x}" y="0"/><a:ext cx="${bw}" cy="${bh}"/></dsp:txXfrm></dsp:sp>`;
  if (i < 2) dsp += `<dsp:sp modelId="${spres}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="${x + bw + gap * 0.25}" y="${bh / 2 - 200000}"/><a:ext cx="${gap * 0.5}" cy="400000"/></a:xfrm><a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="A9C4EB"/></a:solidFill></dsp:spPr><dsp:style><a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style><dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></dsp:txBody></dsp:sp>`;
});
for (let i = 0; i < 2; i++) cx += `<dgm:cxn modelId="${G(80 + i)}" type="presOf" srcId="${G(30 + i)}" destId="${G(50 + i)}" srcOrd="0" destOrd="0"/>`;
zip.file("ppt/diagrams/data1.xml", `${HEAD}<dgm:dataModel ${DG}><dgm:ptLst>${pts}</dgm:ptLst><dgm:cxnLst>${cx}</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId6" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`);
zip.file("ppt/diagrams/layout1.xml", `${HEAD}<dgm:layoutDef ${DG} uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/process1"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="process" pri="1000"/></dgm:catLst><dgm:layoutNode name="Name0"><dgm:varLst><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst><dgm:alg type="lin"/><dgm:shape xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:blip=""><dgm:adjLst/></dgm:shape><dgm:forEach name="Name1" axis="ch" ptType="node"><dgm:layoutNode name="node"><dgm:alg type="tx"/><dgm:shape type="roundRect" r:blip=""><dgm:adjLst><dgm:adj idx="1" val="0.1"/></dgm:adjLst></dgm:shape><dgm:presOf axis="desOrSelf" ptType="node"/></dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>`);
zip.file("ppt/diagrams/quickStyle1.xml", `${HEAD}<dgm:styleDef ${DG} uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="simple" pri="10100"/></dgm:catLst><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:styleLbl name="node1"><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:sp3d/><dgm:txPr/><dgm:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dgm:style></dgm:styleLbl></dgm:styleDef>`);
zip.file("ppt/diagrams/colors1.xml", `${HEAD}<dgm:colorsDef ${DG} uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="accent1" pri="11200"/></dgm:catLst><dgm:styleLbl name="node1"><dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1"/></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:linClrLst><dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:txFillClrLst><dgm:txEffectClrLst/></dgm:styleLbl></dgm:colorsDef>`);
zip.file("ppt/diagrams/drawing1.xml", `${HEAD}<dsp:drawing xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${dsp}</dsp:spTree></dsp:drawing>`);
override("ppt/diagrams/data1.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml");
override("ppt/diagrams/layout1.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml");
override("ppt/diagrams/quickStyle1.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml");
override("ppt/diagrams/colors1.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml");
override("ppt/diagrams/drawing1.xml", "application/vnd.ms-office.drawingml.diagramDrawing+xml");
const s2 = sld(`<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="SmartArt 프로세스"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1000000" y="2500000"/><a:ext cx="${W}" cy="${bh}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId2" r:lo="rId3" r:qs="rId4" r:cs="rId5"/></a:graphicData></a:graphic></p:graphicFrame>`,
  `<p:transition spd="med"><p:push dir="u"/></p:transition>`);
zip.file("ppt/slides/slide2.xml", s2);
zip.file("ppt/slides/_rels/slide2.xml.rels", rels([["rId1", ...LAY], ["rId2", RT("diagramData"), "../diagrams/data1.xml"], ["rId3", RT("diagramLayout"), "../diagrams/layout1.xml"], ["rId4", RT("diagramQuickStyle"), "../diagrams/quickStyle1.xml"], ["rId5", RT("diagramColors"), "../diagrams/colors1.xml"], ["rId6", "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", "../diagrams/drawing1.xml"]]));

// 3) EMF · WMF · TIFF 그림 + OLE(엑셀) 미리보기 EMF
for (const [e, f] of [["emf", "image1.emf"], ["wmf", "image2.wmf"], ["tif", "image3.tif"]]) zip.file("ppt/media/" + f, fs.readFileSync(path.join(ROOT, "test/samples/pptx-pic." + e)));
deflt("emf", "image/x-emf"); deflt("wmf", "image/x-wmf"); deflt("tif", "image/tiff"); deflt("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
const gen = await JSZip.loadAsync(fs.readFileSync(path.join(ROOT, "test/samples/pptx-gen.pptx")));
zip.file("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", await gen.file("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx").async("uint8array"));
const pic = (id, name, rid, x, y, w, h) => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xf(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
const ole = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="OLE 엑셀"/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="5000000" y="3600000"/><a:ext cx="3000000" cy="2250000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Worksheet" r:id="rId5" imgW="400" imgH="300" progId="Excel.Sheet.12"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xf(5000000, 3600000, 3000000, 2250000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`;
zip.file("ppt/slides/slide3.xml", sld(pic(4, "EMF 그림", "rId2", 500000, 500000, 3000000, 2250000) + pic(5, "WMF 그림", "rId3", 4200000, 500000, 3000000, 2250000) + pic(6, "TIFF 그림", "rId4", 500000, 3600000, 3000000, 1875000) + ole));
zip.file("ppt/slides/_rels/slide3.xml.rels", rels([["rId1", ...LAY], ["rId2", RT("image"), "../media/image1.emf"], ["rId3", RT("image"), "../media/image2.wmf"], ["rId4", RT("image"), "../media/image3.tif"], ["rId5", RT("package"), "../embeddings/Microsoft_Excel_Worksheet1.xlsx"]]));

// 4) 자동 넘김(밀어내기 · 2초)
zip.file("ppt/slides/slide4.xml", sld(box(4, "마지막", 2000000, 2500000, 5000000, 1500000, "C00000", "마지막 슬라이드"), `<p:transition spd="fast" advTm="2000"><p:wipe dir="r"/></p:transition>`));
zip.file("ppt/slides/_rels/slide4.xml.rels", rels([["rId1", ...LAY]]));

// presentation.xml 슬라이드 목록 · Content_Types
for (let i = 2; i <= 4; i++) override(`ppt/slides/slide${i}.xml`, SLIDE_CT);
let pres = await zip.file("ppt/presentation.xml").async("string"), prels = await zip.file("ppt/_rels/presentation.xml.rels").async("string");
const s1rid = /<p:sldId [^>]*r:id="(rId\d+)"/.exec(pres)[1];
let mx = Math.max(...[...prels.matchAll(/Id="rId(\d+)"/g)].map((m) => +m[1]));
let ids = `<p:sldId id="256" r:id="${s1rid}"/>`;
for (let i = 2; i <= 4; i++) { mx++; prels = prels.replace("</Relationships>", `<Relationship Id="rId${mx}" Type="${RT("slide")}" Target="slides/slide${i}.xml"/></Relationships>`); ids += `<p:sldId id="${255 + i}" r:id="rId${mx}"/>`; }
pres = pres.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${ids}</p:sldIdLst>`);
zip.file("ppt/presentation.xml", pres); zip.file("ppt/_rels/presentation.xml.rels", prels); zip.file("[Content_Types].xml", ct);
const out = path.join(ROOT, "test/samples/pptx-features.pptx");
fs.writeFileSync(out, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
console.log("만듦", out);
