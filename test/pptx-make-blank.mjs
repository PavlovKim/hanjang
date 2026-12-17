// 빈 16:9 파워포인트 서식 만들기 → ext/media/templates/blank.pptx
//   node test/pptx-make-blank.mjs
// 제목 슬라이드 1장 · 레이아웃 4개(제목 슬라이드 / 제목 및 내용 / 제목만 / 빈 화면) · 노트 마스터 포함
import fs from "node:fs"; import path from "node:path"; import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"', R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', PN = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const NSALL = `${A} ${R} ${PN}`;
const D = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const RT = (t) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + t;
const rels = (list) => D + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, t, tg]) => `<Relationship Id="${id}" Type="${RT(t)}" Target="${tg}"/>`).join("")}</Relationships>`;
const CX = 12192000, CY = 6858000;
const grp = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
const xf = (x, y, w, h) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
const ph = (id, name, phAttr, spPr, body = "", txt = "") => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${phAttr}/></p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr><p:txBody><a:bodyPr${body}/><a:lstStyle/><a:p>${txt}<a:endParaRPr lang="ko-KR" altLang="en-US"/></a:p></p:txBody></p:sp>`;
const font = (lat) => `<a:latin typeface="${lat}"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hang" typeface="맑은 고딕"/><a:font script="Jpan" typeface="游ゴシック"/><a:font script="Hans" typeface="等线"/>`;
const theme = D + `<a:theme ${A} name="Office 테마"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>` +
  `<a:fontScheme name="Office"><a:majorFont>${font("맑은 고딕")}</a:majorFont><a:minorFont>${font("맑은 고딕")}</a:minorFont></a:fontScheme>` +
  `<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="67000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="81000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:shade val="94000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="78000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:fillStyleLst>` +
  `<a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln></a:lnStyleLst>` +
  `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>` +
  `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
const lvl = (n, sz, extra = "") => `<a:lvl${n}pPr marL="${n === 1 ? 228600 : 228600 + (n - 1) * 457200}" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${n === 1 ? 1000 : 500}"/></a:spcBef><a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/><a:buChar char="•"/><a:defRPr sz="${sz}" kern="1200">${extra}<a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${n}pPr>`;
const plain = (n) => `<a:lvl${n}pPr marL="${(n - 1) * 457200}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${n}pPr>`;
const sizes = [2800, 2400, 2000, 1800, 1800, 1800, 1800, 1800, 1800];
const master = D + `<p:sldMaster ${NSALL}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${grp}` +
  ph(2, "제목 개체 틀 1", 'type="title"', xf(838200, 365125, 10515600, 1325563) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', ' vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"') +
  ph(3, "텍스트 개체 틀 2", 'type="body" idx="1"', xf(838200, 1825625, 10515600, 4351338) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', ' vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"') +
  ph(4, "날짜 개체 틀 3", 'type="dt" sz="half" idx="2"', xf(838200, 6356350, 2743200, 365125) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', ' anchor="ctr"') +
  ph(5, "바닥글 개체 틀 4", 'type="ftr" sz="quarter" idx="3"', xf(4038600, 6356350, 4114800, 365125) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', ' anchor="ctr"') +
  ph(6, "슬라이드 번호 개체 틀 5", 'type="sldNum" sz="quarter" idx="4"', xf(8610600, 6356350, 2743200, 365125) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', ' anchor="ctr"') +
  `</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
  `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/><p:sldLayoutId id="2147483651" r:id="rId3"/><p:sldLayoutId id="2147483652" r:id="rId4"/></p:sldLayoutIdLst>` +
  `<p:txStyles><p:titleStyle><a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr></p:titleStyle>` +
  `<p:bodyStyle>${sizes.map((s, i) => lvl(i + 1, s)).join("")}</p:bodyStyle><p:otherStyle><a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map(plain).join("")}</p:otherStyle></p:txStyles></p:sldMaster>`;
const layout = (type, name, body) => D + `<p:sldLayout ${NSALL} type="${type}" preserve="1"><p:cSld name="${name}"><p:spTree>${grp}${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
const L1 = layout("title", "제목 슬라이드",
  ph(2, "제목 1", 'type="ctrTitle"', xf(1524000, 1122363, 9144000, 2387600), ' anchor="b"') .replace("<a:lstStyle/>", '<a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="6000"/></a:lvl1pPr></a:lstStyle>') +
  ph(3, "부제목 2", 'type="subTitle" idx="1"', xf(1524000, 3602038, 9144000, 1655762)).replace("<a:lstStyle/>", '<a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/><a:defRPr sz="2400"/></a:lvl1pPr></a:lstStyle>'));
const L2 = layout("obj", "제목 및 내용", ph(2, "제목 1", 'type="title"', "") + ph(3, "내용 개체 틀 2", 'idx="1"', ""));
const L3 = layout("titleOnly", "제목만", ph(2, "제목 1", 'type="title"', ""));
const L4 = layout("blank", "빈 화면", "");
const run = (t) => `<a:r><a:rPr lang="ko-KR" altLang="en-US" dirty="0"/><a:t>${t}</a:t></a:r>`;
const slide1 = D + `<p:sld ${NSALL}><p:cSld><p:spTree>${grp}` +
  ph(2, "제목 1", 'type="ctrTitle"', "", "", "") + ph(3, "부제목 2", 'type="subTitle" idx="1"', "", "", "") +
  `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
void run;
const notesMaster = D + `<p:notesMaster ${NSALL}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${grp}` +
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="슬라이드 이미지 개체 틀 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr>${xf(685800, 1143000, 5486400, 3086100)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp>` +
  ph(3, "슬라이드 노트 개체 틀 2", 'type="body" sz="quarter" idx="3"', xf(685800, 4400550, 5486400, 3600450) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>') +
  `</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `<a:lvl${n}pPr marL="${(n - 1) * 457200}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${n}pPr>`).join("")}</p:notesStyle></p:notesMaster>`;
const pres = D + `<p:presentation ${NSALL} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId6"/></p:notesMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="${CX}" cy="${CY}"/><p:notesSz cx="6858000" cy="9144000"/>` +
  `<p:defaultTextStyle><a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map(plain).join("")}</p:defaultTextStyle></p:presentation>`;
const OV = (p, t) => `<Override PartName="/${p}" ContentType="application/vnd.openxmlformats-officedocument.${t}"/>`;
const ct = D + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>` +
  OV("ppt/presentation.xml", "presentationml.presentation.main+xml") + OV("ppt/slideMasters/slideMaster1.xml", "presentationml.slideMaster+xml") +
  [1, 2, 3, 4].map((i) => OV(`ppt/slideLayouts/slideLayout${i}.xml`, "presentationml.slideLayout+xml")).join("") +
  OV("ppt/slides/slide1.xml", "presentationml.slide+xml") + OV("ppt/notesMasters/notesMaster1.xml", "presentationml.notesMaster+xml") +
  OV("ppt/theme/theme1.xml", "theme+xml") + OV("ppt/theme/theme2.xml", "theme+xml") + OV("ppt/presProps.xml", "presentationml.presProps+xml") + OV("ppt/viewProps.xml", "presentationml.viewProps+xml") + OV("ppt/tableStyles.xml", "presentationml.tableStyles+xml") +
  `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` + OV("docProps/app.xml", "extended-properties+xml") + `</Types>`;
const z = new JSZip();
z.file("[Content_Types].xml", ct);
z.file("_rels/.rels", rels([["rId1", "officeDocument", "ppt/presentation.xml"], ["rId2", "extended-properties", "docProps/app.xml"]]).replace("</Relationships>", '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'));
z.file("docProps/app.xml", D + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Hanjang</Application><Slides>1</Slides></Properties>`);
z.file("docProps/core.xml", D + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>프레젠테이션</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created></cp:coreProperties>`);
z.file("ppt/presentation.xml", pres);
z.file("ppt/_rels/presentation.xml.rels", rels([["rId1", "slideMaster", "slideMasters/slideMaster1.xml"], ["rId2", "slide", "slides/slide1.xml"], ["rId3", "presProps", "presProps.xml"], ["rId4", "viewProps", "viewProps.xml"], ["rId5", "theme", "theme/theme1.xml"], ["rId6", "notesMaster", "notesMasters/notesMaster1.xml"], ["rId7", "tableStyles", "tableStyles.xml"]]));
z.file("ppt/presProps.xml", D + `<p:presentationPr ${NSALL}/>`);
z.file("ppt/viewProps.xml", D + `<p:viewPr ${NSALL}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`);
z.file("ppt/tableStyles.xml", D + `<a:tblStyleLst ${A} def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`);
z.file("ppt/theme/theme1.xml", theme); z.file("ppt/theme/theme2.xml", theme);
z.file("ppt/slideMasters/slideMaster1.xml", master);
z.file("ppt/slideMasters/_rels/slideMaster1.xml.rels", rels([["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"], ["rId2", "slideLayout", "../slideLayouts/slideLayout2.xml"], ["rId3", "slideLayout", "../slideLayouts/slideLayout3.xml"], ["rId4", "slideLayout", "../slideLayouts/slideLayout4.xml"], ["rId5", "theme", "../theme/theme1.xml"]]));
[L1, L2, L3, L4].forEach((l, i) => { z.file(`ppt/slideLayouts/slideLayout${i + 1}.xml`, l); z.file(`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`, rels([["rId1", "slideMaster", "../slideMasters/slideMaster1.xml"]])); });
z.file("ppt/slides/slide1.xml", slide1);
z.file("ppt/slides/_rels/slide1.xml.rels", rels([["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"]]));
z.file("ppt/notesMasters/notesMaster1.xml", notesMaster);
z.file("ppt/notesMasters/_rels/notesMaster1.xml.rels", rels([["rId1", "theme", "../theme/theme2.xml"]]));
const out = path.join(ROOT, "ext/media/templates/blank.pptx");
fs.mkdirSync(path.dirname(out), { recursive: true });
fs.writeFileSync(out, await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
console.log("만듦", out);
