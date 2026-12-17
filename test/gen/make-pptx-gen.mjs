// 일반 덱(차트 · 표 · 도형 · 글머리) 만들기 — node test/gen/make-pptx-gen.mjs → test/samples/pptx-gen.pptx
// 4장: 제목 / 글머리·번호·그림 / 기본 도형 모음 / 표(합친 칸) + 막대 차트(내장 엑셀, 둥근 모서리 · 레이블 숫자 서식 · 계열 색)
// 그림은 make-pptx-media.mjs 의 pptx-img.png 를 쓴다(없으면 먼저 만든다).
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { deckFromBlank, writeZip, makeXlsx, run, para, sp, pic, ph, table, chartFrame, RT, HEAD, SAM, ROOT, esc } from "./pptx-lib.mjs";
if (!fs.existsSync(path.join(SAM, "pptx-img.png"))) execFileSync("node", [path.join(ROOT, "test/gen/make-pptx-media.mjs")], { stdio: "inherit" });

const s1 = ph(2, "제목 1", 'type="ctrTitle"', [para(run("한장 견본 발표"))]) + ph(3, "부제목 2", 'type="subTitle" idx="1"', [para(run("Sample deck — 한글과 English 를 섞은 시험 덱"))]);
const s2 = ph(2, "제목 1", 'type="title"', [para(run("글머리 기호와 번호"))]) +
  ph(3, "내용 개체 틀 2", 'idx="1"', [
    para(run("첫째 항목 — 굵게 쓴 글머리", { b: true })), para(run("둘째 항목 — 기울임", { i: true })), para(run("들여쓴 하위 항목"), { lvl: 1 }),
    `<a:p><a:pPr marL="457200" indent="-457200"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>${run("번호 하나")}</a:p>`,
    `<a:p><a:pPr marL="457200" indent="-457200"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>${run("번호 둘 — 밑줄", { u: true })}</a:p>`,
    para(run("가운데 정렬 문단 · Centered"), { algn: "ctr", noBu: true }),
  ], `<a:xfrm><a:off x="838200" y="1825625"/><a:ext cx="6400000" cy="4351338"/></a:xfrm>`) +
  pic(4, "풍경 그림", "rId2", 7600000, 2000000, 3840000, 2880000, "언덕과 해를 그린 그림");
const SH = [["rect", "사각형", "4472C4"], ["roundRect", "둥근 사각형", "ED7D31"], ["ellipse", "타원", "A5A5A5"], ["triangle", "삼각형", "FFC000"], ["rtTriangle", "직각 삼각형", "5B9BD5"], ["diamond", "마름모", "70AD47"],
  ["parallelogram", "평행사변형", "264478"], ["trapezoid", "사다리꼴", "9E480E"], ["pentagon", "오각형", "636363"], ["hexagon", "육각형", "997300"], ["octagon", "팔각형", "255E91"], ["star5", "별", "43682B"],
  ["rightArrow", "→", "4472C4"], ["leftArrow", "←", "ED7D31"], ["upArrow", "↑", "A5A5A5"], ["downArrow", "↓", "FFC000"], ["chevron", "갈매기", "5B9BD5"], ["homePlate", "홈 플레이트", "70AD47"], ["heart", "하트", "C00000"], ["cloud", "구름", "7F7F7F"]];
const s3 = ph(2, "제목 1", 'type="title"', [para(run("기본 도형"))]) + SH.map(([prst, label, fill], i) => sp(10 + i, label, 700000 + (i % 5) * 2200000, 1500000 + Math.floor(i / 5) * 1250000, 1900000, 1000000, { prst, fill, anchor: "ctr", paras: [para(run(label, { sz: 1400, color: "FFFFFF" }), { algn: "ctr" })] })).join("");
const s4 = ph(2, "제목 1", 'type="title"', [para(run("표와 차트"))]) +
  table(4, "표 1", 700000, 1700000, [1500000, 1300000, 1700000], 450000, [
    ["이름", "값", "비고"], ["사과", "10", "빨강"], ["포도", "20", "보라"], [{ t: "합친 칸", gridSpan: 2 }, { hMerge: true }, "끝"],
  ]) + chartFrame(5, "차트 1", "rId2", 6000000, 1600000, 5400000, 4200000);
// 차트: 막대(세로) · 계열 하나 · 항목 셋 — 둥근 모서리 · 데이터 레이블 #,##0 · 계열 색 C0504D
const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const cats = ["1분기", "2분기", "3분기"], vals = [3, 5, 4];
const txPr = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr>`;
const dl = `<c:dLbls><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`;
const ax = (tag, id, cross, pos, extra) => `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${extra}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="888888"/></a:solidFill></a:ln></c:spPr>${txPr}<c:crossAx val="${cross}"/><c:crosses val="autoZero"/>${tag === "catAx" ? '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>' : '<c:crossBetween val="between"/>'}</c:${tag}>`;
const chart = `${HEAD}<c:chartSpace ${C}><c:date1904 val="0"/><c:lang val="ko-KR"/><c:roundedCorners val="1"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>` +
  `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>판매량</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:srgbClr val="C0504D"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>${dl}` +
  `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/>${cats.map((c, i) => `<c:pt idx="${i}"><c:v>${c}</c:v></c:pt>`).join("")}</c:strCache></c:strRef></c:cat>` +
  `<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numCache></c:numRef></c:val></c:ser>` +
  `<c:gapWidth val="150"/><c:axId val="111111"/><c:axId val="222222"/></c:barChart>${ax("catAx", 111111, 222222, "b", "")}${ax("valAx", 222222, 111111, "l", '<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>')}</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
  `<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`;
const xlsx = await makeXlsx([["", "판매량"], ...cats.map((c, i) => [c, vals[i]])]);

const zip = await deckFromBlank({
  slides: [
    { layout: 1, body: s1, notes: "첫 장 — 발표 제목과 부제목." },
    { layout: 2, body: s2, rels: [["rId2", RT("image"), "../media/image1.png"]], notes: "글머리 · 번호 · 그림이 함께 있는 장." },
    { layout: 3, body: s3, notes: "기본 도형 스무 가지." },
    { layout: 3, body: s4, rels: [["rId2", RT("chart"), "../charts/chart1.xml"]], notes: "표와 차트 — 차트 값은 내장 엑셀과 같다." },
  ],
  files: {
    "ppt/media/image1.png": fs.readFileSync(path.join(SAM, "pptx-img.png")),
    "ppt/charts/chart1.xml": chart,
    "ppt/charts/_rels/chart1.xml.rels": `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT("package")}" Target="../embeddings/Microsoft_Excel_Worksheet1.xlsx"/></Relationships>`,
    "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx": xlsx,
  },
  defaults: { png: "image/png", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
  overrides: { "ppt/charts/chart1.xml": "application/vnd.openxmlformats-officedocument.drawingml.chart+xml" },
});
void esc;
await writeZip(zip, "pptx-gen.pptx");
