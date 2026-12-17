// OpenDocument 발표(.odp) 견본 만들기 — node test/gen/make-odp-samples.mjs
//   test/samples/t.odp            : t.pptx 를 LibreOffice 로 odp 로 바꾼 것(「pptx 에서 온 odp」 꼴, draw:type="ooxml-*")
//   test/samples/odp-features.odp : 손으로 짠 평면 XML(.fodp)을 LibreOffice 로 odp 로 바꾼 것(Impress 본래 꼴)
//     마스터 둘(그라데이션 배경·장식 도형·바닥글/쪽 번호 틀) · 제목/부제/목록 자리표시자 · 글머리·번호 · 글자 서식 · 하이퍼링크
//     도형(회전·뒤집기·그라데이션·빗금·투명·그림자) · 선·화살표·연결선·꺾은선·곡선 · 그림(자르기·뒤집기) · 표(칸 합치기·칸 색·테두리)
//     묶음 · 차트(막대) · 슬라이드 전환 · 숨긴 슬라이드 · 슬라이드 배경 · 발표자 노트
// (꺾은선·다각형은 draw:path 로 넣지만 LibreOffice 가 draw:polyline·draw:polygon(draw:points)으로 바꿔 쓴다)
// LibreOffice 는 시험 도구로만 쓴다(혼자 쓰는 프로필). 내용은 모두 지어낸 것.
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import { execFileSync } from "node:child_process"; import { fileURLToPath } from "node:url";
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, "../.."), SAM = path.join(ROOT, "test/samples");
const PROFILE = "file:///tmp/claude-1000/lo-odp";
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "odpgen-"));
const soffice = (src, fmt = "odp") => execFileSync("soffice", [`-env:UserInstallation=${PROFILE}`, "--headless", "--convert-to", fmt, "--outdir", tmp, src], { stdio: "ignore", timeout: 180000 });

// 1) t.pptx → t.odp
soffice(path.join(SAM, "t.pptx"));
fs.copyFileSync(path.join(tmp, "t.odp"), path.join(SAM, "t.odp"));

// 2) 손으로 짠 견본
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const img = fs.readFileSync(path.join(SAM, "pptx-img.png")).toString("base64");
const NS = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:smil="urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0" xmlns:anim="urn:oasis:names:tc:opendocument:xmlns:animation:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"`;
const KR = `style:font-name-asian="Noto Sans CJK KR" style:font-family-asian="'Noto Sans CJK KR'"`;
const tp = (a) => `<style:text-properties ${a}/>`;
const bulletLevels = (chars) => chars.map((c, i) => `<text:list-level-style-bullet text:level="${i + 1}" text:bullet-char="${c}"><style:list-level-properties text:space-before="${(i * 1.2).toFixed(1)}cm" text:min-label-width="0.8cm"/><style:text-properties fo:font-family="Liberation Sans" style:use-window-font-color="true" fo:font-size="${i ? 75 : 90}%"/></text:list-level-style-bullet>`).join("");
const presStyles = (m, titleColor, titleSize, bg) => `
<style:style style:name="${m}-background" style:family="presentation"><style:graphic-properties draw:stroke="none" ${bg}/></style:style>
<style:style style:name="${m}-backgroundobjects" style:family="presentation"><style:graphic-properties draw:shadow="hidden"/></style:style>
<style:style style:name="${m}-notes" style:family="presentation"><style:graphic-properties draw:fill="none" draw:stroke="none"/>${tp(`fo:font-size="14pt" fo:font-family="Liberation Sans" ${KR}`)}</style:style>
<style:style style:name="${m}-title" style:family="presentation"><style:graphic-properties draw:stroke="none" draw:fill="none" draw:textarea-vertical-align="middle"/><style:paragraph-properties fo:text-align="center"/>${tp(`fo:font-size="${titleSize}pt" fo:color="${titleColor}" fo:font-weight="bold" fo:font-family="Liberation Sans" ${KR} style:font-weight-asian="bold"`)}</style:style>
<style:style style:name="${m}-subtitle" style:family="presentation"><style:graphic-properties draw:stroke="none" draw:fill="none" draw:textarea-vertical-align="middle"/><style:paragraph-properties fo:text-align="center"/>${tp(`fo:font-size="20pt" fo:color="#555555" fo:font-family="Liberation Sans" ${KR}`)}</style:style>
<style:style style:name="${m}-outline1" style:family="presentation"><style:graphic-properties draw:stroke="none" draw:fill="none"><text:list-style style:name="${m}-outline1">${bulletLevels(["●", "–", "▪"])}</text:list-style></style:graphic-properties><style:paragraph-properties fo:margin-top="0.3cm"/>${tp(`fo:font-size="24pt" fo:color="#222222" fo:font-family="Liberation Sans" ${KR}`)}</style:style>
<style:style style:name="${m}-outline2" style:family="presentation" style:parent-style-name="${m}-outline1"><style:paragraph-properties fo:margin-top="0.2cm"/>${tp(`fo:font-size="20pt"`)}</style:style>
<style:style style:name="${m}-outline3" style:family="presentation" style:parent-style-name="${m}-outline2">${tp(`fo:font-size="18pt" fo:font-style="italic"`)}</style:style>`;
// 마스터 틀
const W = 28, H = 15.75;
const masterFrames = (m, deco) => `
${deco}
<draw:frame presentation:style-name="${m}-title" draw:layer="backgroundobjects" svg:x="1.4cm" svg:y="0.6cm" svg:width="25.2cm" svg:height="2.6cm" presentation:class="title" presentation:placeholder="true"><draw:text-box/></draw:frame>
<draw:frame presentation:style-name="${m}-outline1" draw:layer="backgroundobjects" svg:x="1.4cm" svg:y="3.6cm" svg:width="25.2cm" svg:height="10cm" presentation:class="outline" presentation:placeholder="true"><draw:text-box/></draw:frame>
<draw:frame draw:style-name="Mgr1" draw:text-style-name="MP1" draw:layer="backgroundobjects" svg:x="9.5cm" svg:y="14.4cm" svg:width="9cm" svg:height="1cm" presentation:class="footer"><draw:text-box><text:p text:style-name="MP1"><presentation:footer/></text:p></draw:text-box></draw:frame>
<draw:frame draw:style-name="Mgr1" draw:text-style-name="MP2" draw:layer="backgroundobjects" svg:x="20.5cm" svg:y="14.4cm" svg:width="6cm" svg:height="1cm" presentation:class="page-number"><draw:text-box><text:p text:style-name="MP2"><text:page-number>&lt;number&gt;</text:page-number></text:p></draw:text-box></draw:frame>
<presentation:notes style:page-layout-name="PM2"><draw:page-thumbnail presentation:style-name="${m}-title" draw:layer="backgroundobjects" svg:x="2cm" svg:y="2cm" svg:width="17cm" svg:height="9.56cm" presentation:class="page"/><draw:frame presentation:style-name="${m}-notes" draw:layer="backgroundobjects" svg:x="2cm" svg:y="13cm" svg:width="17cm" svg:height="12cm" presentation:class="notes" presentation:placeholder="true"><draw:text-box/></draw:frame></presentation:notes>`;

const enh = (type, extra = "") => `<draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="${type}" ${extra}/>`;
const cs = (name, gr, x, y, w, h, type, text = "", extra = {}) => `<draw:custom-shape draw:name="${esc(name)}" draw:style-name="${gr}" draw:text-style-name="PC" draw:layer="layout" ${extra.transform ? `draw:transform="${extra.transform}"` : `svg:x="${x}cm" svg:y="${y}cm"`} svg:width="${w}cm" svg:height="${h}cm"${extra.id ? ` draw:id="${extra.id}" xml:id="${extra.id}"` : ""}>${text ? `<text:p text:style-name="PC">${text}</text:p>` : ""}${enh(type, extra.geo || "")}</draw:custom-shape>`;
const notes = (t) => `<presentation:notes draw:style-name="dpn"><draw:page-thumbnail draw:layer="layout" svg:x="2cm" svg:y="2cm" svg:width="17cm" svg:height="9.56cm" presentation:class="page"/><draw:frame presentation:style-name="Default-notes" draw:layer="layout" svg:x="2cm" svg:y="13cm" svg:width="17cm" svg:height="12cm" presentation:class="notes"><draw:text-box>${t.map((s) => `<text:p>${esc(s)}</text:p>`).join("")}</draw:text-box></draw:frame></presentation:notes>`;
const title = (t, m = "Default") => `<draw:frame presentation:style-name="pr-${m}-title" draw:layer="layout" svg:x="1.4cm" svg:y="0.6cm" svg:width="25.2cm" svg:height="2.6cm" presentation:class="title"><draw:text-box><text:p>${t}</text:p></draw:text-box></draw:frame>`;
const cell = (st, t, o = "") => `<table:table-cell table:style-name="${st}"${o}><text:p>${esc(t)}</text:p></table:table-cell>`;
const chart = `<office:document office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.chart">
<office:automatic-styles>
<style:style style:name="ch1" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill="solid" draw:fill-color="#ffffff"/></style:style>
<style:style style:name="chs1" style:family="chart"><style:graphic-properties draw:fill="solid" draw:fill-color="#2f6b4f" draw:stroke="none"/></style:style>
<style:style style:name="chs2" style:family="chart"><style:graphic-properties draw:fill="solid" draw:fill-color="#e0a100" draw:stroke="none"/></style:style>
<style:style style:name="chpa" style:family="chart"><style:chart-properties chart:vertical="false"/></style:style>
</office:automatic-styles>
<office:body><office:chart><chart:chart svg:width="12cm" svg:height="8cm" chart:class="chart:bar" chart:style-name="ch1">
<chart:title><text:p>달마다 빌린 책(예상)</text:p></chart:title>
<chart:legend chart:legend-position="bottom"/>
<chart:plot-area chart:style-name="chpa" chart:data-source-has-labels="both" table:cell-range-address="local-table.$A$1:.$C$5">
<chart:axis chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="local-table.$A$2:.$A$5"/></chart:axis>
<chart:axis chart:dimension="y" chart:name="primary-y"><chart:grid chart:class="major"/></chart:axis>
<chart:series chart:style-name="chs1" chart:values-cell-range-address="local-table.$B$2:.$B$5" chart:label-cell-address="local-table.$B$1" chart:class="chart:bar"/>
<chart:series chart:style-name="chs2" chart:values-cell-range-address="local-table.$C$2:.$C$5" chart:label-cell-address="local-table.$C$1" chart:class="chart:bar"/>
</chart:plot-area>
<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated="2"/></table:table-columns>
<table:table-header-rows><table:table-row><table:table-cell><text:p/></table:table-cell><table:table-cell office:value-type="string"><text:p>어린이</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>어른</text:p></table:table-cell></table:table-row></table:table-header-rows>
<table:table-rows>${[["1월", 12, 8], ["2월", 18, 11], ["3월", 25, 14], ["4월", 31, 20]].map(([a, b, c]) => `<table:table-row><table:table-cell office:value-type="string"><text:p>${a}</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="${b}"><text:p>${b}</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="${c}"><text:p>${c}</text:p></table:table-cell></table:table-row>`).join("")}</table:table-rows></table:table>
</chart:chart></office:chart></office:body></office:document>`;

const fodp = `<?xml version="1.0" encoding="UTF-8"?>
<office:document ${NS} office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.presentation">
<office:meta><dc:title>한장 견본 — odp 기능</dc:title></office:meta>
<office:font-face-decls><style:font-face style:name="Liberation Sans" svg:font-family="'Liberation Sans'"/><style:font-face style:name="Noto Sans CJK KR" svg:font-family="'Noto Sans CJK KR'"/></office:font-face-decls>
<office:styles>
<draw:gradient draw:name="숲" draw:style="linear" draw:start-color="#f4f1ea" draw:end-color="#cfe3d6" draw:start-intensity="100%" draw:end-intensity="100%" draw:angle="0deg" draw:border="0%"/>
<draw:gradient draw:name="해" draw:style="radial" draw:cx="50%" draw:cy="50%" draw:start-color="#c46a00" draw:end-color="#ffe08a" draw:start-intensity="100%" draw:end-intensity="100%" draw:angle="0deg" draw:border="0%"/>
<draw:gradient draw:name="노을" draw:style="linear" draw:start-color="#8e24aa" draw:end-color="#fb8c00" draw:start-intensity="100%" draw:end-intensity="100%" draw:angle="90deg" draw:border="0%"/>
<draw:hatch draw:name="빗금" draw:style="single" draw:color="#2f6b4f" draw:distance="0.2cm" draw:rotation="450"/>
<draw:marker draw:name="Arrow" svg:viewBox="0 0 20 30" svg:d="M10 0l-10 30h20z"/>
<draw:marker draw:name="Circle" svg:viewBox="0 0 1131 1131" svg:d="M462 1118l-102-29-102-51-93-72-72-93-51-102-29-102-13-105 13-102 29-106 51-102 72-89 93-72 102-50 102-34 106-9 101 9 106 34 98 50 93 72 72 89 51 102 29 106 13 102-13 105-29 102-51 102-72 93-93 72-98 51-106 29-101 13z"/>
<draw:stroke-dash draw:name="점선" draw:style="rect" draw:dots1="1" draw:dots1-length="0.3cm" draw:distance="0.15cm"/>
<draw:fill-image draw:name="그림무늬"><office:binary-data>${img}</office:binary-data></draw:fill-image>
<style:default-style style:family="graphic"><style:graphic-properties svg:stroke-color="#3465a4" draw:fill-color="#729fcf"/>${tp(`fo:font-size="18pt" style:font-name="Liberation Sans" style:font-name-asian="Noto Sans CJK KR"`)}</style:default-style>
<style:style style:name="standard" style:family="graphic"><style:graphic-properties draw:auto-grow-height="false" draw:stroke="solid" svg:stroke-width="0cm" svg:stroke-color="#3465a4" draw:fill="solid" draw:fill-color="#729fcf" fo:padding-top="0.125cm" fo:padding-bottom="0.125cm" fo:padding-left="0.25cm" fo:padding-right="0.25cm"/>${tp(`fo:font-size="18pt" fo:font-family="Liberation Sans" ${KR}`)}</style:style>
${presStyles("Default", "#2f6b4f", 36, 'draw:fill="gradient" draw:fill-gradient-name="숲"')}
${presStyles("Accent", "#ffffff", 32, 'draw:fill="solid" draw:fill-color="#1e2a38"')}
</office:styles>
<office:automatic-styles>
<style:page-layout style:name="PM1"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" fo:page-width="${W}cm" fo:page-height="${H}cm" style:print-orientation="landscape"/></style:page-layout>
<style:page-layout style:name="PM2"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm"/></style:page-layout>
<style:style style:name="Mdp1" style:family="drawing-page"><style:drawing-page-properties draw:fill="gradient" draw:fill-gradient-name="숲"/></style:style>
<style:style style:name="Mdp2" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#1e2a38"/></style:style>
<style:style style:name="Mgr1" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="none" draw:fill="none" draw:textarea-vertical-align="middle"/></style:style>
<style:style style:name="Mgr2" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="none" draw:fill="solid" draw:fill-color="#2f6b4f"/></style:style>
<style:style style:name="Mgr3" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="none" draw:fill="solid" draw:fill-color="#4fc3f7"/></style:style>
<style:style style:name="MP1" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/>${tp(`fo:font-size="12pt" fo:color="#777777"`)}</style:style>
<style:style style:name="MP2" style:family="paragraph"><style:paragraph-properties fo:text-align="end"/>${tp(`fo:font-size="12pt" fo:color="#777777"`)}</style:style>
<style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties presentation:background-visible="true" presentation:background-objects-visible="true" presentation:display-footer="false" presentation:display-page-number="false" presentation:transition-type="automatic" presentation:duration="PT00H00M08S" smil:type="fade" smil:subtype="crossfade" presentation:transition-speed="medium"/></style:style>
<style:style style:name="dp2" style:family="drawing-page"><style:drawing-page-properties presentation:background-visible="true" presentation:background-objects-visible="true" presentation:display-footer="true" presentation:display-page-number="true" smil:type="pushWipe" smil:subtype="fromLeft" presentation:transition-speed="fast"/></style:style>
<style:style style:name="dp3" style:family="drawing-page"><style:drawing-page-properties presentation:background-visible="true" presentation:background-objects-visible="true" presentation:display-footer="true" presentation:display-page-number="true" smil:type="barWipe" smil:subtype="leftToRight"/></style:style>
<style:style style:name="dp4" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#fff8e7" presentation:visibility="hidden" presentation:background-objects-visible="false" presentation:display-footer="false" presentation:display-page-number="false"/></style:style>
<style:style style:name="dpn" style:family="drawing-page"/>
<style:style style:name="pr-Default-title" style:family="presentation" style:parent-style-name="Default-title"/>
<style:style style:name="pr-Accent-title" style:family="presentation" style:parent-style-name="Accent-title"/>
<style:style style:name="pr-sub" style:family="presentation" style:parent-style-name="Default-subtitle"/>
<style:style style:name="pr-out" style:family="presentation" style:parent-style-name="Default-outline1"><style:graphic-properties draw:fill="solid" draw:fill-color="#ffffff" draw:opacity="70%"/></style:style>
<style:style style:name="grT" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="none" draw:fill="none" draw:textarea-vertical-align="top" draw:auto-grow-height="true"/></style:style>
<style:style style:name="gr1" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:fill="solid" draw:fill-color="#2f6b4f" draw:stroke="none" draw:textarea-vertical-align="middle" draw:shadow="visible" draw:shadow-offset-x="0.2cm" draw:shadow-offset-y="0.2cm" draw:shadow-color="#000000" draw:shadow-opacity="40%"/></style:style>
<style:style style:name="gr2" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:fill="gradient" draw:fill-gradient-name="해" draw:stroke="solid" svg:stroke-color="#c46a00" svg:stroke-width="0.08cm" draw:textarea-vertical-align="middle"/></style:style>
<style:style style:name="gr3" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:fill="gradient" draw:fill-gradient-name="노을" draw:stroke="none" draw:textarea-vertical-align="middle"/></style:style>
<style:style style:name="gr4" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:fill="hatch" draw:fill-hatch-name="빗금" draw:fill-hatch-solid="true" draw:fill-color="#ffffff" draw:stroke="solid" svg:stroke-color="#2f6b4f"/></style:style>
<style:style style:name="gr5" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:fill="solid" draw:fill-color="#e53935" draw:opacity="50%" draw:stroke="none"/></style:style>
<style:style style:name="gr6" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:fill="solid" draw:fill-color="#fdd835" draw:stroke="solid" svg:stroke-color="#8c5a2b" svg:stroke-width="0.05cm"/></style:style>
<style:style style:name="gr7" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:fill="bitmap" draw:fill-image-name="그림무늬" style:repeat="stretch" draw:stroke="none"/></style:style>
<style:style style:name="grL1" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="solid" svg:stroke-color="#c62828" svg:stroke-width="0.08cm" draw:marker-end="Arrow" draw:marker-end-width="0.4cm"/></style:style>
<style:style style:name="grL2" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="dash" draw:stroke-dash="점선" svg:stroke-color="#1e88e5" svg:stroke-width="0.06cm" draw:marker-start="Circle" draw:marker-start-width="0.3cm"/></style:style>
<style:style style:name="grL3" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="solid" svg:stroke-color="#444444" svg:stroke-width="0.05cm" draw:fill="none" draw:marker-end="Arrow" draw:marker-end-width="0.3cm"/></style:style>
<style:style style:name="grP" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="solid" svg:stroke-color="#6b8e23" svg:stroke-width="0.06cm" draw:fill="solid" draw:fill-color="#dcedc8"/></style:style>
<style:style style:name="grPl" style:family="graphic" style:parent-style-name="standard"><style:graphic-properties draw:stroke="solid" svg:stroke-color="#8e24aa" svg:stroke-width="0.06cm" draw:fill="none"/></style:style>
<style:style style:name="grImg" style:family="graphic"><style:graphic-properties draw:stroke="none" draw:fill="none" fo:clip="rect(0cm, 1.0cm, 0cm, 1.0cm)"/></style:style>
<style:style style:name="grImg2" style:family="graphic"><style:graphic-properties draw:stroke="none" draw:fill="none" style:mirror="horizontal"/></style:style>
<style:style style:name="grTbl" style:family="graphic"><style:graphic-properties draw:stroke="none" draw:fill="none"/></style:style>
<style:style style:name="PC" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/>${tp(`fo:font-size="16pt" fo:color="#ffffff" fo:font-weight="bold"`)}</style:style>
<style:style style:name="PL" style:family="paragraph"><style:paragraph-properties fo:text-align="start"/>${tp(`fo:font-size="18pt" fo:color="#222222"`)}</style:style>
<style:style style:name="PR" style:family="paragraph"><style:paragraph-properties fo:text-align="end" fo:line-height="120%"/>${tp(`fo:font-size="14pt" fo:color="#555555"`)}</style:style>
<style:style style:name="T1" style:family="text">${tp(`fo:font-weight="bold" style:font-weight-asian="bold" fo:color="#c62828"`)}</style:style>
<style:style style:name="T2" style:family="text">${tp(`fo:font-style="italic" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"`)}</style:style>
<style:style style:name="T3" style:family="text">${tp(`style:text-position="super 58%"`)}</style:style>
<style:style style:name="T4" style:family="text">${tp(`style:text-line-through-style="solid" fo:color="#888888"`)}</style:style>
<style:style style:name="T5" style:family="text">${tp(`fo:font-size="26pt" style:font-size-asian="26pt" fo:font-family="'Noto Serif CJK KR'" style:font-family-asian="'Noto Serif CJK KR'"`)}</style:style>
<text:list-style style:name="LN"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."><style:list-level-properties text:space-before="0cm" text:min-label-width="0.9cm"/></text:list-level-style-number></text:list-style>
<style:style style:name="ta1" style:family="table"><style:table-properties style:width="14cm"/></style:style>
<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="4cm"/></style:style>
<style:style style:name="co2" style:family="table-column"><style:table-column-properties style:column-width="3.333cm"/></style:style>
<style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="1.1cm"/></style:style>
<style:style style:name="ceH" style:family="table-cell"><style:graphic-properties draw:fill="solid" draw:fill-color="#2f6b4f"/><style:paragraph-properties fo:border="0.03cm solid #1b4332" fo:text-align="center"/>${tp(`fo:color="#ffffff" fo:font-weight="bold" fo:font-size="14pt"`)}</style:style>
<style:style style:name="ceB" style:family="table-cell"><style:graphic-properties draw:fill="solid" draw:fill-color="#ffffff"/><style:paragraph-properties fo:border="0.03cm solid #9e9e9e"/>${tp(`fo:font-size="14pt" fo:color="#222222"`)}</style:style>
<style:style style:name="ceA" style:family="table-cell"><style:graphic-properties draw:fill="solid" draw:fill-color="#fff3c4"/><style:paragraph-properties fo:border-left="0.03cm solid #9e9e9e" fo:border-right="0.03cm solid #9e9e9e" fo:border-top="0.08cm solid #c46a00" fo:border-bottom="0.03cm solid #9e9e9e" fo:text-align="end"/>${tp(`fo:font-size="14pt" fo:font-weight="bold"`)}</style:style>
</office:automatic-styles>
<office:master-styles>
<style:master-page style:name="Default" style:page-layout-name="PM1" draw:style-name="Mdp1">${masterFrames("Default", `<draw:custom-shape draw:style-name="Mgr2" draw:layer="backgroundobjects" svg:x="0cm" svg:y="15.15cm" svg:width="${W}cm" svg:height="0.6cm">${enh("rectangle")}</draw:custom-shape>`)}</style:master-page>
<style:master-page style:name="Accent" style:page-layout-name="PM1" draw:style-name="Mdp2">${masterFrames("Accent", `<draw:custom-shape draw:style-name="Mgr3" draw:layer="backgroundobjects" svg:x="24.5cm" svg:y="0.5cm" svg:width="3cm" svg:height="3cm">${enh("ring", 'draw:modifiers="4000"')}</draw:custom-shape>`)}</style:master-page>
</office:master-styles>
<office:body><office:presentation>
<presentation:footer-decl presentation:name="ftr1">견본마을 작은 도서관 · 지어낸 발표</presentation:footer-decl>

<draw:page draw:name="표지" draw:style-name="dp1" draw:master-page-name="Default">
${title("견본마을 작은 도서관")}
<draw:frame presentation:style-name="pr-sub" draw:layer="layout" svg:x="1.4cm" svg:y="4cm" svg:width="25.2cm" svg:height="2cm" presentation:class="subtitle"><draw:text-box><text:p>OpenDocument 발표 견본 · <text:span text:style-name="T1">Sample Deck</text:span></text:p></draw:text-box></draw:frame>
${cs("해", "gr2", 11.5, 7.2, 5, 5, "ellipse", "해")}
${notes(["표지에서는 제목만 읽는다.", "시간: 1분."])}
</draw:page>

<draw:page draw:name="목록" draw:style-name="dp2" draw:master-page-name="Default" presentation:use-footer-name="ftr1">
${title("도서관에서 하는 일")}
<draw:frame presentation:style-name="pr-out" draw:layer="layout" svg:x="1.4cm" svg:y="3.6cm" svg:width="14cm" svg:height="10cm" presentation:class="outline"><draw:text-box>
<text:list text:style-name="Default-outline1"><text:list-item><text:p>책 나눔 <text:span text:style-name="T1">굵은 빨강</text:span></text:p>
<text:list><text:list-item><text:p>다섯 권씩 가져오기 · <text:span text:style-name="T2">기울임 밑줄</text:span></text:p>
<text:list><text:list-item><text:p>셋째 수준 E=mc<text:span text:style-name="T3">2</text:span></text:p></text:list-item></text:list></text:list-item></text:list></text:list-item>
<text:list-item><text:p>여는 시간 <text:span text:style-name="T4">지운 글</text:span></text:p></text:list-item>
<text:list-item><text:p><text:a xlink:type="simple" xlink:href="https://example.com/library">example.com 안내</text:a></text:p></text:list-item></text:list>
</draw:text-box></draw:frame>
<draw:frame draw:style-name="grT" draw:text-style-name="PL" draw:layer="layout" svg:x="16cm" svg:y="3.8cm" svg:width="10.6cm" svg:height="6cm"><draw:text-box>
<text:list text:style-name="LN"><text:list-item><text:p text:style-name="PL">공간 빌리기</text:p></text:list-item><text:list-item><text:p text:style-name="PL">책 모으기</text:p></text:list-item><text:list-item><text:p text:style-name="PL">문 열기</text:p></text:list-item></text:list>
<text:p text:style-name="PR">오른쪽 정렬<text:line-break/>줄 바꿈 뒤<text:tab/>탭 뒤  <text:s text:c="3"/>칸</text:p>
<text:p text:style-name="PL"><text:span text:style-name="T5">명조 큰 글자</text:span></text:p>
</draw:text-box></draw:frame>
${notes(["목록은 세 수준까지 있다."])}
</draw:page>

<draw:page draw:name="도형" draw:style-name="dp3" draw:master-page-name="Accent" presentation:use-footer-name="ftr1">
${title("여러 가지 도형", "Accent")}
${cs("회전 사각형", "gr1", 0, 0, 5, 2.5, "rectangle", "30° 회전", { transform: "rotate (0.523598775598) translate (1.6cm 6.0cm)" })}
${cs("둥근 사각형", "gr6", 8, 4, 5, 2.5, "round-rectangle", "둥근", { geo: 'draw:modifiers="3600"' })}
${cs("오른쪽 화살표", "gr3", 14, 4, 5, 2.5, "right-arrow", "화살표")}
${cs("별", "gr6", 20.5, 4, 3.5, 3.5, "star5")}
${cs("웃는 얼굴", "gr6", 1.5, 9.5, 3.5, 3.5, "smiley")}
${cs("뒤집은 직각삼각형", "gr4", 6.5, 9.5, 4, 3.5, "right-triangle", "", { geo: 'draw:mirror-horizontal="true"' })}
${cs("반투명 원", "gr5", 12, 9.5, 4, 4, "ellipse", "반투명")}
${cs("그림 채움", "gr7", 17.5, 9.5, 4, 3, "rectangle")}
${cs("구름", "gr6", 22.5, 9.5, 4.5, 3.5, "cloud")}
${notes(["도형마다 채우기가 다르다."])}
</draw:page>

<draw:page draw:name="선" draw:style-name="dp3" draw:master-page-name="Default" presentation:use-footer-name="ftr1">
${title("선과 연결선")}
<draw:line draw:style-name="grL1" draw:layer="layout" svg:x1="1.5cm" svg:y1="4cm" svg:x2="9cm" svg:y2="7cm"/>
<draw:line draw:style-name="grL2" draw:layer="layout" svg:x1="1.5cm" svg:y1="9cm" svg:x2="9cm" svg:y2="9cm"/>
${cs("시작", "gr1", 11, 4, 4, 2, "rectangle", "시작", { id: "id1" })}
${cs("끝", "gr1", 20, 8, 4, 2, "rectangle", "끝", { id: "id2" })}
<draw:connector draw:style-name="grL3" draw:layer="layout" draw:type="standard" svg:x1="15cm" svg:y1="5cm" svg:x2="22cm" svg:y2="8cm" draw:start-shape="id1" draw:start-glue-point="1" draw:end-shape="id2" draw:end-glue-point="0"/>
<draw:path draw:name="꺾은선" draw:style-name="grPl" draw:layer="layout" svg:x="1.5cm" svg:y="10.5cm" svg:width="8cm" svg:height="3cm" svg:viewBox="0 0 8000 3000" svg:d="M0 3000 L2000 0 4000 3000 6000 0 8000 3000"/>
<draw:path draw:name="다각형" draw:style-name="grP" draw:layer="layout" svg:x="11cm" svg:y="10.5cm" svg:width="4cm" svg:height="3cm" svg:viewBox="0 0 4000 3000" svg:d="M0 3000 L2000 0 4000 3000 2000 2000 Z"/>
<draw:path draw:style-name="grP" draw:layer="layout" svg:x="17cm" svg:y="10.5cm" svg:width="8cm" svg:height="3cm" svg:viewBox="0 0 8000 3000" svg:d="M0 3000 C 1000 0 3000 0 4000 1500 S 7000 3000 8000 0 L 8000 3000 Z"/>
${notes(["연결선은 두 상자를 잇는다."])}
</draw:page>

<draw:page draw:name="그림과 표" draw:style-name="dp3" draw:master-page-name="Default" presentation:use-footer-name="ftr1">
${title("그림과 표")}
<draw:frame draw:name="자른 그림" draw:style-name="grImg" draw:layer="layout" svg:x="1.5cm" svg:y="4cm" svg:width="5cm" svg:height="5cm"><draw:image><office:binary-data>${img}</office:binary-data></draw:image><svg:desc>언덕과 해(양옆 자름)</svg:desc></draw:frame>
<draw:frame draw:name="뒤집은 그림" draw:style-name="grImg2" draw:layer="layout" svg:x="1.5cm" svg:y="9.6cm" svg:width="5.3cm" svg:height="4cm"><draw:image><office:binary-data>${img}</office:binary-data></draw:image></draw:frame>
<draw:frame draw:name="비용 표" draw:style-name="grTbl" draw:layer="layout" svg:x="9cm" svg:y="4cm" svg:width="14cm" svg:height="4.4cm"><table:table table:style-name="ta1">
<table:table-column table:style-name="co1"/><table:table-column table:style-name="co2" table:number-columns-repeated="3"/>
<table:table-row table:style-name="ro1">${cell("ceH", "항목")}${cell("ceH", "수량")}${cell("ceH", "금액(원)", ' table:number-columns-spanned="2"')}<table:covered-table-cell/></table:table-row>
<table:table-row table:style-name="ro1">${cell("ceB", "책꽂이")}${cell("ceB", "6")}${cell("ceB", "300,000")}${cell("ceB", "중고", ' table:number-rows-spanned="2"')}</table:table-row>
<table:table-row table:style-name="ro1">${cell("ceB", "전등")}${cell("ceB", "8")}${cell("ceB", "96,000")}<table:covered-table-cell/></table:table-row>
<table:table-row table:style-name="ro1">${cell("ceA", "합계")}${cell("ceA", "")}${cell("ceA", "396,000")}${cell("ceA", "")}</table:table-row>
</table:table></draw:frame>
${notes(["숫자는 모두 지어낸 값이다."])}
</draw:page>

<draw:page draw:name="묶음과 차트" draw:style-name="dp3" draw:master-page-name="Default" presentation:use-footer-name="ftr1">
${title("묶음과 차트")}
<draw:g draw:name="이름표 묶음">${cs("이름표 바탕", "gr6", 1.5, 4.5, 8, 3, "round-rectangle", "")}${cs("이름표 글", "gr1", 2.5, 5.2, 6, 1.6, "rectangle", "묶음 안 글")}</draw:g>
<draw:frame draw:name="빌린 책 차트" draw:layer="layout" svg:x="12cm" svg:y="3.8cm" svg:width="14cm" svg:height="9.5cm"><draw:object>${chart}</draw:object></draw:frame>
${notes(["차트는 막대 두 계열이다."])}
</draw:page>

<draw:page draw:name="숨긴 슬라이드" draw:style-name="dp4" draw:master-page-name="Default">
${title("숨긴 슬라이드 · 자체 배경")}
${cs("안내", "gr1", 7, 6, 14, 3, "rectangle", "발표 때는 건너뛴다")}
</draw:page>
</office:presentation></office:body></office:document>`;
const src = path.join(tmp, "odp-features.fodp");
fs.writeFileSync(src, fodp);
soffice(src);
fs.copyFileSync(path.join(tmp, "odp-features.odp"), path.join(SAM, "odp-features.odp"));
for (const f of ["t.odp", "odp-features.odp"]) { const n = fs.statSync(path.join(SAM, f)).size; console.log("만듦", f, n + "B"); if (n > 1024 * 1024) throw new Error(f + " 가 1MB 를 넘음"); }
if (process.env.KEEP_FODP) fs.copyFileSync(src, path.join(ROOT, "test/out/odp-features.fodp"));
fs.rmSync(tmp, { recursive: true, force: true });
