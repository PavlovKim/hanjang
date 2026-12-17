// OpenDocument 텍스트(.odt) 시험 견본: node test/gen/make-odt-samples.mjs
//   samples/t.odt        — samples/t.docx 를 LibreOffice 로 .odt 로 바꾼 것(표 8개·목록·꼬리말)
//   samples/odt-rich.odt — 아래 손으로 쓴 평문 ODF(.fodt)를 LibreOffice 로 .odt 로 저장한 것
//                          (제목·목차·글자/문단 서식·스타일 상속·목록·합친 칸 표·그림 2개·링크·책갈피·각주·미주·
//                           머리말/꼬리말·탭·쪽 나눔·두 단 구역·가로 쪽·글상자·메모)
// LibreOffice(/usr/bin/soffice)는 견본을 만드는 도구로만 쓴다. 혼자 쓰는 프로필(-env:UserInstallation)로 돌린다.
// 모든 글·숫자·그림은 이 파일에서 지어낸 것이다(실제 기관·사람·회사와 관계없음).
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import zlib from "node:zlib";
import { execFileSync } from "node:child_process"; import { fileURLToPath } from "node:url";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const SAMPLES = path.resolve(HERE, "../samples");
const PROFILE = "file:///tmp/claude-1000/lo-odt";
const work = fs.mkdtempSync(path.join(os.tmpdir(), "odt-gen-"));

export function soffice(args, cwd) {
  execFileSync("soffice", [`-env:UserInstallation=${PROFILE}`, "--headless", "--norestore", ...args], { cwd, stdio: "pipe", timeout: 300000 });
}

// ───────── PNG 만들기(지어낸 무늬) ─────────
function crc32(buf) { let c, crc = 0xffffffff; for (let n = 0; n < buf.length; n++) { c = (crc ^ buf[n]) & 0xff; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; crc = (crc >>> 8) ^ c; } return (crc ^ 0xffffffff) >>> 0; }
function png(w, h, px) {
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) { raw[y * (w * 3 + 1)] = 0; for (let x = 0; x < w; x++) { const [r, g, b] = px(x, y); const o = y * (w * 3 + 1) + 1 + x * 3; raw[o] = r; raw[o + 1] = g; raw[o + 2] = b; } }
  const chunk = (t, d) => { const len = Buffer.alloc(4); len.writeUInt32BE(d.length); const td = Buffer.concat([Buffer.from(t), d]); const c = Buffer.alloc(4); c.writeUInt32BE(crc32(td)); return Buffer.concat([len, td, c]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", zlib.deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
}
// 언덕과 해(노란 원 + 짧은 테두리 — 빛살 무늬 없음)
const hills = png(240, 150, (x, y) => {
  const sky = [150 + (y >> 2), 190 + (y >> 3), 235];
  if ((x - 180) ** 2 + (y - 40) ** 2 < 360) return [250, 210, 90];
  if (y > 100 + 18 * Math.sin(x / 30)) return [70, 140 - (y >> 3), 80];
  return sky;
});
const tile = png(96, 96, (x, y) => (((x >> 4) + (y >> 4)) & 1 ? [214, 196, 150] : [120, 98, 60]));

// ───────── 평문 ODF ─────────
const NSDECL = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"`;
const b64 = (b) => b.toString("base64");
const para = (txt, st = "Text_20_body") => `<text:p text:style-name="${st}">${txt}</text:p>`;
const lorem = [
  "솔바람 마을 공방은 매주 화요일과 목요일에 문을 엽니다. 처음 오시는 분은 안내 데스크에서 이름표를 받아 주세요.",
  "공방의 모든 도구는 쓰고 난 뒤 제자리에 돌려놓습니다. 날이 있는 도구는 반드시 덮개를 씌워 보관합니다.",
  "겨울철에는 난로 주변 1미터 안에 나무 조각을 쌓아 두지 않습니다. 마감 30분 전에는 바닥을 함께 쓸어 주세요.",
];

const fodt = `<?xml version="1.0" encoding="UTF-8"?>
<office:document ${NSDECL}>
<office:meta><dc:title>솔바람 공방 안내서</dc:title><meta:initial-creator>견본 작성기</meta:initial-creator></office:meta>
<office:font-face-decls>
 <style:font-face style:name="Liberation Serif" svg:font-family="'Liberation Serif'" style:font-family-generic="roman"/>
 <style:font-face style:name="Liberation Sans" svg:font-family="'Liberation Sans'" style:font-family-generic="swiss"/>
 <style:font-face style:name="Liberation Mono" svg:font-family="'Liberation Mono'" style:font-pitch="fixed"/>
 <style:font-face style:name="Noto Serif CJK KR" svg:font-family="'Noto Serif CJK KR'"/>
 <style:font-face style:name="Noto Sans CJK KR" svg:font-family="'Noto Sans CJK KR'"/>
</office:font-face-decls>
<office:styles>
 <style:default-style style:family="paragraph">
  <style:paragraph-properties style:tab-stop-distance="1.25cm"/>
  <style:text-properties style:font-name="Liberation Serif" fo:font-size="11pt" style:font-name-asian="Noto Serif CJK KR" style:font-size-asian="11pt" fo:language="ko" fo:country="KR" style:language-asian="ko" style:country-asian="KR"/>
 </style:default-style>
 <style:style style:name="Standard" style:family="paragraph" style:class="text"/>
 <style:style style:name="Text_20_body" style:display-name="Text body" style:family="paragraph" style:parent-style-name="Standard" style:class="text">
  <style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.25cm" fo:line-height="115%" fo:text-align="justify"/>
 </style:style>
 <style:style style:name="Heading" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Text_20_body" style:class="text">
  <style:paragraph-properties fo:margin-top="0.42cm" fo:margin-bottom="0.21cm" fo:keep-with-next="always"/>
  <style:text-properties style:font-name="Liberation Sans" style:font-name-asian="Noto Sans CJK KR" fo:color="#1f3864"/>
 </style:style>
 <style:style style:name="Heading_20_1" style:display-name="Heading 1" style:family="paragraph" style:parent-style-name="Heading" style:default-outline-level="1" style:class="text">
  <style:text-properties fo:font-size="18pt" fo:font-weight="bold" style:font-size-asian="18pt" style:font-weight-asian="bold"/>
 </style:style>
 <style:style style:name="Heading_20_2" style:display-name="Heading 2" style:family="paragraph" style:parent-style-name="Heading" style:default-outline-level="2" style:class="text">
  <style:text-properties fo:font-size="14pt" fo:font-weight="bold" style:font-size-asian="14pt" style:font-weight-asian="bold"/>
 </style:style>
 <style:style style:name="Heading_20_3" style:display-name="Heading 3" style:family="paragraph" style:parent-style-name="Heading" style:default-outline-level="3" style:class="text">
  <style:text-properties fo:font-size="12pt" fo:font-style="italic" style:font-size-asian="12pt" style:font-style-asian="italic"/>
 </style:style>
 <style:style style:name="Title" style:family="paragraph" style:parent-style-name="Heading" style:class="chapter">
  <style:paragraph-properties fo:text-align="center"/>
  <style:text-properties fo:font-size="26pt" fo:font-weight="bold" style:font-size-asian="26pt" style:font-weight-asian="bold"/>
 </style:style>
 <style:style style:name="Callout" style:display-name="강조 문단" style:family="paragraph" style:parent-style-name="Text_20_body">
  <style:paragraph-properties fo:margin-left="1cm" fo:margin-right="1cm" fo:background-color="#f2eee3" fo:padding="0.2cm" fo:border-left="2.25pt solid #a8894a" fo:border-right="none" fo:border-top="none" fo:border-bottom="none"/>
  <style:text-properties fo:color="#5a4a2a"/>
 </style:style>
 <style:style style:name="Callout_20_Strong" style:display-name="강조 문단 굵게" style:family="paragraph" style:parent-style-name="Callout">
  <style:text-properties fo:font-weight="bold" style:font-weight-asian="bold"/>
 </style:style>
 <style:style style:name="Quotations" style:family="paragraph" style:parent-style-name="Standard">
  <style:paragraph-properties fo:margin-left="1.5cm" fo:margin-right="1.5cm" fo:margin-bottom="0.3cm" fo:text-indent="0cm"/>
  <style:text-properties fo:font-style="italic" style:font-style-asian="italic"/>
 </style:style>
 <style:style style:name="Preformatted_20_Text" style:display-name="Preformatted Text" style:family="paragraph" style:parent-style-name="Standard">
  <style:text-properties style:font-name="Liberation Mono" fo:font-size="10pt"/>
 </style:style>
 <style:style style:name="Table_20_Contents" style:display-name="Table Contents" style:family="paragraph" style:parent-style-name="Standard"/>
 <style:style style:name="Table_20_Heading" style:display-name="Table Heading" style:family="paragraph" style:parent-style-name="Table_20_Contents">
  <style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-weight="bold" style:font-weight-asian="bold"/>
 </style:style>
 <style:style style:name="Footnote" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-size="9pt" style:font-size-asian="9pt"/></style:style>
 <style:style style:name="Endnote" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-size="9pt" style:font-size-asian="9pt"/></style:style>
 <style:style style:name="Header" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="end"/><style:text-properties fo:font-size="9pt" fo:color="#666666" style:font-size-asian="9pt"/></style:style>
 <style:style style:name="Footer" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-size="9pt" style:font-size-asian="9pt"/></style:style>
 <style:style style:name="Contents_20_Heading" style:display-name="Contents Heading" style:family="paragraph" style:parent-style-name="Heading"><style:text-properties fo:font-size="16pt" fo:font-weight="bold"/></style:style>
 <style:style style:name="Contents_20_1" style:display-name="Contents 1" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties><style:tab-stops><style:tab-stop style:position="16cm" style:type="right" style:leader-style="dotted" style:leader-text="."/></style:tab-stops></style:paragraph-properties></style:style>
 <style:style style:name="Contents_20_2" style:display-name="Contents 2" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="0.5cm"><style:tab-stops><style:tab-stop style:position="15.5cm" style:type="right" style:leader-style="dotted" style:leader-text="."/></style:tab-stops></style:paragraph-properties></style:style>
 <style:style style:name="Caption" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="center" fo:margin-top="0.1cm" fo:margin-bottom="0.3cm"/><style:text-properties fo:font-size="9pt" fo:font-style="italic"/></style:style>
 <style:style style:name="Emphasis" style:family="text"><style:text-properties fo:font-style="italic" style:font-style-asian="italic"/></style:style>
 <style:style style:name="Strong_20_Emphasis" style:display-name="Strong Emphasis" style:family="text"><style:text-properties fo:font-weight="bold" style:font-weight-asian="bold"/></style:style>
 <style:style style:name="Gold_20_Mark" style:display-name="금빛 표시" style:family="text"><style:text-properties fo:color="#8a6d1f" fo:font-weight="bold" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>
 <style:style style:name="Internet_20_link" style:display-name="Internet link" style:family="text"><style:text-properties fo:color="#000080" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>
 <style:style style:name="Footnote_20_anchor" style:display-name="Footnote anchor" style:family="text"><style:text-properties style:text-position="super 58%"/></style:style>
 <style:style style:name="Endnote_20_anchor" style:display-name="Endnote anchor" style:family="text"><style:text-properties style:text-position="super 58%"/></style:style>
 <style:style style:name="Graphics" style:family="graphic"><style:graphic-properties text:anchor-type="paragraph" svg:x="0cm" svg:y="0cm" style:wrap="dynamic" style:number-wrapped-paragraphs="no-limit" style:vertical-pos="top" style:vertical-rel="paragraph" style:horizontal-pos="center" style:horizontal-rel="paragraph"/></style:style>
 <text:outline-style style:name="Outline">
  <text:outline-level-style text:level="1" style:num-format="1" style:num-suffix="."><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="space" fo:text-indent="0cm" fo:margin-left="0cm"/></style:list-level-properties></text:outline-level-style>
  <text:outline-level-style text:level="2" style:num-format="1" style:num-suffix="." text:display-levels="2"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="space" fo:text-indent="0cm" fo:margin-left="0cm"/></style:list-level-properties></text:outline-level-style>
  <text:outline-level-style text:level="3" style:num-format=""><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="space" fo:text-indent="0cm" fo:margin-left="0cm"/></style:list-level-properties></text:outline-level-style>
 </text:outline-style>
 <text:list-style style:name="Dots" style:display-name="점 목록">
  <text:list-level-style-bullet text:level="1" text:bullet-char="●"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="0.64cm" fo:text-indent="-0.64cm" fo:margin-left="0.64cm"/></style:list-level-properties></text:list-level-style-bullet>
  <text:list-level-style-bullet text:level="2" text:bullet-char="○"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="1.27cm" fo:text-indent="-0.64cm" fo:margin-left="1.27cm"/></style:list-level-properties></text:list-level-style-bullet>
  <text:list-level-style-bullet text:level="3" text:bullet-char="■"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="1.9cm" fo:text-indent="-0.64cm" fo:margin-left="1.9cm"/></style:list-level-properties></text:list-level-style-bullet>
 </text:list-style>
 <text:list-style style:name="Steps" style:display-name="단계 번호">
  <text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="0.75cm" fo:text-indent="-0.75cm" fo:margin-left="0.75cm"/></style:list-level-properties></text:list-level-style-number>
  <text:list-level-style-number text:level="2" style:num-format="a" style:num-suffix=")"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="1.5cm" fo:text-indent="-0.75cm" fo:margin-left="1.5cm"/></style:list-level-properties></text:list-level-style-number>
  <text:list-level-style-number text:level="3" style:num-format="i" style:num-suffix="." text:display-levels="1"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="2.25cm" fo:text-indent="-0.75cm" fo:margin-left="2.25cm"/></style:list-level-properties></text:list-level-style-number>
 </text:list-style>
 <text:notes-configuration text:note-class="footnote" text:citation-style-name="Footnote_20_anchor" style:num-format="1" text:start-value="0" text:footnotes-position="page" text:start-numbering-at="document"/>
 <text:notes-configuration text:note-class="endnote" text:citation-style-name="Endnote_20_anchor" style:num-format="i" text:start-value="0"/>
</office:styles>
<office:automatic-styles>
 <style:style style:name="P1" style:family="paragraph" style:parent-style-name="Text_20_body"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:color="#7f7f7f"/></style:style>
 <style:style style:name="P2" style:family="paragraph" style:parent-style-name="Text_20_body"><style:paragraph-properties fo:text-align="end"/></style:style>
 <style:style style:name="P3" style:family="paragraph" style:parent-style-name="Text_20_body"><style:paragraph-properties fo:margin-left="1cm" fo:text-indent="-1cm" fo:line-height="150%"/></style:style>
 <style:style style:name="P4" style:family="paragraph" style:parent-style-name="Text_20_body"><style:paragraph-properties fo:text-indent="0.8cm" fo:margin-top="0.4cm" fo:margin-bottom="0.4cm" fo:line-height="0.8cm"/></style:style>
 <style:style style:name="P5" style:family="paragraph" style:parent-style-name="Text_20_body"><style:paragraph-properties fo:break-before="page"/></style:style>
 <style:style style:name="P6" style:family="paragraph" style:parent-style-name="Text_20_body"><style:paragraph-properties><style:tab-stops><style:tab-stop style:position="4cm"/><style:tab-stop style:position="10cm" style:type="center"/><style:tab-stop style:position="16cm" style:type="right" style:leader-style="dotted" style:leader-text="."/></style:tab-stops></style:paragraph-properties></style:style>
 <style:style style:name="P7" style:family="paragraph" style:parent-style-name="Heading_20_1" style:master-page-name="Wide"><style:paragraph-properties style:page-number="auto"/></style:style>
 <style:style style:name="P8" style:family="paragraph" style:parent-style-name="Heading_20_1" style:master-page-name="Standard"><style:paragraph-properties style:page-number="auto"/></style:style>
 <style:style style:name="P9" style:family="paragraph" style:parent-style-name="Standard" style:master-page-name="Standard"/>
 <style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" style:font-weight-asian="bold"/></style:style>
 <style:style style:name="T2" style:family="text"><style:text-properties fo:font-style="italic" style:font-style-asian="italic"/></style:style>
 <style:style style:name="T3" style:family="text"><style:text-properties style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>
 <style:style style:name="T4" style:family="text"><style:text-properties style:text-line-through-style="solid" style:text-line-through-type="single"/></style:style>
 <style:style style:name="T5" style:family="text"><style:text-properties fo:color="#c00000"/></style:style>
 <style:style style:name="T6" style:family="text"><style:text-properties fo:background-color="#ffff00"/></style:style>
 <style:style style:name="T7" style:family="text"><style:text-properties style:text-position="super 58%"/></style:style>
 <style:style style:name="T8" style:family="text"><style:text-properties style:text-position="sub 58%"/></style:style>
 <style:style style:name="T9" style:family="text"><style:text-properties fo:font-size="16pt" style:font-size-asian="16pt"/></style:style>
 <style:style style:name="T10" style:family="text"><style:text-properties style:font-name="Liberation Mono" style:font-name-asian="Noto Sans CJK KR"/></style:style>
 <style:style style:name="T11" style:family="text"><style:text-properties style:text-underline-style="solid" style:text-underline-type="double"/></style:style>
 <style:style style:name="T12" style:family="text"><style:text-properties fo:font-variant="small-caps" fo:letter-spacing="0.05cm"/></style:style>
 <style:style style:name="T13" style:family="text"><style:text-properties fo:background-color="#cce8ff"/></style:style>
 <style:style style:name="Tbl1" style:family="table"><style:table-properties style:width="16cm" table:align="center" fo:margin-top="0.2cm" fo:margin-bottom="0.3cm"/></style:style>
 <style:style style:name="Tbl1.A" style:family="table-column"><style:table-column-properties style:column-width="3cm"/></style:style>
 <style:style style:name="Tbl1.B" style:family="table-column"><style:table-column-properties style:column-width="4.5cm"/></style:style>
 <style:style style:name="Tbl1.D" style:family="table-column"><style:table-column-properties style:column-width="4cm"/></style:style>
 <style:style style:name="Tbl1.R1" style:family="table-row"><style:table-row-properties style:min-row-height="0.9cm"/></style:style>
 <style:style style:name="Tbl1.H" style:family="table-cell"><style:table-cell-properties fo:background-color="#d9c690" fo:padding="0.1cm" fo:border="0.5pt solid #7a6430" style:vertical-align="middle"/></style:style>
 <style:style style:name="Tbl1.C" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" fo:border="0.5pt solid #7a6430"/></style:style>
 <style:style style:name="Tbl1.G" style:family="table-cell"><style:table-cell-properties fo:background-color="#eeeeee" fo:padding="0.1cm" fo:border-left="0.5pt solid #7a6430" fo:border-right="0.5pt solid #7a6430" fo:border-top="1.5pt double #7a6430" fo:border-bottom="0.5pt solid #7a6430" style:vertical-align="middle"/></style:style>
 <style:style style:name="Sect1" style:family="section"><style:section-properties text:dont-balance-text-columns="false"><style:columns fo:column-count="2" fo:column-gap="0.8cm"><style:column-sep style:width="0.5pt" style:color="#999999" style:height="100%"/></style:columns></style:section-properties></style:style>
 <style:style style:name="fr1" style:family="graphic" style:parent-style-name="Graphics"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="right" style:horizontal-rel="paragraph" style:vertical-pos="top" style:vertical-rel="paragraph" fo:margin-left="0.3cm" fo:margin-bottom="0.2cm"/></style:style>
 <style:style style:name="fr2" style:family="graphic" style:parent-style-name="Graphics"><style:graphic-properties style:vertical-pos="middle" style:vertical-rel="baseline"/></style:style>
 <style:style style:name="fr3" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="left" style:horizontal-rel="paragraph" fo:background-color="#fff6d8" fo:border="0.75pt solid #a8894a" fo:padding="0.15cm"/></style:style>
 <style:page-layout style:name="pm1">
  <style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait" fo:margin-top="1.5cm" fo:margin-bottom="1.5cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm" style:num-format="1"><style:footnote-sep style:width="0.018cm" style:rel-width="25%" style:color="#000000" style:adjustment="left"/></style:page-layout-properties>
  <style:header-style><style:header-footer-properties fo:min-height="0.6cm" fo:margin-bottom="0.5cm"/></style:header-style>
  <style:footer-style><style:header-footer-properties fo:min-height="0.6cm" fo:margin-top="0.5cm"/></style:footer-style>
 </style:page-layout>
 <style:page-layout style:name="pm2">
  <style:page-layout-properties fo:page-width="29.7cm" fo:page-height="21cm" style:print-orientation="landscape" fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2cm" fo:margin-right="2cm"/>
  <style:header-style/><style:footer-style><style:header-footer-properties fo:min-height="0.6cm" fo:margin-top="0.4cm"/></style:footer-style>
 </style:page-layout>
</office:automatic-styles>
<office:master-styles>
 <style:master-page style:name="Standard" style:page-layout-name="pm1">
  <style:header><text:p text:style-name="Header">솔바람 공방 안내서 · 머리말</text:p></style:header>
  <style:footer><text:p text:style-name="Footer">― <text:page-number text:select-page="current">1</text:page-number> / <text:page-count>3</text:page-count> ―</text:p></style:footer>
 </style:master-page>
 <style:master-page style:name="Wide" style:page-layout-name="pm2">
  <style:footer><text:p text:style-name="Footer">가로 쪽 꼬리말 <text:page-number text:select-page="current">4</text:page-number></text:p></style:footer>
 </style:master-page>
</office:master-styles>
<office:body><office:text>
 <text:p text:style-name="Title">솔바람 공방 안내서</text:p>
 <text:p text:style-name="P1">지어낸 마을 공방의 이용 안내 · 시험용 견본</text:p>
 <text:table-of-content text:name="목차1">
  <text:table-of-content-source text:outline-level="2"><text:index-title-template text:style-name="Contents_20_Heading">차례</text:index-title-template></text:table-of-content-source>
  <text:index-body>
   <text:index-title text:name="목차1_Head"><text:p text:style-name="Contents_20_Heading">차례</text:p></text:index-title>
   <text:p text:style-name="Contents_20_1"><text:a xlink:type="simple" xlink:href="#__RefHeading__1">1. 공방 소개<text:tab/>1</text:a></text:p>
   <text:p text:style-name="Contents_20_2"><text:a xlink:type="simple" xlink:href="#__RefHeading__2">1.1. 여는 시간<text:tab/>1</text:a></text:p>
   <text:p text:style-name="Contents_20_1"><text:a xlink:type="simple" xlink:href="#__RefHeading__3">2. 도구와 재료<text:tab/>2</text:a></text:p>
   <text:p text:style-name="Contents_20_1"><text:a xlink:type="simple" xlink:href="#__RefHeading__4">3. 넓은 표<text:tab/>4</text:a></text:p>
  </text:index-body>
 </text:table-of-content>
 <text:h text:style-name="Heading_20_1" text:outline-level="1"><text:bookmark-start text:name="__RefHeading__1"/>공방 소개<text:bookmark-end text:name="__RefHeading__1"/></text:h>
 <text:p text:style-name="Text_20_body"><draw:frame draw:style-name="fr1" draw:name="언덕 그림" text:anchor-type="paragraph" svg:width="6cm" svg:height="3.75cm" draw:z-index="0"><draw:image><office:binary-data>${b64(hills)}</office:binary-data></draw:image><svg:title>언덕과 해</svg:title></draw:frame>${lorem[0]} 글자 서식 견본: <text:span text:style-name="T1">굵게</text:span>, <text:span text:style-name="T2">기울임</text:span>, <text:span text:style-name="T3">밑줄</text:span>, <text:span text:style-name="T11">이중 밑줄</text:span>, <text:span text:style-name="T4">취소선</text:span>, <text:span text:style-name="T5">빨간 글자</text:span>, <text:span text:style-name="T6">노란 형광</text:span>, <text:span text:style-name="T13">하늘색 바탕</text:span>, H<text:span text:style-name="T8">2</text:span>O 와 E=mc<text:span text:style-name="T7">2</text:span>, <text:span text:style-name="T9">큰 글자 16pt</text:span>, <text:span text:style-name="T10">Mono 고정폭 글꼴</text:span>, <text:span text:style-name="T12">Small Caps</text:span>, <text:span text:style-name="Gold_20_Mark">금빛 표시 스타일</text:span>.<text:note text:id="ftn1" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p text:style-name="Footnote">공방 이름은 이 견본을 위해 지어낸 것입니다.</text:p></text:note-body></text:note></text:p>
 <text:p text:style-name="Text_20_body">${lorem[1]}<text:line-break/>줄 바꿈 뒤 둘째 줄,<text:s text:c="3"/>공백 세 칸 뒤 글. 누리집은 <text:a xlink:type="simple" xlink:href="https://example.org/solbaram" text:style-name="Internet_20_link">example.org/solbaram</text:a> 입니다.<office:annotation><dc:creator>검토자</dc:creator><dc:date>2026-12-01T10:00:00</dc:date><text:p>주소가 맞는지 확인 필요.</text:p></office:annotation></text:p>
 <text:h text:style-name="Heading_20_2" text:outline-level="2"><text:bookmark-start text:name="__RefHeading__2"/>여는 시간<text:bookmark-end text:name="__RefHeading__2"/></text:h>
 <text:p text:style-name="P6">요일<text:tab/>여는 시각<text:tab/>닫는 시각<text:tab/>비고</text:p>
 <text:p text:style-name="P6">화요일<text:tab/>10:00<text:tab/>18:00<text:tab/>정기</text:p>
 <text:p text:style-name="P6">목요일<text:tab/>13:00<text:tab/>21:00<text:tab/>저녁반</text:p>
 <text:p text:style-name="P2">오른쪽 정렬 문단 — 공방지기 드림</text:p>
 <text:p text:style-name="P3">내어쓰기 1cm 와 줄 간격 150% 문단입니다. ${lorem[2]}</text:p>
 <text:p text:style-name="P4">첫 줄 들여쓰기 0.8cm, 위·아래 간격 0.4cm, 고정 줄 높이 0.8cm 문단입니다. ${lorem[0]}</text:p>
 <text:p text:style-name="Callout">이름 있는 스타일 「강조 문단」(본문 스타일을 물려받음, 왼쪽 테두리·바탕색).</text:p>
 <text:p text:style-name="Callout_20_Strong">「강조 문단 굵게」 는 「강조 문단」 을 물려받아 굵게만 더했습니다.</text:p>
 <text:p text:style-name="Quotations">“나무는 천천히 자라고, 손은 천천히 익는다.” — 지어낸 격언</text:p>
 <text:list text:style-name="Dots">
  <text:list-item><text:p text:style-name="Text_20_body">글머리 첫째 항목</text:p></text:list-item>
  <text:list-item><text:p text:style-name="Text_20_body">글머리 둘째 항목</text:p>
   <text:list><text:list-item><text:p text:style-name="Text_20_body">둘째 수준 항목</text:p>
    <text:list><text:list-item><text:p text:style-name="Text_20_body">셋째 수준 항목</text:p></text:list-item></text:list>
   </text:list-item></text:list>
  </text:list-item>
  <text:list-item><text:p text:style-name="Text_20_body">글머리 셋째 항목</text:p></text:list-item>
 </text:list>
 <text:h text:style-name="Heading_20_1" text:outline-level="1"><text:bookmark-start text:name="__RefHeading__3"/>도구와 재료<text:bookmark-end text:name="__RefHeading__3"/></text:h>
 <text:list text:style-name="Steps">
  <text:list-item><text:p text:style-name="Text_20_body">도구 대여 장부에 이름을 적습니다.</text:p></text:list-item>
  <text:list-item><text:p text:style-name="Text_20_body">필요한 도구를 고릅니다.</text:p>
   <text:list><text:list-item><text:p text:style-name="Text_20_body">손 도구</text:p></text:list-item><text:list-item><text:p text:style-name="Text_20_body">전동 도구</text:p></text:list-item></text:list>
  </text:list-item>
  <text:list-item><text:p text:style-name="Text_20_body">쓰고 나서 돌려놓습니다.<text:note text:id="edn1" text:note-class="endnote"><text:note-citation>i</text:note-citation><text:note-body><text:p text:style-name="Endnote">미주: 돌려놓을 때 날을 닦아 주세요.</text:p></text:note-body></text:note></text:p></text:list-item>
 </text:list>
 <table:table table:name="재료표" table:style-name="Tbl1">
  <table:table-column table:style-name="Tbl1.A"/><table:table-column table:style-name="Tbl1.B" table:number-columns-repeated="2"/><table:table-column table:style-name="Tbl1.D"/>
  <table:table-header-rows><table:table-row table:style-name="Tbl1.R1">
   <table:table-cell table:style-name="Tbl1.H" office:value-type="string"><text:p text:style-name="Table_20_Heading">구분</text:p></table:table-cell>
   <table:table-cell table:style-name="Tbl1.H" table:number-columns-spanned="2" office:value-type="string"><text:p text:style-name="Table_20_Heading">재료(가로 합침)</text:p></table:table-cell><table:covered-table-cell/>
   <table:table-cell table:style-name="Tbl1.H" office:value-type="string"><text:p text:style-name="Table_20_Heading">수량</text:p></table:table-cell>
  </table:table-row></table:table-header-rows>
  <table:table-row>
   <table:table-cell table:style-name="Tbl1.G" table:number-rows-spanned="2" office:value-type="string"><text:p text:style-name="Table_20_Contents">목재(세로 합침)</text:p></table:table-cell>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="Table_20_Contents">소나무 판재</text:p></table:table-cell>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="Table_20_Contents">18mm</text:p></table:table-cell>
   <table:table-cell table:style-name="Tbl1.C" office:value-type="float" office:value="12"><text:p text:style-name="P2">12</text:p></table:table-cell>
  </table:table-row>
  <table:table-row>
   <table:covered-table-cell/>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="Table_20_Contents">참나무 각재</text:p></table:table-cell>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="Table_20_Contents">30×30mm</text:p></table:table-cell>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="P2">6</text:p></table:table-cell>
  </table:table-row>
  <table:table-row>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="Table_20_Contents">마감재</text:p></table:table-cell>
   <table:table-cell table:style-name="Tbl1.C" table:number-columns-spanned="2" table:number-rows-spanned="2"><text:p text:style-name="Table_20_Contents">밀랍과 아마씨유(가로·세로 합침)</text:p></table:table-cell><table:covered-table-cell/>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="P2">2</text:p></table:table-cell>
  </table:table-row>
  <table:table-row>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="Table_20_Contents">사포</text:p></table:table-cell>
   <table:covered-table-cell/><table:covered-table-cell/>
   <table:table-cell table:style-name="Tbl1.C"><text:p text:style-name="P2">40</text:p></table:table-cell>
  </table:table-row>
 </table:table>
 <text:p text:style-name="Caption">표 1. 재료 목록</text:p>
 <text:p text:style-name="Text_20_body">글 안에 든 그림(글자처럼): <draw:frame draw:style-name="fr2" draw:name="바둑판" text:anchor-type="as-char" svg:width="1cm" svg:height="1cm" draw:z-index="1"><draw:image><office:binary-data>${b64(tile)}</office:binary-data></draw:image></draw:frame> 뒤에 이어지는 글. 책갈피로 가는 링크: <text:a xlink:type="simple" xlink:href="#재료책갈피">재료 표 아래 책갈피</text:a>.<text:bookmark text:name="재료책갈피"/></text:p>
 <text:p text:style-name="Text_20_body"><draw:frame draw:style-name="fr3" draw:name="글상자" text:anchor-type="paragraph" svg:width="5cm" svg:height="2cm" draw:z-index="2"><draw:text-box><text:p text:style-name="Standard">글상자 안의 글: 안전 수칙을 지켜요.</text:p></draw:text-box></draw:frame>글상자 옆 문단입니다. ${lorem[1]} ${lorem[2]}</text:p>
 <text:p text:style-name="P5">쪽 나눔 뒤 첫 문단입니다(문단 앞에서 쪽 나눔).</text:p>
 <text:section text:style-name="Sect1" text:name="두단">
  ${[0, 1, 2, 0, 1, 2].map((i) => para("두 단 구역: " + lorem[i])).join("\n  ")}
 </text:section>
 <text:p text:style-name="Text_20_body">구역이 끝나고 다시 한 단입니다.</text:p>
 <text:h text:style-name="P7" text:outline-level="1"><text:bookmark-start text:name="__RefHeading__4"/>넓은 표<text:bookmark-end text:name="__RefHeading__4"/></text:h>
 <text:p text:style-name="Text_20_body">이 쪽은 가로(A4 가로) 쪽 모양을 씁니다. 머리말이 없고 꼬리말이 다릅니다.</text:p>
 <text:p text:style-name="Preformatted_20_Text">코드 견본: let n = 1;</text:p>
 <text:h text:style-name="P8" text:outline-level="1">다시 세로 쪽</text:h>
 <text:h text:style-name="Heading_20_3" text:outline-level="3">셋째 수준 제목</text:h>
 <text:p text:style-name="Text_20_body">끝 문단입니다. 각주 하나 더<text:note text:id="ftn2" text:note-class="footnote"><text:note-citation>2</text:note-citation><text:note-body><text:p text:style-name="Footnote">둘째 각주 — <text:span text:style-name="T1">굵은</text:span> 글자 포함.</text:p></text:note-body></text:note>.</text:p>
</office:text></office:body>
</office:document>
`;

// ───────── 만들기 ─────────
fs.copyFileSync(path.join(SAMPLES, "t.docx"), path.join(work, "t.docx"));
fs.writeFileSync(path.join(work, "odt-rich.fodt"), fodt);
soffice(["--convert-to", "odt", "t.docx", "odt-rich.fodt"], work);
for (const f of ["t.odt", "odt-rich.odt"]) {
  const src = path.join(work, f);
  if (!fs.existsSync(src)) throw new Error(f + " 를 만들지 못함");
  const n = fs.statSync(src).size; if (n > 1024 * 1024) throw new Error(`${f} 가 1MB 를 넘음(${n})`);
  fs.copyFileSync(src, path.join(SAMPLES, f)); console.log(`samples/${f} ${(n / 1024).toFixed(1)}KB`);
}
fs.rmSync(work, { recursive: true, force: true });
