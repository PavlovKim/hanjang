// .odt → .docx 변환기(ext/media/lib/conv-odt.js) 시험: node test/conv-odt.test.mjs
//   ① node 에서 변환 → docx 가 열리는지(JSZip·필수 부품·XML 잘 짜임·ooxml-check)
//   ② 내용 대조(글자·문단·표·그림·각주·미주·머리말·서식·목록·구역…, 원본 odt 와 비교)
//   ③ 결과 docx 와 원본 odt 를 LibreOffice 로 PDF 로 바꿔 쪽 수·글자 비교(pdftotext)
//   ④ 결과를 우리 docx 편집기로 열기(오류 0 · 바깥 요청 0 · 글자 보임) + 원본(LibreOffice)과 나란히 스크린숏
//   ⑤ 큰 문서(약 200쪽) 변환 시간
// 견본이 없으면 test/gen/make-odt-samples.mjs 가 만든다. LibreOffice 는 혼자 쓰는 프로필로만 돌린다.
import fs from "node:fs"; import path from "node:path"; import vm from "node:vm"; import os from "node:os";
import { execFileSync } from "node:child_process"; import { fileURLToPath } from "node:url";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import { checkDocx, parseXml } from "./ooxml-check.mjs";
import { open, stop } from "./lib.mjs";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, "..");
const S = (f) => path.join(HERE, "samples", f);
const OUT = path.join(HERE, "out"); fs.mkdirSync(OUT, { recursive: true });
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), "conv-odt-"));
const PROFILE = "file:///tmp/claude-1000/lo-odt";
let fails = 0;
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) { fails++; process.exitCode = 1; } };
const soffice = (args, cwd) => execFileSync("soffice", [`-env:UserInstallation=${PROFILE}`, "--headless", "--norestore", ...args], { cwd, stdio: "pipe", timeout: 600000 });
const have = (cmd) => { try { execFileSync("which", [cmd], { stdio: "pipe" }); return true; } catch { return false; } };

if (!fs.existsSync(S("t.odt")) || !fs.existsSync(S("odt-rich.odt"))) execFileSync("node", [path.join(HERE, "gen/make-odt-samples.mjs")], { stdio: "inherit" });

// 변환기 읽기(웹뷰처럼 전역 JSZip 하나만 두고)
globalThis.JSZip = JSZip;
vm.runInThisContext(fs.readFileSync(path.join(ROOT, "ext/media/lib/conv-odt.js"), "utf8"), { filename: "conv-odt.js" });
const conv = globalThis.FxConv.odt2docx;
ok(typeof conv === "function", "FxConv.odt2docx 가 전역에 생김");

// ── 도우미
const P = globalThis.FxConv._parseOdfXml;
const els = (root, name, out = []) => { if (!root || typeof root !== "object") return out; if (root.n === name) out.push(root); for (const c of root.c || []) els(c, name, out); return out; };
const odfText = (el) => { if (typeof el === "string") return el.replace(/[ \t\r\n]+/g, " "); let s = ""; for (const c of el.c) { if (typeof c === "string") s += c.replace(/[ \t\r\n]+/g, " "); else if (c.n === "text:s") s += " ".repeat(+c.a["text:c"] || 1); else if (c.n === "text:tab") s += "\t"; else if (c.n === "text:note" || c.n === "office:annotation" || c.n === "draw:frame" || c.n === "text:tracked-changes" || /-source$/.test(c.n)) s += ""; else s += odfText(c); } return s; };
const norm = (s) => s.replace(/\s+/g, "");
async function docxParts(bytes) {
  const z = await JSZip.loadAsync(bytes);
  const get = async (n) => (z.file(n) ? z.file(n).async("string") : "");
  return { z, doc: await get("word/document.xml"), styles: await get("word/styles.xml"), num: await get("word/numbering.xml"), fn: await get("word/footnotes.xml"), en: await get("word/endnotes.xml"), cm: await get("word/comments.xml"), rels: await get("word/_rels/document.xml.rels"), ct: await get("[Content_Types].xml"), names: Object.keys(z.files) };
}
const wText = (xml) => { let s = ""; xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, "").replace(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/g, (m, t) => { s += t != null ? t : "\t"; return m; }); return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&"); };
const count = (s, re) => (s.match(re) || []).length;

const results = {};
for (const f of ["t.odt", "odt-rich.odt"]) {
  console.log(`\n── ${f}`);
  const src = fs.readFileSync(S(f));
  const t0 = performance.now(); const r = await conv(new Uint8Array(src)); const ms = performance.now() - t0;
  ok(r && r.bytes instanceof Uint8Array && r.bytes.length > 1000, `변환됨 (${(r.bytes.length / 1024).toFixed(1)}KB, ${ms.toFixed(0)}ms)`);
  ok(Array.isArray(r.warnings) && r.warnings.every((w) => typeof w === "string" && /[가-힣]/.test(w)), `경고는 한국어 글 목록 (${r.warnings.length}개: ${r.warnings.join(" / ") || "없음"})`);
  results[f] = r;
  // ① 열기·구조
  const d = await docxParts(r.bytes);
  for (const p of ["[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/styles.xml", "word/_rels/document.xml.rels"]) ok(d.names.includes(p), `필수 부품 ${p}`);
  let wf = true; for (const n of d.names.filter((n) => /\.(xml|rels)$/.test(n))) { try { parseXml(await d.z.file(n).async("string")); } catch (e) { wf = false; console.log("   ", n, e.message); } }
  ok(wf, "모든 XML 이 잘 짜임");
  const chk = await checkDocx(Buffer.from(r.bytes), { xsd: true });
  ok(chk.errors.length === 0, `ooxml-check 오류 0 ${chk.errors.slice(0, 5).join(" | ")}`);
  if (chk.warnings.length) console.log("    (ooxml-check 경고)", chk.warnings.slice(0, 5).join(" | "));
  // ② 내용 대조
  const z0 = await JSZip.loadAsync(src);
  const content = P(await z0.file("content.xml").async("string"));
  const body = els(content, "office:text")[0];
  const odtParas = [...els(body, "text:p"), ...els(body, "text:h")];
  const notesP = els(body, "text:note").reduce((n, x) => n + els(x, "text:p").length, 0);
  const annP = els(body, "office:annotation").reduce((n, x) => n + els(x, "text:p").length, 0);
  const tbP = els(body, "draw:text-box").reduce((n, x) => n + els(x, "text:p").length, 0);
  const bodyParas = odtParas.length - notesP - annP;
  const wParas = count(d.doc, /<w:p[ >]/g) + count(d.doc, /<w:p\/>/g);
  ok(wParas >= bodyParas && wParas <= bodyParas + 6 + els(body, "table:table").length, `문단 수: odt ${bodyParas}(글상자 ${tbP} 포함) ↔ docx ${wParas}`);
  // 본문 글자(각주·메모·글상자 빼고): 순서까지 같은지
  const oText = norm(odfText({ c: body.c.filter((c) => typeof c === "object" && c.n !== "text:sequence-decls") }));
  const dText = norm(wText(d.doc));
  ok(oText === dText, `본문 글자 그대로 (${oText.length}자)${oText === dText ? "" : " 첫 차이: " + (() => { let i = 0; while (oText[i] === dText[i]) i++; return JSON.stringify([oText.slice(i - 10, i + 20), dText.slice(i - 10, i + 20)]); })()}`);
  const nTbl = els(body, "table:table").length; ok(count(d.doc, /<w:tbl>/g) === nTbl, `표 ${nTbl}개`);
  const nGs = els(body, "table:table-cell").filter((c) => +c.a["table:number-columns-spanned"] > 1).length; ok(count(d.doc, /<w:gridSpan w:val="\d+"\/>(?!<w:vMerge\/>)/g) === nGs, `가로 합친 칸 ${nGs}개`);
  const nVs = els(body, "table:table-cell").filter((c) => +c.a["table:number-rows-spanned"] > 1).length; ok(count(d.doc, /<w:vMerge w:val="restart"\/>/g) === nVs, `세로 합친 칸 ${nVs}개`);
  const nImg = els(body, "draw:image").length; ok(count(d.doc, /<a:blip /g) === nImg && d.names.filter((n) => n.startsWith("word/media/")).length === new Set(els(body, "draw:image").map((x) => x.a["xlink:href"])).size, `그림 ${nImg}개 → word/media`);
  const nFn = els(body, "text:note").filter((x) => x.a["text:note-class"] !== "endnote").length, nEn = els(body, "text:note").length - nFn;
  ok(count(d.doc, /<w:footnoteReference /g) === nFn && count(d.fn, /<w:footnote w:id="[1-9]/g) === nFn, `각주 ${nFn}개`);
  ok(count(d.doc, /<w:endnoteReference /g) === nEn && count(d.en, /<w:endnote w:id="[1-9]/g) === nEn, `미주 ${nEn}개`);
  ok(/headerReference|footerReference/.test(d.doc) && d.names.some((n) => /word\/(header|footer)\d+\.xml/.test(n)), "머리말·꼬리말 부품과 참조");
  ok(/<w:pgSz w:w="\d+" w:h="\d+"/.test(d.doc) && /<w:pgMar /.test(d.doc), "쪽 크기·여백");
  ok(count(d.doc, /<w:numPr>/g) >= els(body, "text:list-item").length && /<w:abstractNum /.test(d.num), `목록 번호(항목 ${els(body, "text:list-item").length}개)`);
  ok(/w:eastAsia="/.test(d.styles), "한글 글꼴(w:eastAsia)");
  if (f === "t.odt") {
    ok(/<w:b\/>/.test(d.doc + d.styles), "굵게");
    ok(/<w:pStyle w:val="SectionHead"\/>/.test(d.doc) && /w:styleId="SectionHead"><w:name w:val="Section Head"\/>/.test(d.styles), "이름 있는 스타일(Section Head)");
    ok(/<w:footerReference w:type="default"/.test(d.doc), "꼬리말");
    ok(/<w:pgSz w:w="12240" w:h="15840"/.test(d.doc), "Letter 용지(원본 t.docx 와 같음)");
  } else {
    const runWith = (txt, re) => { const m = new RegExp(`<w:r><w:rPr>([^]*?)</w:rPr><w:t xml:space="preserve">[^<]*${txt}`).exec(d.doc); return !!m && re.test(m[1]); };
    ok(runWith("굵게", /<w:b\/>/), "글자: 굵게");
    ok(runWith("기울임", /<w:i\/>/), "글자: 기울임");
    ok(runWith("밑줄", /<w:u w:val="single"/), "글자: 밑줄");
    ok(runWith("이중 밑줄", /<w:u w:val="double"/), "글자: 이중 밑줄");
    ok(runWith("취소선", /<w:strike\/>/), "글자: 취소선");
    ok(runWith("빨간 글자", /<w:color w:val="C00000"/), "글자: 색");
    ok(runWith("노란 형광", /<w:highlight w:val="yellow"/), "글자: 형광(노랑)");
    ok(runWith("하늘색 바탕", /<w:shd [^>]*w:fill="CCE8FF"/), "글자: 바탕색");
    ok(/<w:vertAlign w:val="subscript"\/><\/w:rPr><w:t xml:space="preserve">2</.test(d.doc) && /<w:vertAlign w:val="superscript"\/><\/w:rPr><w:t xml:space="preserve">2</.test(d.doc), "글자: 아래·위 첨자");
    ok(runWith("큰 글자 16pt", /<w:sz w:val="32"/), "글자: 크기 16pt");
    ok(runWith("Mono", /w:ascii="Liberation Mono"[^>]*w:eastAsia="Noto Sans CJK KR"/), "글자: 글꼴(서양·한글 따로)");
    ok(runWith("Small Caps", /<w:smallCaps\/>/), "글자: 작은 대문자");
    ok(/<w:rStyle w:val="[^"]+"\/><\/w:rPr><w:t xml:space="preserve">금빛 표시 스타일/.test(d.doc) && /w:styleId="금빛표시"[^]*?<w:color w:val="8A6D1F"/.test(d.styles), "이름 있는 글자 스타일");
    ok(/w:styleId="강조문단굵게"><w:name w:val="강조 문단 굵게"\/><w:basedOn w:val="강조문단"\/>/.test(d.styles) && /w:styleId="강조문단"><w:name w:val="강조 문단"\/><w:basedOn w:val="BodyText"\/>/.test(d.styles), "이름 있는 문단 스타일·상속(basedOn)");
    ok(/w:styleId="Heading1"><w:name w:val="heading 1"\/>[^]*?<w:outlineLvl w:val="0"\/>/.test(d.styles) && /<w:pStyle w:val="Heading1"\/>/.test(d.doc) && /<w:pStyle w:val="Heading3"\/>/.test(d.doc), "제목 → Heading 스타일·개요 수준");
    ok(/<w:jc w:val="right"\/>/.test(d.doc) && /<w:jc w:val="center"\/>/.test(d.doc + d.styles) && /<w:jc w:val="both"\/>/.test(d.styles), "문단 정렬");
    ok(/<w:ind w:left="567" w:hanging="567"\/>/.test(d.doc) && /<w:ind w:firstLine="454"\/>/.test(d.doc), "들여쓰기·내어쓰기");
    ok(/<w:spacing w:line="360" w:lineRule="auto"\/>/.test(d.doc) && /<w:spacing w:before="227" w:after="227" w:line="454" w:lineRule="exact"\/>/.test(d.doc), "줄 간격(비율·고정)·문단 간격");
    ok(/<w:tab w:val="center" w:pos="5669"\/><w:tab w:val="right" w:leader="dot" w:pos="9071"\/>/.test(d.doc) && count(d.doc, /<w:tab\/>/g) >= 9, "탭 정지·탭");
    ok(/<w:hyperlink r:id="(rId\d+)"/.test(d.doc) && /Target="https:\/\/example\.org\/solbaram" TargetMode="External"/.test(d.rels), "하이퍼링크(바깥)");
    ok(/<w:hyperlink w:anchor="재료책갈피"/.test(d.doc) && /<w:bookmarkStart w:id="\d+" w:name="재료책갈피"\/>/.test(d.doc), "책갈피와 책갈피 링크");
    ok(/<w:hyperlink w:anchor="__RefHeading__1"/.test(d.doc) && /<w:pStyle w:val="TOC1"\/>/.test(d.doc), "목차(글·링크)");
    ok(/<w:pageBreakBefore\/>/.test(d.doc), "쪽 나눔");
    ok(/<w:cols w:num="2" w:space="454" w:sep="1"\/>/.test(d.doc) && count(d.doc, /<w:type w:val="continuous"\/>/g) >= 2, "두 단 구역(연속 구역 나누기)");
    ok(/<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/.test(d.doc) && /<w:pgSz w:w="11906" w:h="16838"\/>/.test(d.doc), "가로 쪽 구역과 세로 쪽");
    ok(/<w:pgMar w:top="1473" w:right="1417" w:bottom="1473" w:left="1417" w:header="850" w:footer="850"/.test(d.doc), "여백(머리말 높이 더함)");
    ok(/<wp:anchor [^>]*><wp:simplePos x="0" y="0"\/><wp:positionH relativeFrom="column"><wp:align>right<\/wp:align>/.test(d.doc) && /<wp:wrapSquare /.test(d.doc), "떠 있는 그림(오른쪽·글 둘러싸기)");
    ok(/<wp:inline [^>]*><wp:extent cx="360000" cy="360000"\/>/.test(d.doc), "글자처럼 든 그림(1cm)");
    ok(/<wp:extent cx="2160\d\d\d" cy="1350000"\/>/.test(d.doc), "그림 크기 6×3.75cm");
    ok(/<wps:txbx><w:txbxContent><w:p>[^]*안전 수칙/.test(d.doc), "글상자(wps)");
    ok(/<w:commentReference w:id="0"\/>/.test(d.doc) && /주소가 맞는지/.test(d.cm) && /w:author="검토자"/.test(d.cm), "메모(comments.xml)");
    ok(/<w:fldChar w:fldCharType="begin"\/><\/w:r><w:r>(<w:rPr>[^]*?<\/w:rPr>)?<w:instrText xml:space="preserve"> PAGE /.test(await d.z.file(d.names.find((n) => /^word\/footer\d+\.xml$/.test(n))).async("string")), "꼬리말 쪽 번호(PAGE 필드)");
    ok(/<w:lvlText w:val="%1\."\/>/.test(d.num) && /<w:lvlText w:val="%2\)"\/>/.test(d.num) && /<w:numFmt w:val="lowerLetter"\/>/.test(d.num) && /<w:lvlText w:val="●"\/>/.test(d.num) && /<w:lvlText w:val="○"\/>/.test(d.num), "목록 모양(번호·글머리·수준)");
    ok(/<w:lvlText w:val="%1\.%2\."\/>/.test(d.num), "개요 번호(1.1.)");
    ok(/<w:tcBorders><w:top w:val="double"/.test(d.doc) && /<w:shd w:val="clear" w:color="auto" w:fill="D9C690"\/>/.test(d.doc) && /<w:tblHeader\/>/.test(d.doc), "표 테두리·칸 색·머리글 줄");
    ok(/<w:gridCol w:w="1701"\/><w:gridCol w:w="2551"\/><w:gridCol w:w="2551"\/><w:gridCol w:w="2268"\/>/.test(d.doc), "표 열 너비(3·4.5·4.5·4cm)");
    ok(/<w:evenAndOddHeaders\/>/.test(await d.z.file("word/settings.xml").async("string")) === false, "짝수 쪽 머리말 설정 없음(원본에 없음)");
  }
  fs.writeFileSync(path.join(TMP, f.replace(".odt", ".conv.docx")), r.bytes);
  fs.writeFileSync(S("_conv-" + f.replace(".odt", ".docx")), r.bytes);
}

// ②-2 평문 ODF(.fodt) + 드문 경우: 첫 쪽·짝수 쪽 머리말, 목록 이어 매기기, 표 안의 표, 도형, 변경 추적, 루비, 짧은 이름공간 접두사
{
  console.log("\n── 드문 경우(.fodt)");
  const NS = `xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"`;
  const fodt = `<?xml version="1.0" encoding="UTF-8"?><o:document ${NS} o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3">
<o:styles><style:default-style style:family="paragraph"><style:text-properties fo:font-size="10pt" style:font-name-asian="Noto Sans CJK KR"/></style:default-style>
<style:style style:name="Standard" style:family="paragraph"/>
<t:list-style style:name="N"><t:list-level-style-number t:level="1" style:num-format="가" style:num-suffix="."><style:list-level-properties t:space-before="0.5cm" t:min-label-width="0.6cm"/></t:list-level-style-number></t:list-style></o:styles>
<o:automatic-styles><style:page-layout style:name="pl"><style:page-layout-properties fo:page-width="14.8cm" fo:page-height="21cm" fo:margin-top="1cm" fo:margin-bottom="1cm" fo:margin-left="1.5cm" fo:margin-right="1.5cm" style:num-format="i"/></style:page-layout>
<style:style style:name="Tn" style:family="table"><style:table-properties style:width="10cm" table:align="left" fo:margin-left="1cm"/></style:style></o:automatic-styles>
<o:master-styles><style:master-page style:name="Standard" style:page-layout-name="pl"><style:header><t:p>홀수 머리말</t:p></style:header><style:header-left><t:p>짝수 머리말</t:p></style:header-left><style:header-first><t:p>첫 쪽 머리말</t:p></style:header-first><style:footer><t:p><t:page-number>i</t:page-number></t:p></style:footer></style:master-page></o:master-styles>
<o:body><o:text>
<t:tracked-changes><t:changed-region t:id="c1"><t:deletion><o:change-info><dc:creator>가</dc:creator></o:change-info><t:p>지운 글</t:p></t:deletion></t:changed-region></t:tracked-changes>
<t:list t:style-name="N" xml:id="l1"><t:list-item><t:p>가 항목</t:p></t:list-item><t:list-item><t:p>나 항목</t:p></t:list-item></t:list>
<t:p>사이 문단 <t:ruby><t:ruby-base>漢字</t:ruby-base><t:ruby-text>한자</t:ruby-text></t:ruby></t:p>
<t:list t:style-name="N" t:continue-list="l1"><t:list-item><t:p>다 항목(이어짐)</t:p></t:list-item></t:list>
<t:list t:style-name="N"><t:list-item t:start-value="5"><t:p>마 항목(5부터)</t:p></t:list-item></t:list>
<table:table table:style-name="Tn"><table:table-column table:number-columns-repeated="2"/><table:table-row><table:table-cell table:number-columns-repeated="1"><t:p>바깥</t:p></table:table-cell><table:table-cell><table:table><table:table-column table:number-columns-repeated="2"/><table:table-row><table:table-cell><t:p>안1</t:p></table:table-cell><table:table-cell><t:p>안2</t:p></table:table-cell></table:table-row></table:table></table:table-cell></table:table-row></table:table>
<t:p>도형 앞<draw:rect svg:width="2cm" svg:height="1cm"><t:p>도형 속 글</t:p></draw:rect></t:p>
<t:p>&amp;&lt;특수&gt; 문자 &#x1F600; 끝</t:p>
</o:text></o:body></o:document>`;
  const r = await conv(new TextEncoder().encode(fodt));
  const d = await docxParts(r.bytes);
  const chk = await checkDocx(Buffer.from(r.bytes), { xsd: true });
  ok(chk.errors.length === 0, `평문 .fodt 변환 · ooxml-check 오류 0 ${chk.errors.slice(0, 3).join(" | ")}`);
  ok(/w:type="first"/.test(d.doc) && /w:type="even"/.test(d.doc) && /<w:titlePg\/>/.test(d.doc) && /<w:evenAndOddHeaders\/>/.test(await d.z.file("word/settings.xml").async("string")), "첫 쪽·짝수 쪽 머리말");
  ok(/<w:pgNumType w:fmt="lowerRoman"\/>/.test(d.doc) && /<w:pgSz w:w="8391" w:h="11906"\/>/.test(d.doc), "A5 용지·쪽 번호 로마 숫자");
  const numIds = [...d.doc.matchAll(/<w:numId w:val="(\d+)"\/>/g)].map((m) => m[1]);
  ok(numIds.length === 4 && numIds[0] === numIds[1] && numIds[2] === numIds[0] && numIds[3] !== numIds[0] && /<w:startOverride w:val="5"\/>/.test(d.num) && /<w:numFmt w:val="ganada"\/>/.test(d.num), `목록 이어 매기기·5부터 다시·가나다 (${numIds.join(",")})`);
  ok(/<w:ind w:left="623" w:hanging="340"\/>/.test(d.num), "옛 방식 목록 들여쓰기(space-before·min-label-width)");
  ok(/<w:tbl>[^]*<w:tc>[^]*<w:tbl>[^]*<\/w:tbl><w:p\/><\/w:tc>/.test(d.doc) && /<w:tblInd w:w="567"/.test(d.doc), "표 안의 표(뒤에 빈 문단)·표 들여쓰기");
  ok(!/지운 글/.test(d.doc) && r.warnings.some((w) => /변경 내용/.test(w)), "변경 추적 기록은 빼고 경고");
  ok(/漢字/.test(d.doc) && r.warnings.some((w) => /루비/.test(w)), "루비는 바탕 글 + 경고");
  ok(/도형 속 글/.test(d.doc) && r.warnings.some((w) => /도형/.test(w)), "도형 속 글은 문단으로 + 경고");
  ok(/&amp;&lt;특수&gt; 문자 😀 끝/.test(d.doc), "특수 문자·이모지 그대로");
  let bad = 0; try { await conv(new TextEncoder().encode("hello")); } catch { bad++; } try { await conv(new Uint8Array([80, 75, 3, 4, 0, 0])); } catch { bad++; }
  ok(bad === 2, "ODF 가 아닌 바이트는 오류로 알림");
}

// ③ LibreOffice 로 PDF: 원본 odt ↔ 결과 docx
const pdfText = (p) => execFileSync("pdftotext", ["-layout", p, "-"]).toString();
const pages = (p) => +(/Pages:\s+(\d+)/.exec(execFileSync("pdfinfo", [p]).toString())[1]);
if (have("soffice") && have("pdftotext")) {
  console.log("\n── LibreOffice PDF 비교");
  for (const f of ["t.odt", "odt-rich.odt"]) fs.copyFileSync(S(f), path.join(TMP, f));
  soffice(["--convert-to", "pdf", "t.odt", "odt-rich.odt", "t.conv.docx", "odt-rich.conv.docx"], TMP);
  for (const b of ["t", "odt-rich"]) {
    const a = path.join(TMP, b + ".pdf"), c = path.join(TMP, b + ".conv.pdf");
    const pa = pages(a), pc = pages(c);
    ok(pa === pc, `${b}: 쪽 수 원본 ${pa} ↔ 변환 ${pc}`);
    // 글자 비교: 글자 주머니(공백 빼고) 겹침 비율
    const ta = norm(pdfText(a)), tc = norm(pdfText(c));
    const bag = (s) => { const m = new Map(); for (const ch of s) m.set(ch, (m.get(ch) || 0) + 1); return m; };
    const A = bag(ta), C = bag(tc); let common = 0; for (const [k, v] of A) common += Math.min(v, C.get(k) || 0);
    const sim = (2 * common) / (ta.length + tc.length);
    ok(sim > 0.98, `${b}: PDF 글자 일치 ${(sim * 100).toFixed(2)}% (원본 ${ta.length}자 · 변환 ${tc.length}자)`);
    fs.copyFileSync(a, path.join(OUT, `conv-odt-${b}-orig.pdf`)); fs.copyFileSync(c, path.join(OUT, `conv-odt-${b}-conv.pdf`));
    execFileSync("pdftoppm", ["-png", "-r", "70", "-f", "1", "-l", "1", a, path.join(TMP, b + "-lo")]);
  }
} else console.log("(LibreOffice·pdftotext 가 없어 ③ 은 건너뜀)");

// ④ 우리 docx 편집기로 열기
console.log("\n── 편집기로 열기");
for (const [f, word] of [["_conv-t.docx", "솔숲 도서관 운영 보고서"], ["_conv-odt-rich.docx", "솔바람 공방 안내서"]]) {
  const t = await open(f); const p = t.page; await p.waitForTimeout(1500);
  const msgs = await t.msgs();
  ok(!msgs.some((m) => /열기 실패/.test(m.msg || "")), `${f}: 열기 성공`);
  ok(t.errors.length === 0, `${f}: 페이지 오류 0 ${t.errors.slice(0, 2).join(" | ")}`);
  ok(t.external.length === 0, `${f}: 바깥 요청 0 ${t.external.slice(0, 3).join(" ")}`);
  const vis = await p.getByText(word).first().isVisible().catch(() => false);
  ok(vis, `${f}: 「${word}」 글자가 보임`);
  const nPages = await p.locator(".layout-page").count();
  ok(nPages >= 1, `${f}: 편집기 쪽 ${nPages}쪽`);
  if (f === "_conv-odt-rich.docx") {
    ok(await p.locator(".layout-page img").count() >= 2, "편집기: 그림 2개 이상 보임");
    ok(await p.locator(".layout-page table td, .layout-page [class*='table'] [class*='cell']").count() >= 16, "편집기: 표 보임");
  }
  const shot = path.join(OUT, `conv-odt-${f.replace(/^_conv-|\.docx$/g, "")}.png`);
  await p.screenshot({ path: shot }); console.log("    스크린숏", path.relative(ROOT, shot));
  // 원본(LibreOffice 로 그린 odt 1쪽)과 나란히
  const b = f === "_conv-t.docx" ? "t" : "odt-rich";
  const lo = fs.readdirSync(TMP).find((x) => x.startsWith(b + "-lo") && x.endsWith(".png"));
  if (lo) {
    const ours = fs.readFileSync(shot).toString("base64"); const orig = fs.readFileSync(path.join(TMP, lo)).toString("base64");
    const pg = await t.browser.newPage({ viewport: { width: 2000, height: 950 } });
    await pg.setContent(`<body style="margin:0;display:flex;gap:8px;background:#888;font:14px sans-serif"><figure style="margin:0"><figcaption style="color:#fff">원본(LibreOffice 렌더)</figcaption><img style="height:900px" src="data:image/png;base64,${orig}"></figure><figure style="margin:0"><figcaption style="color:#fff">변환 docx(우리 편집기)</figcaption><img style="height:900px" src="data:image/png;base64,${ours}"></figure></body>`);
    const sbs = path.join(OUT, `conv-odt-${b}-side.png`); await pg.screenshot({ path: sbs, fullPage: true }); console.log("    나란히", path.relative(ROOT, sbs));
  }
  await t.close();
}
stop();

// ⑤ 큰 문서(약 200쪽)
if (have("soffice") && !process.env.SKIP_BIG) {
  console.log("\n── 큰 문서");
  const big = S("_big200.odt");
  if (!fs.existsSync(big)) {
    if (!fs.existsSync(S("big200.docx"))) execFileSync("node", [path.join(HERE, "gen/make-big.mjs")], { stdio: "inherit" });
    fs.copyFileSync(S("big200.docx"), path.join(TMP, "big200.docx")); soffice(["--convert-to", "odt", "big200.docx"], TMP); fs.copyFileSync(path.join(TMP, "big200.odt"), big);
  }
  const src = fs.readFileSync(big);
  const t0 = performance.now(); const r = await conv(new Uint8Array(src)); const ms = performance.now() - t0;
  fs.writeFileSync(path.join(TMP, "big.conv.docx"), r.bytes);
  soffice(["--convert-to", "pdf", "big.conv.docx"], TMP);
  const np = pages(path.join(TMP, "big.conv.pdf"));
  ok(ms < 10000, `큰 문서 ${(src.length / 1024).toFixed(0)}KB odt → docx ${(r.bytes.length / 1024).toFixed(0)}KB, ${np}쪽, ${ms.toFixed(0)}ms`);
  const chk = await checkDocx(Buffer.from(r.bytes), { xsd: false }); ok(chk.errors.length === 0, `큰 문서 ooxml-check 오류 0 ${chk.errors.slice(0, 3).join(" | ")}`);
}

fs.rmSync(TMP, { recursive: true, force: true });
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
