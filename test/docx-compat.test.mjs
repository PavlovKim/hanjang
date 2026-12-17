// docx Word 호환성 시험: 시료·편집기 저장본을 ooxml-check 로 검사하고, 일부러 망가뜨린 docx 를 검사기가 잡는지 본다.
//   node test/docx-compat.test.mjs        (LibreOffice 변환을 빼려면 NO_LO=1)
import JSZip from "../build/node_modules/jszip/lib/index.js";
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url";
import { checkDocx, toolsReady } from "./ooxml-check.mjs";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const show = (r, n = 8) => [...r.errors.slice(0, n).map((e) => "    오류: " + e), ...r.warnings.slice(0, n).map((w) => "    경고: " + w)].join("\n");

ok(toolsReady(), "XSD 도구 준비됨(test/ooxml-tools/.venv · xsd/all.xsd)");

// 1. 시료
const samples = fs.readdirSync(path.join(HERE, "samples")).filter((f) => f.endsWith(".docx")).sort();
for (const f of samples) {
  const r = await checkDocx(path.join(HERE, "samples", f), { pydocx: true });
  ok(r.errors.length === 0, `시료 ${f}: 오류 0 (오류 ${r.errors.length}, 경고 ${r.warnings.length}, XSD ${r.info.xsd?.validated ?? 0}파트)`);
  if (r.errors.length || r.warnings.length) console.log(show(r));
  ok(r.info.pydocx?.ok, `시료 ${f}: python-docx 로 열림 (문단 ${r.info.pydocx?.paragraphs}, 표 ${r.info.pydocx?.tables})`);
}

// 2. 편집기 저장본(다른 시험이 만든 것)
const SAVED = ["docx-edit.docx", "docx-shape.docx", "docx-chart.docx", "docx-arrow.docx", "docx-arrow2.docx", "docx-pagesetup.docx", "docx-math.docx", "docx-spell.docx", "docx-features.docx", "docx-big.docx", "docx-ai.docx", "docx-shapetext.docx", "docx-picture.docx", "docx-word.docx"];
for (const f of SAVED) {
  const p = path.join(HERE, "out", f);
  if (!fs.existsSync(p)) { console.log(`없음 out/${f} — 건너뜀(먼저 해당 시험을 돌릴 것)`); continue; }
  const r = await checkDocx(p, { pydocx: true });
  ok(r.errors.length === 0, `저장본 ${f}: 오류 0 (오류 ${r.errors.length}, 경고 ${r.warnings.length})`);
  if (r.errors.length || r.warnings.length) console.log(show(r, 20));
  ok(r.info.pydocx?.ok, `저장본 ${f}: python-docx 로 열림 (문단 ${r.info.pydocx?.paragraphs}, 표 ${r.info.pydocx?.tables})`);
}

// 3. 일부러 망가뜨린 docx — 검사기 자체 시험
const base = fs.readFileSync(path.join(HERE, "samples", "t.docx"));
const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==", "base64");
const pic = (id, rid) => `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="9525" cy="9525"/><wp:docPr id="${id}" name="그림 ${id}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="p${id}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
async function mutate(fn) {
  const z = await JSZip.loadAsync(base);
  const get = (n) => z.file(n).async("string");
  await fn(z, get);
  return z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
const addPara = (doc, inner) => doc.replace(/<w:body>/, `<w:body><w:p>${inner}</w:p>`);
const addImageRel = async (z, get, rid, ct = true) => {
  z.file("word/media/fx_test.png", PNG);
  z.file("word/_rels/document.xml.rels", (await get("word/_rels/document.xml.rels")).replace("</Relationships>", `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fx_test.png"/></Relationships>`));
  if (ct) { const c = await get("[Content_Types].xml"); if (!/Extension="png"/i.test(c)) z.file("[Content_Types].xml", c.replace("<Default ", '<Default Extension="png" ContentType="image/png"/><Default ')); }
};
const cases = [
  ["순서 뒤바뀐 rPr(rFonts 를 맨 뒤로)", /w:rPr 자식 순서 틀림/, async (z, get) => {
    const d = await get("word/document.xml"); let done = false;
    z.file("word/document.xml", d.replace(/<w:r><w:rPr>(<w:rFonts[^>]*\/>)((?:(?!<\/w:rPr>).)+)<\/w:rPr>/, (all, f, rest) => { done = true; return `<w:r><w:rPr>${rest}${f}</w:rPr>`; }));
    if (!done) throw new Error("rPr 를 못 찾음");
  }],
  ["없는 r:embed", /r:embed="rIdNope" 가 word\/_rels\/document\.xml\.rels 에 없음/, async (z, get) => {
    z.file("word/document.xml", addPara(await get("word/document.xml"), pic(9001, "rIdNope")));
  }],
  ["겹친 docPr id", /wp:docPr id 중복: 9002/, async (z, get) => {
    await addImageRel(z, get, "rIdFx1");
    z.file("word/document.xml", addPara(await get("word/document.xml"), pic(9002, "rIdFx1") + pic(9002, "rIdFx1")));
  }],
  ["콘텐츠 형식 빠진 파트(png Default 없음)", /콘텐츠 형식이 없는 파트.*fx_test\.png/, async (z, get) => {
    await addImageRel(z, get, "rIdFx2", false);
    const c = await get("[Content_Types].xml"); z.file("[Content_Types].xml", c.replace(/<Default Extension="png"[^>]*\/>/i, ""));
    z.file("word/document.xml", addPara(await get("word/document.xml"), pic(9003, "rIdFx2")));
  }],
  ["Override 가 없는 파트를 가리킴", /Override 가 없는 파트를 가리킴/, async (z, get) => {
    const c = await get("[Content_Types].xml"); z.file("[Content_Types].xml", c.replace("</Types>", '<Override PartName="/word/nothere.xml" ContentType="application/xml"/></Types>'));
  }],
  ["문단 없는 표 칸(w:tc)", /w:tc 에 문단\(w:p\)이 하나도 없음/, async (z, get) => {
    const d = await get("word/document.xml"); z.file("word/document.xml", d.replace(/(<w:tc>(?:(?!<\/w:tc>).)*?<\/w:tcPr>)(?:(?!<\/w:tc>).)*<\/w:tc>/, "$1</w:tc>"));
  }],
  ["선언 안 된 mc:Ignorable 접두사", /mc:Ignorable 에 적힌 접두사 zz/, async (z, get) => {
    const d = await get("word/document.xml"); z.file("word/document.xml", d.replace(/mc:Ignorable="/, 'mc:Ignorable="zz '));
  }],
  ["닫히지 않은 태그(XML 깨짐)", /XML 이 잘 짜이지 않음/, async (z, get) => {
    const d = await get("word/document.xml"); z.file("word/document.xml", d.replace("</w:body>", "<w:p></w:body>"));
  }],
  ["없는 각주 참조", /footnoteReference id 777 가 footnotes\.xml 에 없음/, async (z, get) => {
    z.file("word/document.xml", addPara(await get("word/document.xml"), '<w:r><w:footnoteReference w:id="777"/></w:r>'));
  }],
  ["sectPr 안 순서(pgMar 가 pgSz 앞)", /w:sectPr 자식 순서 틀림/, async (z, get) => {
    const d = await get("word/document.xml"); z.file("word/document.xml", d.replace(/(<w:pgSz[^>]*\/>)(<w:pgMar[^>]*\/>)/, "$2$1"));
  }],
  ["관계 Target 파트 없음", /관계 Target 파트가 없음/, async (z) => { z.remove("word/footer1.xml"); }],
  ["wp:anchor 필수 속성 빠짐", /wp:anchor 에 필수 속성 behindDoc/, async (z, get) => {
    await addImageRel(z, get, "rIdFx3");
    const a = pic(9004, "rIdFx3").replace(/<wp:inline[^>]*>/, '<wp:anchor simplePos="0" relativeHeight="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>').replace("<wp:docPr", "<wp:wrapNone/><wp:docPr").replace("</wp:inline>", "</wp:anchor>");
    z.file("word/document.xml", addPara(await get("word/document.xml"), a));
  }],
];
for (const [name, re, fn] of cases) {
  let r; try { r = await checkDocx(await mutate(fn)); } catch (e) { ok(false, `망가뜨린 docx [${name}] 만들기 실패: ${e.message}`); continue; }
  const hit = r.errors.find((e) => re.test(e));
  ok(!!hit, `망가뜨린 docx [${name}] 검출${hit ? ": " + hit.slice(0, 140) : " 못 함 — 오류: " + r.errors.slice(0, 3).join(" | ")}`);
}
// 깨끗하게 그림을 넣은 것은 통과해야 함(검사기가 과하게 잡지 않는지)
{ const r = await checkDocx(await mutate(async (z, get) => { await addImageRel(z, get, "rIdFx9"); z.file("word/document.xml", addPara(await get("word/document.xml"), pic(9010, "rIdFx9"))); }));
  ok(r.errors.length === 0, `올바르게 그림을 넣은 docx 는 오류 0${r.errors.length ? ": " + r.errors.slice(0, 3).join(" | ") : ""}`); }

// 4. LibreOffice PDF 변환(순서대로, 따로 프로필)
if (process.env.NO_LO) console.log("NO_LO — LibreOffice 변환 건너뜀");
else {
  const list = [...samples.map((f) => path.join(HERE, "samples", f)), ...SAVED.map((f) => path.join(HERE, "out", f)).filter((p) => fs.existsSync(p))];
  for (const p of list) {
    const r = await checkDocx(p, { xsd: false, lo: true });
    const lo = r.info.lo;
    ok(lo && lo.pages > 0 && lo.chars > 0, `LibreOffice PDF 변환 ${path.relative(HERE, p)}: ${lo ? `${lo.pages}쪽 ${lo.chars}자` : r.errors.filter((e) => /LibreOffice/.test(e)).join(" | ")}`);
  }
}
