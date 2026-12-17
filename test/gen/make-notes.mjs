// 각주 시료: t.docx 에 각주 하나(footnotes.xml·관계·콘텐츠 형식·참조)를 넣어 samples/notes.docx 를 만든다
import JSZip from "../../build/node_modules/jszip/lib/index.js";
import fs from "node:fs";
const z = await JSZip.loadAsync(fs.readFileSync(new URL("../samples/t.docx", import.meta.url)));
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
z.file("word/footnotes.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> 기존 각주 내용입니다.</w:t></w:r></w:p></w:footnote></w:footnotes>`);
let rels = await z.file("word/_rels/document.xml.rels").async("string");
if (!rels.includes("relationships/footnotes\"")) rels = rels.replace("</Relationships>", '<Relationship Id="rIdFn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>');
z.file("word/_rels/document.xml.rels", rels);
let ct = await z.file("[Content_Types].xml").async("string");
if (!ct.includes('PartName="/word/footnotes.xml"')) ct = ct.replace("</Types>", '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>');
z.file("[Content_Types].xml", ct);
let x = await z.file("word/document.xml").async("string");
x = x.replace(/(2026-09-07<\/w:t><\/w:r>)/, '$1<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>');
z.file("word/document.xml", x);
fs.writeFileSync(new URL("../samples/notes.docx", import.meta.url), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
