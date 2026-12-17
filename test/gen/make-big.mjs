// 큰 문서 시료: t.docx 본문(5쪽)을 40번 되풀이해 약 200쪽짜리 samples/big200.docx 를 만든다
import JSZip from "../../build/node_modules/jszip/lib/index.js";
import fs from "node:fs";
const N = +(process.argv[2] || 40);
const z = await JSZip.loadAsync(fs.readFileSync(new URL("../samples/t.docx", import.meta.url)));
let x = await z.file("word/document.xml").async("string");
const a = x.indexOf("<w:body>") + 8, b = x.lastIndexOf("<w:sectPr");
let body = x.slice(a, b);
body = body.replace(/\sw14:paraId="[^"]*"/g, "").replace(/\sw14:textId="[^"]*"/g, "");
let all = "";
for (let i = 0; i < N; i++) all += body.replace(/(<w:bookmark(?:Start|End)\b[^>]*w:id=")(\d+)"/g, (m, p, id) => `${p}${+id + i * 1000}"`).replace(/(w:name=")([^"]+)"/g, (m, p, n) => (m.includes("_") || true) && p === 'w:name="' ? `${p}${n}${i ? "_" + i : ""}"` : m) + `<w:p><w:r><w:t>— ${i + 1}번째 묶음 끝 —</w:t></w:r></w:p>`;
x = x.slice(0, a) + all + x.slice(b);
z.file("word/document.xml", x);
fs.writeFileSync(new URL("../samples/big200.docx", import.meta.url), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
console.log("samples/big200.docx", (fs.statSync(new URL("../samples/big200.docx", import.meta.url)).size / 1024 | 0) + "KB");
