// 변형 형식 견본: 기존 공개 견본(t.docx · t.xlsx · macro.xlsm · t.pptx · t.hwp)에서 형식 표시만 바꿔 만든다.
//   dotx · docm · xltx · xltm · potx · pptm · ppsx · hwt · tsv · ods(LibreOffice 로)   node test/gen/make-variant-samples.mjs
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process"; import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const JSZip = require("../../build/node_modules/jszip");
const S = path.resolve(path.dirname(new URL(import.meta.url).pathname), "../samples");
const OXM = "application/vnd.openxmlformats-officedocument.", MSM = "application/vnd.ms-";
const CT = { docx: OXM + "wordprocessingml.document.main+xml", dotx: OXM + "wordprocessingml.template.main+xml", docm: MSM + "word.document.macroEnabled.main+xml",
  xlsx: OXM + "spreadsheetml.sheet.main+xml", xltx: OXM + "spreadsheetml.template.main+xml", xlsm: MSM + "excel.sheet.macroEnabled.main+xml", xltm: MSM + "excel.template.macroEnabled.main+xml",
  pptx: OXM + "presentationml.presentation.main+xml", potx: OXM + "presentationml.template.main+xml", pptm: MSM + "powerpoint.presentation.macroEnabled.main+xml", ppsx: OXM + "presentationml.slideshow.main+xml" };
const fakeVba = () => { const b = Buffer.alloc(1536); for (let i = 0; i < b.length; i++) b[i] = (i * 37 + 11) & 255; b.write("HanjangFakeVBA", 0); return b; };
async function variant(src, from, to, vbaDir) {
  const z = await JSZip.loadAsync(fs.readFileSync(path.join(S, src)));
  let ct = await z.file("[Content_Types].xml").async("string"); ct = ct.split(CT[from]).join(CT[to]);
  if (vbaDir) {   // 가짜 매크로(보존 확인용 바이트, 실제 VBA 아님)
    z.file(vbaDir + "/vbaProject.bin", fakeVba());
    const main = vbaDir === "word" ? "word/_rels/document.xml.rels" : "ppt/_rels/presentation.xml.rels";
    z.file(main, (await z.file(main).async("string")).replace("</Relationships>", `<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`));
    if (!/Extension="bin"/.test(ct)) ct = ct.replace("</Types>", `<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`);
  }
  z.file("[Content_Types].xml", ct);
  fs.writeFileSync(path.join(S, "t." + to), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("t." + to);
}
await variant("t.docx", "docx", "dotx"); await variant("t.docx", "docx", "docm", "word");
await variant("t.xlsx", "xlsx", "xltx"); await variant("macro.xlsm", "xlsm", "xltm");
await variant("t.pptx", "pptx", "potx"); await variant("t.pptx", "pptx", "pptm", "ppt"); await variant("t.pptx", "pptx", "ppsx");
fs.copyFileSync(path.join(S, "t.hwp"), path.join(S, "t.hwt")); console.log("t.hwt");
fs.writeFileSync(path.join(S, "t.tsv"), "품목\t수량\t단가\t금액\n사과\t3\t1200\t=B2*C2\n배, 큰 것\t2\t2500\t=B3*C3\n귤\t10\t300\t=B4*C4\n");
console.log("t.tsv");
const prof = "file:///tmp/claude-1000/lo-variant";
execFileSync("soffice", [`-env:UserInstallation=${prof}`, "--headless", "--convert-to", "ods", "--outdir", S, path.join(S, "t.xlsx")], { stdio: "ignore", timeout: 120000 });
console.log("t.ods", fs.statSync(path.join(S, "t.ods")).size);
