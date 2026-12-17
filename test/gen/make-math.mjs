// 수식 시료: t.docx 에 Word 가 저장하는 모양의 OMML(문장 속 수식·가운데 수식·적분·행렬)을 끼워 samples/math.docx 를 만든다
import JSZip from "../../build/node_modules/jszip/lib/index.js";
JSZip.defaults.date = new Date(Date.UTC(2026, 0, 1));   // 견본을 다시 만들어도 바이트가 같게(zip 안 시각 고정)
import fs from "node:fs";
const R = (t, sty) => `<m:r>${sty ? `<m:rPr><m:sty m:val="${sty}"/></m:rPr>` : ""}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>${t}</m:t></m:r>`;
const CP = '<m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr></m:ctrlPr>';
const quad = `<m:oMathPara><m:oMath>${R("x")}${R("=")}<m:f><m:fPr>${CP}</m:fPr><m:num>${R("-b±")}<m:rad><m:radPr><m:degHide m:val="1"/>${CP}</m:radPr><m:deg/><m:e><m:sSup><m:sSupPr>${CP}</m:sSupPr><m:e>${R("b")}</m:e><m:sup>${R("2")}</m:sup></m:sSup>${R("-4ac")}</m:e></m:rad></m:num><m:den>${R("2a")}</m:den></m:f></m:oMath></m:oMathPara>`;
const integ = `<m:oMathPara><m:oMath><m:nary><m:naryPr><m:limLoc m:val="subSup"/>${CP}</m:naryPr><m:sub>${R("0")}</m:sub><m:sup>${R("1")}</m:sup><m:e>${R("f")}<m:d><m:dPr>${CP}</m:dPr><m:e>${R("x")}</m:e></m:d>${R("dx")}</m:e></m:nary>${R("=")}<m:d><m:dPr>${CP}</m:dPr><m:e><m:m><m:mr><m:e>${R("1")}</m:e><m:e>${R("2")}</m:e></m:mr><m:mr><m:e>${R("3")}</m:e><m:e>${R("4")}</m:e></m:mr></m:m></m:e></m:d></m:oMath></m:oMathPara>`;
const inline = `<m:oMath><m:sSup><m:sSupPr>${CP}</m:sSupPr><m:e>${R("E")}</m:e><m:sup>${R("2")}</m:sup></m:sSup>${R("=m")}<m:sSup><m:sSupPr>${CP}</m:sSupPr><m:e>${R("c")}</m:e><m:sup>${R("4")}</m:sup></m:sSup></m:oMath>`;
const z = await JSZip.loadAsync(fs.readFileSync(new URL("../samples/t.docx", import.meta.url)));
let x = await z.file("word/document.xml").async("string");
if (!/xmlns:m=/.test(x.slice(0, 3000))) x = x.replace("<w:document ", '<w:document xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ');
const i = x.indexOf("</w:p>", x.indexOf("2026-09-07")) + 6;
const paras = `<w:p><w:r><w:t xml:space="preserve">문장 속 수식 </w:t></w:r>${inline}<w:r><w:t xml:space="preserve"> 이 보여야 한다.</w:t></w:r></w:p>` +
  `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${quad}</w:p><w:p>${integ}</w:p>`;
x = x.slice(0, i) + paras + x.slice(i);
z.file("word/document.xml", x);
fs.writeFileSync(new URL("../samples/math.docx", import.meta.url), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
console.log("samples/math.docx 만듦");
