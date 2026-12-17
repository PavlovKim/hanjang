// 맞춤법 시료: t.docx 첫 문단 뒤에 틀린 영어·한국어 문장을 넣어 samples/spell.docx 를 만든다
import JSZip from "../../build/node_modules/jszip/lib/index.js";
JSZip.defaults.date = new Date(Date.UTC(2026, 0, 1));   // 견본을 다시 만들어도 바이트가 같게(zip 안 시각 고정)
import fs from "node:fs";
const z = await JSZip.loadAsync(fs.readFileSync(new URL("../samples/t.docx", import.meta.url)));
let x = await z.file("word/document.xml").async("string");
const i = x.indexOf("</w:p>", x.indexOf("2026-09-07")) + 6;
const p = (t) => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
x = x.slice(0, i) + p("This sentense has a recieve mistake, but NASA and https://example.com/abc are fine.") + p("오늘 회의가 몇일인지 모르겠다. 금새 끝났다. 내일 할께요.") + p("학생으로써 할수있는 일을 했다. 카드 결재 금액을 확인했다.") + x.slice(i);
z.file("word/document.xml", x);
fs.writeFileSync(new URL("../samples/spell.docx", import.meta.url), await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
