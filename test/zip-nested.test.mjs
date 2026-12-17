// zip 안의 zip: 누르면 안으로 들어가고, 경로 줄로 되돌아온다
//   node test/zip-nested.test.mjs
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url"; import { createRequire } from "node:module";
import { open, stop } from "./lib.mjs";
const HERE = path.dirname(fileURLToPath(import.meta.url)), require = createRequire(import.meta.url);
const JSZip = require(fs.existsSync(path.join(HERE, "../ext/media/jszip.min.js")) ? "../ext/media/jszip.min.js" : "../ext/media/lib/jszip.min.js");
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
// 세 겹: 바깥.zip ⊃ 가운데.zip ⊃ 안쪽.zip
const z3 = new JSZip(); z3.file("깊은/맨안.txt", "맨 안쪽 글");
const z2 = new JSZip(); z2.file("가운데.txt", "가운데 글"); z2.file("안쪽.zip", await z3.generateAsync({ type: "uint8array" }));
const z1 = new JSZip(); z1.file("바깥.txt", "바깥 글"); z1.file("묶음/가운데.zip", await z2.generateAsync({ type: "uint8array" }));
const F = "_x.nest.zip", FP = path.join(HERE, "samples", F);
fs.writeFileSync(FP, await z1.generateAsync({ type: "uint8array" }));
try {
  const t = await open(F); const P = t.page; await P.waitForTimeout(600);
  const names = () => P.$$eval("table.ziplist td.zname b", (bs) => bs.map((b) => b.textContent));
  ok(JSON.stringify(await names()) === JSON.stringify(["가운데.zip", "바깥.txt"]), "바깥 목록 " + await names());
  ok(await P.$eval(".zipcrumb", (c) => c.hidden), "맨 바깥에선 경로 줄 숨김");
  await P.click("text=가운데.zip"); await P.waitForTimeout(300);
  ok(JSON.stringify(await names()) === JSON.stringify(["가운데.txt", "안쪽.zip"]), "가운데 목록 " + await names());
  ok((await P.textContent(".zipcrumb")).includes("가운데.zip"), "경로 줄: " + await P.textContent(".zipcrumb"));
  await P.click("text=안쪽.zip"); await P.waitForTimeout(300);
  ok(JSON.stringify(await names()) === JSON.stringify(["맨안.txt"]), "맨 안 목록 " + await names());
  await P.click("text=맨안.txt"); await P.waitForTimeout(300);
  ok((await P.textContent(".zippre")).includes("맨 안쪽 글"), "맨 안 글 미리 보기");
  ok((await P.textContent("#status")).includes("안쪽.zip"), "상태 줄: " + await P.textContent("#status"));
  await P.click(".zipcrumb a >> nth=0"); await P.waitForTimeout(300);
  ok(JSON.stringify(await names()) === JSON.stringify(["가운데.zip", "바깥.txt"]), "경로 줄로 맨 바깥 복귀");
  ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
  await t.close();
} finally { fs.unlinkSync(FP); stop(); }
console.log(`통과 ${pass} 실패 ${fail}`); process.exit(fail ? 1 : 0);
