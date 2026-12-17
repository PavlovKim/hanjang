// 빈 hwp·hwpx 틀 다시 만들기: node test/hwp-blank.mjs → ext/media/templates/blank.hwp(x) (rhwp createBlankDocument → export)
import { open, stop } from "./lib.mjs";
import fs from "node:fs";
const t = await open("t.hwpx");
const r = await t.page.evaluate(async () => {
  const m = await import("/ext/media/lib/rhwp/rhwp.js");
  const d = m.HwpDocument.createEmpty(); const info = d.createBlankDocument();
  const z = (doc2) => { try { return doc2.getObjects(); } catch (e) { return e.message; } };
  return { info, hwp: Array.from(d.exportHwp()), hwpx: Array.from(d.exportHwpx()), pages: d.pageCount(), pc: d.getParagraphCount(0), objs: z(d), cp: d.getCharPropertiesAt(0,0,0) };
});
console.log(r.info, r.pages, r.pc, r.objs, r.cp.slice(0, 120), r.hwp.length, r.hwpx.length);
fs.mkdirSync("ext/media/templates", { recursive: true });
fs.writeFileSync("ext/media/templates/blank.hwp", Buffer.from(r.hwp));
fs.writeFileSync("ext/media/templates/blank.hwpx", Buffer.from(r.hwpx));
console.log("errors:", t.errors.join("\n"));
await t.close(); stop();
