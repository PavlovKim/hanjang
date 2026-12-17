// node test/pptx-shot.mjs <파일> [슬라이드번호...] — 편집기 화면을 찍어 out/pptx-shot/ 에 남긴다
import { open, stop } from "./lib.mjs";
const f = process.argv[2] || "t.pptx"; const which = process.argv.slice(3).map(Number);
const t = await open(f, { width: 1600, height: 1000 });
const n = await t.page.evaluate(() => window.__fraxgenState() && window.__fraxgenState().api.count);
console.log("slides", n);
const list = which.length ? which : Array.from({ length: n }, (_, i) => i + 1);
for (const i of list) { await t.page.evaluate((i) => window.__fraxgenState().api.go(i - 1), i); await t.page.waitForTimeout(400); await t.shot(`out/pptx-shot/${f}-${i}.png`); }
console.log("errors:", t.errors.join("\n")); console.log("external:", t.external.join("\n"));
console.log((await t.msgs()).filter((m) => m.type === "log" && /실패|error/i.test(m.msg)).map((m) => m.msg).join("\n"));
await t.close(); stop();
