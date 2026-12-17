// node test/smoke.mjs t.xlsx [out.png] — 열어서 화면 찍고 기록 출력
import { open, stop } from "./lib.mjs";
const f = process.argv[2], out = process.argv[3] || `out/${f}.png`;
const t = await open(f); await t.page.waitForTimeout(1500); await t.shot(out);
console.log("logs:", (await t.msgs()).filter((m) => m.type === "log").map((m) => m.msg).join("\n  "));
console.log("errors:", t.errors.join("\n")); console.log("external:", t.external.join("\n"));
await t.close(); stop();
