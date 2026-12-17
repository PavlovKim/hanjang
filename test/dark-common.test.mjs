// 어두운 화면 — 공통(마크다운 · zip · pdf 설정 전달): 도구 줄·종이 밝기 단추·밝은 바탕 없음
import { open, stop } from "./lib.mjs"; import { darkAudit } from "./dark-lib.mjs";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
for (const f of ["t.md", "t.zip"]) {
  for (const q of ["&dark=1", "&dark=1&paper=0", ""]) {
    const t = await open(f, { query: q }); await t.page.waitForTimeout(800);
    const cls = await t.page.evaluate(() => document.body.className);
    const btn = await t.page.evaluate(() => { const b = document.querySelector(".fx-paperbtn"); return b && !b.hidden ? b.textContent : null; });
    if (q) {
      ok(/fx-dark/.test(cls), `${f}${q} body.fx-dark`);
      ok(!!btn, `${f}${q} 종이 밝기 단추 보임 (${btn})`);
      const a = await darkAudit(t.page, { skip: f === "t.md" ? [".mdroot"] : q.includes("paper=0") ? ["table.ziplist", ".zippre"] : [] });
      ok(a.bright.length === 0, `${f}${q} 밝은 바탕 없음 ${a.bright.slice(0, 3).join(" | ")}`);
      ok(a.lowContrast.length === 0, `${f}${q} 글자 대비 ${a.lowContrast.slice(0, 3).join(" | ")}`);
      if (f === "t.md") {
        const bg = await t.page.evaluate(() => getComputedStyle(document.querySelector(".mdroot")).backgroundColor);
        ok(q.includes("paper=0") ? bg === "rgb(255, 255, 255)" : bg !== "rgb(255, 255, 255)", `${f}${q} 마크다운 종이 ${bg}`);
      }
      if (f === "t.zip" && q) {
        const bg = await t.page.evaluate(() => getComputedStyle(document.querySelector("table.ziplist")).backgroundColor);
        ok(q.includes("paper=0") ? bg === "rgb(255, 255, 255)" : bg !== "rgb(255, 255, 255)", `${f}${q} zip 목록 종이 ${bg}`);
      }
      // 단추로 종이 밝기 바꾸기 → 확장에 알림
      await t.page.click(".fx-paperbtn");
      const m = await t.page.evaluate(() => window.__msgs.filter((x) => x.type === "darkPaper").pop());
      ok(m && m.on === q.includes("paper=0"), `${f}${q} 단추 → darkPaper ${m && m.on}`);
    } else {
      ok(!/fx-dark/.test(cls) && !btn, `${f} 밝은 화면 그대로(단추 숨김)`);
    }
    // 테마 메시지로 바로 바뀜
    await t.page.evaluate(() => window.postMessage({ type: "theme", theme: { dark: true, vsDark: false, paper: true } }, "*")); await t.page.waitForTimeout(100);
    ok(await t.page.evaluate(() => document.body.classList.contains("fx-dark") && document.body.classList.contains("fx-dark-paper") && !document.body.classList.contains("fx-vsdark")), `${f}${q} theme 메시지로 어둡게`);
    ok(t.external.length === 0 && t.errors.length === 0, `${f}${q} 바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
    await t.close();
  }
}
stop();
console.log(`통과 ${pass} 실패 ${fail}`); process.exit(fail ? 1 : 0);
