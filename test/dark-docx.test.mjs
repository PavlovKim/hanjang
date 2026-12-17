// 어두운 화면 — docx: 라이브러리 colorMode(dark) 연결 · 종이 어둡게/밝게 · 메뉴·대화 상자 검사 · 실시간 전환 · PDF 는 흰 종이 · 보기 전용
import { open, stop } from "./lib.mjs"; import { darkAudit } from "./dark-lib.mjs";
import fs from "node:fs"; import { execFileSync } from "node:child_process";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
const SKIP = [".layout-page", ".fxsp-layer", '[data-testid="caret"]'];   // 종이(문서 내용)·커서는 검사 밖
const audit = async (t, label) => {
  const a = await darkAudit(t.page, { skip: SKIP });
  ok(a.bright.length === 0, `${label} 밝은 바탕 없음 ${a.bright.slice(0, 3).join(" | ")}`);
  ok(a.lowContrast.length === 0, `${label} 글자 대비 ${a.lowContrast.slice(0, 3).join(" | ")}`);
};
const state = (p) => p.evaluate(() => {
  const pg = document.querySelector(".layout-page"), cs = pg && getComputedStyle(pg);
  return { cls: document.body.className, epDark: !!document.querySelector(".ep-root.dark"), filter: cs && cs.filter, bg: cs && cs.backgroundColor, pages: document.querySelectorAll(".layout-page").length };
});
const pdfFirstPage = async (t, out) => {
  const p = t.page;
  await p.evaluate(() => { window.__pdfSent = null; window.__onMsg = (m) => { if (m.type === "exportPdf") { window.__pdfSent = Array.from(m.bytes instanceof Uint8Array ? m.bytes : new Uint8Array(m.bytes)); setTimeout(() => window.postMessage({ type: "exportPdfDone", ok: true, path: "/tmp/t.pdf" }, "*"), 10); } }; });
  await p.evaluate(() => globalThis.__fxDocxActions.exportPdf());
  await p.waitForFunction(() => window.__pdfSent, null, { timeout: 120000 });
  fs.writeFileSync(`test/out/${out}.pdf`, Buffer.from(await p.evaluate(() => window.__pdfSent)));
  execFileSync("pdftoppm", ["-png", "-r", "40", "-f", "1", "-l", "1", "-singlefile", `test/out/${out}.pdf`, `test/out/${out}`]);
  // 첫 쪽 바탕: 네 귀퉁이 근처 픽셀(ppm 으로 받아 읽는다)
  execFileSync("pdftoppm", ["-r", "20", "-f", "1", "-l", "1", "-singlefile", `test/out/${out}.pdf`, `test/out/${out}-px`]);
  const b = fs.readFileSync(`test/out/${out}-px.ppm`); const hdr = b.toString("latin1", 0, 40).split(/\s+/); const w = +hdr[1], h = +hdr[2];
  const off = b.length - w * h * 3, px = (x, y) => [...b.subarray(off + (y * w + x) * 3, off + (y * w + x) * 3 + 3)];
  fs.unlinkSync(`test/out/${out}-px.ppm`);
  return [px(2, 2), px(w - 3, 2), px(2, h - 3), px(w - 3, h - 3)];
};

for (const q of ["&dark=1", "&dark=1&paper=0", ""]) {
  const t = await open("t.docx", { query: q }); const p = t.page; await p.waitForTimeout(1500);
  const s = await state(p), tag = q || "(밝게)", paperDark = q === "&dark=1";
  if (q) {
    ok(/fx-dark/.test(s.cls) && s.epDark, `${tag} body.fx-dark + .ep-root.dark`);
    if (paperDark) ok(/invert/.test(s.filter), `${tag} 종이 어둡게(쪽 반전 ${s.filter})`);
    else ok(s.filter === "none" && s.bg === "rgb(255, 255, 255)", `${tag} 종이 밝게(반전 없음 ${s.filter}, 바탕 ${s.bg})`);
    await audit(t, `${tag} 첫 화면`);
    await p.screenshot({ path: `test/out/dark-docx${paperDark ? "" : "-paperlight"}.png` });
    // 덧붙인 펼침 메뉴(도구 ▾)
    await p.locator(".fxd-pop .fxd-btn", { hasText: "도구" }).first().click(); await p.waitForTimeout(200);
    ok(await p.locator(".fxd-menu").count() > 0, `${tag} 「도구」 메뉴 열림`);
    await audit(t, `${tag} 도구 메뉴`);
    if (paperDark) await p.screenshot({ path: "test/out/dark-docx-menu.png" });
    await p.keyboard.press("Escape"); await p.mouse.click(1380, 880); await p.waitForTimeout(150);
    // 도형 메뉴(아이콘 격자)
    await p.locator(".fxd-pop .fxd-btn", { hasText: "도형" }).first().click(); await p.waitForTimeout(200);
    await audit(t, `${tag} 도형 메뉴`);
    await p.mouse.click(1380, 880); await p.waitForTimeout(150);
    // 라이브러리 파일 메뉴
    await p.getByRole("button", { name: "파일", exact: true }).click(); await p.waitForTimeout(250);
    await audit(t, `${tag} 파일 메뉴`);
    await p.keyboard.press("Escape"); await p.mouse.click(1380, 880); await p.waitForTimeout(150);
    // 쪽 설정 대화 상자
    await p.evaluate(() => { globalThis.__fxOpenPageSetup && globalThis.__fxOpenPageSetup(); });   // 창이 닫힐 때까지 기다리는 약속은 받지 않는다 await p.waitForTimeout(300);
    ok(await p.locator(".fx-dlg").count() > 0, `${tag} 쪽 설정 대화 상자 열림`);
    await audit(t, `${tag} 쪽 설정`);
    if (paperDark) await p.screenshot({ path: "test/out/dark-docx-dialog.png" });
    await p.keyboard.press("Escape"); await p.waitForTimeout(150);
    // 오른쪽 클릭 메뉴(본문 위)
    await p.getByText("2026-09-07").first().click({ button: "right" }); await p.waitForTimeout(350);
    await audit(t, `${tag} 오른쪽 클릭 메뉴`);
    if (paperDark) await p.screenshot({ path: "test/out/dark-docx-context.png" });
    await p.keyboard.press("Escape"); await p.waitForTimeout(150);
    // PDF 는 어두운 화면에서도 흰 종이
    const corners = await pdfFirstPage(t, paperDark ? "dark-docx-export" : "dark-docx-export-paperlight");
    ok(corners.every((c) => c.every((v) => v >= 250)), `${tag} PDF 첫 쪽 바탕 흰색 ${JSON.stringify(corners)}`);
    ok(await p.evaluate(() => !!document.querySelector(".ep-root.dark")), `${tag} PDF 뒤에도 화면은 어두운 그대로`);
  } else {
    ok(!/fx-dark/.test(s.cls) && !s.epDark && s.filter === "none", `${tag} 밝은 화면 그대로`);
  }
  // 테마 메시지로 실시간 전환: 어둡게(종이 어둡게) → 밝게 → 어둡게(종이 밝게). 문서·쪽 수는 그대로
  const text0 = await p.evaluate(() => document.querySelector(".layout-page").textContent);
  const send = (th) => p.evaluate((th) => window.postMessage({ type: "theme", theme: th }, "*"), th).then(() => p.waitForTimeout(300));
  await send({ dark: true, vsDark: false, paper: true });
  let s2 = await state(p);
  ok(s2.epDark && /invert/.test(s2.filter), `${tag} → 어둡게(종이 어둡게) ${s2.filter}`);
  await audit(t, `${tag} → 어둡게(Dark Modern 기본색)`);
  await send({ dark: false, vsDark: false, paper: true });
  s2 = await state(p);
  ok(!s2.epDark && s2.filter === "none" && s2.bg === "rgb(255, 255, 255)", `${tag} → 밝게 ${s2.filter} ${s2.bg}`);
  await send({ dark: true, vsDark: true, paper: false });
  s2 = await state(p);
  ok(s2.epDark && s2.filter === "none" && s2.bg === "rgb(255, 255, 255)", `${tag} → 어둡게(종이 밝게) ${s2.filter} ${s2.bg}`);
  const text1 = await p.evaluate(() => document.querySelector(".layout-page").textContent);
  ok(text0 === text1 && s2.pages === s.pages, `${tag} 전환해도 문서 그대로 (쪽 ${s2.pages})`);
  ok(await t.dirtyCount() === 0, `${tag} 전환이 고침 표시를 내지 않음`);
  ok(t.external.length === 0 && t.errors.length === 0, `${tag} 바깥 요청·오류 없음 ${t.errors.slice(0, 1)} ${t.external.slice(0, 1)}`);
  await t.close();
}

// 보기 전용(한장 뷰어)
{
  const t = await open("t.docx", { query: "&view=1&dark=1" }); const p = t.page; await p.waitForTimeout(1500);
  const s = await state(p);
  ok(s.epDark && /invert/.test(s.filter), `보기 전용 어둡게 ${s.filter}`);
  await audit(t, "보기 전용");
  await p.screenshot({ path: "test/out/dark-docx-view.png" });
  await p.evaluate(() => window.postMessage({ type: "theme", theme: { dark: false, vsDark: false, paper: true } }, "*")); await p.waitForTimeout(300);
  ok(!(await state(p)).epDark, "보기 전용 → 밝게");
  ok(t.external.length === 0 && t.errors.length === 0, `보기 전용 바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
  await t.close();
}
stop();
console.log(`통과 ${pass} 실패 ${fail}`); process.exit(fail ? 1 : 0);
