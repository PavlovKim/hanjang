// 어두운 화면 — 한글(hwp·hwpx) 편집기: 종이 어둡게/밝게 · 밝은 화면, 메뉴·대화 상자, 쪽 안 그림 원래 색, 실시간 전환, 입력 반응, 보기 전용
//   node test/dark-hwp.test.mjs   (스크린숏 test/out/dark-hwp-*.png)
import { open, ok, finish, D, clickAt, bodyPara } from "./hwp-help.mjs";
import { darkAudit } from "./dark-lib.mjs";

// .hwpclrbar 는 글자색·형광펜 견본(문서 색) — 검사에서 뺀다
const audit = async (t, what, skip = [".hwpclrbar"]) => {
  const a = await darkAudit(t.page, { skip });
  ok(a.bright.length === 0, `${what} 밝은 바탕 없음 ${a.bright.slice(0, 3).join(" | ")}`);
  ok(a.lowContrast.length === 0, `${what} 글자 대비 ${a.lowContrast.slice(0, 3).join(" | ")}`);
};
// 화면 한 영역의 평균 색(스크린숏 PNG 를 페이지 안에서 풀어 잰다)
const meanRgb = async (t, r) => {
  const png = await t.page.screenshot({ clip: { x: Math.round(r.x), y: Math.round(r.y), width: Math.max(1, Math.round(r.w)), height: Math.max(1, Math.round(r.h)) } });
  return t.page.evaluate(async (b64) => {
    const img = new Image(); img.src = "data:image/png;base64," + b64; await img.decode();
    const c = document.createElement("canvas"); c.width = img.width; c.height = img.height; const g = c.getContext("2d"); g.drawImage(img, 0, 0);
    const d = g.getImageData(0, 0, c.width, c.height).data; let r = 0, gg = 0, b = 0; const n = d.length / 4;
    for (let i = 0; i < d.length; i += 4) { r += d[i]; gg += d[i + 1]; b += d[i + 2]; }
    return [r / n, gg / n, b / n].map(Math.round);
  }, png.toString("base64"));
};
const imgRect = (t) => t.page.evaluate(() => {
  const i = document.querySelector(".hwppage svg image"); if (!i) return null;
  i.scrollIntoView({ block: "center" }); const r = i.getBoundingClientRect();
  return { x: r.x + r.width * 0.1, y: r.y + r.height * 0.1, w: r.width * 0.8, h: r.height * 0.8 };
});
// 쪽 왼쪽 위 여백(글 없는 종이)
const paperRect = (t) => t.page.evaluate(() => { const r = document.querySelector(".hwppage").getBoundingClientRect(); return { x: r.x + 8, y: Math.max(r.y, 200) + 8, w: 40, h: 30 }; });
const dist = (a, b) => Math.max(...a.map((v, i) => Math.abs(v - b[i])));

let lightImg = null; const lightType = {};
for (const ext of ["hwp", "hwpx"]) {
  for (const q of ["", "&dark=1", "&dark=1&paper=0"]) {
    const tag = `t.${ext}${q || " 밝게"}`, dark = !!q, paperDark = q === "&dark=1";
    console.log(`\n== ${tag}`);
    const t = await open("t." + ext, { query: q }); await t.page.waitForTimeout(500);
    const cls = await t.page.evaluate(() => document.body.className);
    ok(/fx-dark\b/.test(cls) === dark && /fx-dark-paper/.test(cls) === paperDark, `body 클래스 (${cls})`);
    ok(await t.page.evaluate(() => [...document.querySelectorAll(".hwppage")].every((p) => p.classList.contains("fx-paper"))), "쪽마다 .fx-paper");
    // 종이 색
    const pc = await meanRgb(t, await paperRect(t));
    ok(paperDark ? pc.every((v) => v < 60) : pc.every((v) => v > 240), `종이 ${paperDark ? "어둡게" : "흰색"} ${pc}`);
    // 쪽 안 그림은 원래 색: 밝은 화면에서 잰 값과 거의 같다
    const ir = await imgRect(t);
    if (ir) {
      await t.page.waitForTimeout(150);
      const ic = await meanRgb(t, ir);
      if (ext === "hwp" && !q) lightImg = ic;
      // 종이 어둡게에서는 그림의 아주 밝은 곳(흰 바탕)만 #dbdbdb 쯤으로 눌린다(눈부심 줄이기) — 중간 색은 그대로라 평균 차이 30 이내
      if (lightImg && ext === "hwp") ok(dist(ic, lightImg) <= (paperDark ? 30 : 12), `그림 원래 색 ${ic} (밝은 화면 ${lightImg})`);
      else ok(true, `그림 색 ${ic}`);
    }
    await t.page.evaluate(() => window.scrollTo(0, 0));
    if (dark) await audit(t, "첫 화면");
    // 글 고르기(선택 영역)·캐럿이 보이게 찍기
    const P = await bodyPara(t);
    await clickAt(t, P, 2); await t.page.keyboard.press("Shift+End"); await t.page.waitForTimeout(150);
    ok(await t.page.evaluate(() => document.querySelectorAll(".hwpsel").length > 0), "선택 영역 표시");
    if (paperDark) {
      // 선택 영역이 어두운 종이 위에서 눈에 띄는지: 선택 칸의 평균 색이 종이와 충분히 다르다
      const sr = await t.page.evaluate(() => { const r = document.querySelector(".hwpsel").getBoundingClientRect(); return { x: r.x + 2, y: r.y + 1, w: Math.min(60, r.width - 4), h: Math.max(2, r.height - 2) }; });
      const sc = await meanRgb(t, sr);
      ok(dist(sc, pc) > 25, `선택 영역이 종이와 구별됨 ${sc} vs 종이 ${pc}`);
    }
    await t.shot(`out/dark-hwp-${ext}${dark ? (paperDark ? "-dark" : "-darkui") : "-light"}.png`);
    // 입력 반응: hwp-perf 기준 글자 하나 60ms 안 — 작은 문서는 한 글자마다 바로 넣어 이 서버에서 밝은 화면도 50ms 남짓이므로
    // 어두운 화면은 「60ms 또는 같은 문서 밝은 화면의 1.25배」 안(200쪽 기준은 PERF_QUERY="&dark=1" node test/hwp-perf.test.mjs)
    {
      await clickAt(t, P, 2);
      const t0 = Date.now(); await t.page.keyboard.type("어두운화면입력시험abcdef", { delay: 0 });
      await t.page.evaluate(() => new Promise((r) => requestAnimationFrame(() => r())));
      const ms = (Date.now() - t0) / 15;
      if (!dark) lightType[ext] = ms;
      const lim = Math.max(60, (lightType[ext] || 0) * 1.25);
      ok(ms < lim, `글자 하나 화면 반응 ${ms.toFixed(1)}ms (상한 ${lim.toFixed(0)}, 밝은 화면 ${(lightType[ext] || 0).toFixed(1)})`);
      await t.page.waitForFunction((p) => window.__fraxgenState().doc.getTextRange(0, p, 0, 40).includes("abcdef"), P, { timeout: 15000 });
      // 굴리기(쪽 필터가 있어도 무겁지 않게)
      const sc = await t.page.evaluate(async () => { const H = document.documentElement.scrollHeight, out = []; for (let i = 1; i <= 6; i++) { const a = performance.now(); window.scrollTo(0, H * i / 6); await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))); out.push(performance.now() - a); } return Math.max(...out); });
      ok(sc < 400, `굴리기 한 걸음 최대 ${sc.toFixed(0)}ms (상한 400)`);
    }
    if (dark) {
      // 차림표 · 표 넣기 칸판
      await t.page.click(`button[title="서식 차림표"]`); await t.page.waitForSelector(".fx-menu");
      await audit(t, "서식 차림표");
      await t.shot(`out/dark-hwp-${ext}${paperDark ? "-dark" : "-darkui"}-menu.png`);
      await t.page.keyboard.press("Escape"); await t.page.mouse.click(3, 500); await t.page.waitForTimeout(100);
      // 대화 상자(글자 모양)
      await clickAt(t, P, 1); await t.page.keyboard.press("Alt+l"); await t.page.waitForSelector(".hwpdlg");
      await audit(t, "글자 모양 대화 상자");
      await t.shot(`out/dark-hwp-${ext}${paperDark ? "-dark" : "-darkui"}-dlg.png`);
      await t.page.click(".hwpdlg button:text-is('취소')");
      // 문단 모양
      await clickAt(t, P, 1); await t.page.keyboard.press("Alt+t"); await t.page.waitForSelector(".hwpdlg");
      await audit(t, "문단 모양 대화 상자");
      await t.page.click(".hwpdlg button:text-is('취소')");
    }
    // 테마 메시지로 실시간 전환: 밝게 → 종이 흰색, 어둡게+종이 어둡게 → 종이 어두움
    const post = (th) => t.page.evaluate((th) => window.postMessage({ type: "theme", theme: th }, "*"), th);
    await t.page.evaluate(() => window.scrollTo(0, 0));
    await post({ dark: false, vsDark: false, paper: true }); await t.page.waitForTimeout(150);
    const p1 = await meanRgb(t, await paperRect(t));
    ok(!(await t.page.evaluate(() => document.body.classList.contains("fx-dark"))) && p1.every((v) => v > 240), `theme → 밝게 (종이 ${p1})`);
    await post({ dark: true, vsDark: true, paper: true }); await t.page.waitForTimeout(150);
    const p2 = await meanRgb(t, await paperRect(t));
    ok(p2.every((v) => v < 60), `theme → 어둡게·종이 어둡게 (종이 ${p2})`);
    await audit(t, "전환 뒤");
    // PDF(인쇄) 는 종이 어둡게에서도 흰 종이: 첫 쪽 그림(JPEG)의 왼쪽 위 여백 색
    if (dark) {
      await t.page.evaluate(() => { const prev = window.__onMsg; window.__onMsg = (m) => { if (prev) try { prev(m); } catch {} if (m.type === "exportPdf") setTimeout(() => window.postMessage({ type: "exportPdfDone", ok: true, path: "/tmp/x.pdf" }, "*"), 10); }; });
      await D(t, "T.exportPdf(true)");
      await t.page.waitForFunction(() => window.__msgs.some((x) => x.type === "exportPdf"), null, { timeout: 60000 });
      const pdfPx = await t.page.evaluate(async () => {
        const m = window.__msgs.filter((x) => x.type === "exportPdf").at(-1), b = m.bytes instanceof Uint8Array ? m.bytes : new Uint8Array(m.bytes);
        let s = -1; for (let i = 0; i < b.length - 2; i++) if (b[i] === 0xff && b[i + 1] === 0xd8 && b[i + 2] === 0xff) { s = i; break; }
        if (s < 0) return null; let e = s; for (let i = s; i < b.length - 1; i++) if (b[i] === 0xff && b[i + 1] === 0xd9) e = i + 2; else if (b[i] === 0x65 && String.fromCharCode(...b.slice(i, i + 9)) === "endstream") break;
        const img = new Image(); img.src = URL.createObjectURL(new Blob([b.slice(s, e)], { type: "image/jpeg" })); await img.decode();
        const c = document.createElement("canvas"); c.width = img.width; c.height = img.height; const g = c.getContext("2d"); g.drawImage(img, 0, 0);
        const d = g.getImageData(10, 10, 40, 40).data; let sum = 0; for (let i = 0; i < d.length; i += 4) sum += d[i] + d[i + 1] + d[i + 2]; return Math.round(sum / (d.length / 4) / 3);
      });
      ok(pdfPx != null && pdfPx > 245, `PDF 첫 쪽 흰 종이 (여백 밝기 ${pdfPx})`);
      await t.page.waitForFunction(() => /저장했습니다|그만뒀/.test(document.querySelector("#status").textContent), null, { timeout: 60000 });
    }
    // 종이 밝기 단추
    await t.page.click(".fx-paperbtn"); await t.page.waitForTimeout(150);
    const p3 = await meanRgb(t, await paperRect(t));
    ok(p3.every((v) => v > 240), `종이 밝게 단추 (종이 ${p3})`);
    ok(t.external.length === 0, "바깥 요청 없음 " + t.external.slice(0, 2));
    ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | ").slice(0, 300));
    await t.close();
  }
}

// 보기 전용(한장 뷰어) + 어둡게
{
  console.log("\n== t.hwp 보기 전용 · 어둡게");
  const t = await open("t.hwp", { query: "&view=1&dark=1" }); await t.page.waitForTimeout(500);
  ok(await t.page.evaluate(() => document.body.classList.contains("fx-viewonly") && document.body.classList.contains("fx-dark-paper")), "보기 전용 + 종이 어둡게");
  await audit(t, "보기 전용");
  await t.page.click(`button[title="파일 차림표"]`); await t.page.waitForSelector(".fx-menu");
  await audit(t, "보기 전용 파일 차림표");
  await t.shot("out/dark-hwp-view.png");
  ok(t.external.length === 0 && t.errors.length === 0, "바깥 요청·오류 없음 " + t.errors.join(" | ").slice(0, 300));
  await t.close();
}
finish();
