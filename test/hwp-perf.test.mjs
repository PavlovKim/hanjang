// 200쪽 성능: 만들기 → 열기 · 첫 화면 · 글자 입력 반응 · 끝까지 굴리기 · 저장 시간을 잰다 (node test/hwp-perf.test.mjs)
//   PERF_PAGES=200 (기본) · 기준은 이 서버(헤드리스 크롬)에서 넉넉히 잡은 상한
import { open, ok, finish, D, clickAt, fs, path, HERE } from "./hwp-help.mjs";
const N = +(process.env.PERF_PAGES || 200);
const LIMIT = { open: 8000, type: 60, scroll: 400, save: 6000, jump: 600, engChar: 50, engEnter: 100 };
const rows = [];
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
let hwpxBytes = null;
async function makeDoc(ext) {
  if (!hwpxBytes) {
    const zip = await JSZip.loadAsync(fs.readFileSync(path.join(HERE, "samples", "t.hwpx")));
    let sec = await zip.file("Contents/section0.xml").async("string");
    const tbl = (sec.match(/<hp:p [^>]*><hp:run[^>]*><hp:tbl [\s\S]*?<\/hp:tbl>[\s\S]*?<\/hp:p>/) || [""])[0];
    const line = "가나다라마바사 아자차카타파하 ABCDEFG 0123456789 한글 문서 성능 시험 문장입니다. ";
    const per = 14, total = N * per; let add = "";
    for (let k = 0; k < total; k++) {
      add += `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>${k + 1}. ${line.repeat(3)}</hp:t></hp:run></hp:p>`;
      if (tbl && !process.env.PERF_NOTABLE && k % 40 === 39) add += tbl;
    }
    sec = sec.replace(/<\/hs:sec>\s*$/, add + "</hs:sec>");
    zip.file("Contents/section0.xml", sec);
    hwpxBytes = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", mimeType: "application/hwp+zip" });
    // mimetype 은 맨 앞·무압축이어야 하므로 다시 짠다
    const z2 = new JSZip(); z2.file("mimetype", "application/hwp+zip", { compression: "STORE" });
    const z1 = await JSZip.loadAsync(hwpxBytes);
    for (const n of Object.keys(z1.files)) if (n !== "mimetype" && !z1.files[n].dir) z2.file(n, await z1.file(n).async("uint8array"));
    hwpxBytes = await z2.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  }
  const tmp = `_perfsrc.hwpx`; fs.writeFileSync(path.join(HERE, "samples", tmp), hwpxBytes);
  try {
    const g = await open(tmp);
    const r = await g.page.evaluate((ext) => { const d = window.__fraxgenState().doc; const b = ext === "hwpx" ? d.exportHwpx() : d.exportHwp(); return { pages: d.pageCount(), paras: d.getParagraphCount(0), bytes: Array.from(b) }; }, ext);
    await g.close();
    return { ...r, bytes: Buffer.from(r.bytes) };
  } finally { fs.unlinkSync(path.join(HERE, "samples", tmp)); }
}

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== ${N}쪽 ${ext}`);
  // 1) 만들기: t.hwpx 본문 XML 에 문단(글·가끔 표)을 넣어 N 쪽짜리 hwpx 를 만든다(편집 API 로 넣으면 문단마다 쪽을 다시 나눠 수십 분 걸림).
  //    hwp 는 그 hwpx 를 rhwp 로 열어 hwp 로 내보낸 것.
  const made = await makeDoc(ext);
  const name = `_perf${N}.${ext}`, file = path.join(HERE, "samples", name);
  fs.writeFileSync(file, made.bytes);
  ok(made.pages >= N, `${made.pages}쪽 · 문단 ${made.paras}개 · ${(made.bytes.length / 1048576).toFixed(1)}MB 만듦`);
  try {
    // 2) 열기
    let t0 = Date.now();
    const t = await open(name, { query: process.env.PERF_QUERY || "" });   // PERF_QUERY="&dark=1" 이면 어두운 화면에서
    const openMs = Date.now() - t0;
    const pc = await D(t, "return doc.pageCount()");
    const drawn = await t.page.evaluate(() => document.querySelectorAll(".hwppage svg, .hwppage img, .hwppage canvas").length);
    ok(openMs < LIMIT.open, `열기 ${openMs}ms (상한 ${LIMIT.open}) — 쪽 ${pc}, 처음 그린 쪽 ${drawn}`);
    // 3) 입력 반응: 첫 쪽 본문에 30자
    const P = await D(t, "for(let i=0;i<doc.getParagraphCount(0);i++)if(doc.getParagraphLength(0,i)>20)return i;return 0");
    await clickAt(t, P, 3);
    // 화면 반응: 키 30개를 치는 동안 걸린 시간 ÷ 30 (큰 문서는 친 글자를 먼저 보여 주고 나중에 한 번에 넣는다)
    t0 = Date.now(); await t.page.keyboard.type("성능시험입력열자".repeat(3) + "abcdef", { delay: 0 });
    await t.page.evaluate(() => new Promise((r) => requestAnimationFrame(() => r())));
    const typeMs = (Date.now() - t0) / 30;
    const shown = await t.page.evaluate(() => (document.querySelector(".hwpcomp") || {}).textContent || "");
    await t.page.waitForFunction((p) => window.__fraxgenState().doc.getTextRange(0, p, 0, 60).includes("abcdef"), P, { timeout: 30000 });
    const commitMs = Date.now() - t0;
    ok(typeMs < LIMIT.type, `글자 하나 화면 반응 ${typeMs.toFixed(1)}ms (상한 ${LIMIT.type}) · 30자 문서 반영까지 ${commitMs}ms`);
    ok(shown.endsWith("abcdef") || (await D(t, "return T.lag")) === "" , "친 글자가 바로 보임(문서 반영 전)");
    // 3-2) 엔진 자체: 문서 가운데 문단에 글자 하나(insertText) · 문단 나누기(splitParagraph) — 쪽 다시 나누기까지 포함
    const eng = await D(t, `const n=doc.getParagraphCount(0); let p=n>>1; while(p<n-1&&doc.getParagraphLength(0,p)<20)p++;
      const ins=[]; for(let k=0;k<6;k++){ const a=performance.now(); doc.insertText(0,p,3,"가"); ins.push(performance.now()-a); }
      const sp=[]; for(let k=0;k<3;k++){ const b=performance.now(); doc.splitParagraph(0,p,2); sp.push(performance.now()-b); doc.mergeParagraph(0,p+1); }
      ins.sort((x,y)=>x-y); sp.sort((x,y)=>x-y); return [ins[ins.length>>1], sp[1], doc.pageCount()]`);
    ok(eng[0] < LIMIT.engChar, `엔진 글자 하나 넣기 ${eng[0].toFixed(1)}ms (상한 ${LIMIT.engChar}, 가운데 문단, 중앙값)`);
    ok(eng[1] < LIMIT.engEnter, `엔진 문단 나누기(Enter) ${eng[1].toFixed(1)}ms (상한 ${LIMIT.engEnter})`);
    ok(eng[2] === pc, `편집 뒤 쪽 수 그대로 (${eng[2]})`);
    // 4) 굴리기: 끝까지 열 걸음
    const sc = await t.page.evaluate(async () => {
      const H = document.documentElement.scrollHeight, out = [];
      for (let i = 1; i <= 10; i++) { const a = performance.now(); window.scrollTo(0, H * i / 10); await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))); out.push(performance.now() - a); }
      return { max: Math.max(...out), avg: out.reduce((a, b) => a + b, 0) / out.length };
    });
    ok(sc.max < LIMIT.scroll, `굴리기 한 걸음 평균 ${sc.avg.toFixed(0)}ms · 최대 ${sc.max.toFixed(0)}ms (상한 ${LIMIT.scroll})`);
    // 5) 끝 쪽으로 가서 입력(Ctrl+End)
    t0 = Date.now(); await t.page.keyboard.press("Control+End"); await t.page.keyboard.type("끝");
    await t.page.evaluate(() => new Promise((r) => requestAnimationFrame(() => r())));
    const jumpMs = Date.now() - t0;
    await t.page.waitForFunction(() => { const d = window.__fraxgenState().doc, p = d.getParagraphCount(0) - 1; return d.getTextRange(0, p, 0, d.getParagraphLength(0, p)).endsWith("끝"); }, null, { timeout: 30000 });
    ok(jumpMs < LIMIT.jump, `Ctrl+End 뒤 입력이 보이기까지 ${jumpMs}ms (상한 ${LIMIT.jump}) · 문서 반영 ${Date.now() - t0}ms`);
    // 6) 저장
    t0 = Date.now(); const saved = await t.save(); const saveMs = Date.now() - t0;
    ok(saveMs < LIMIT.save && saved.length > 1000, `저장 ${saveMs}ms (상한 ${LIMIT.save}) · ${(saved.length / 1048576).toFixed(1)}MB`);
    ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
    rows.push({ ext, pages: pc, openMs, typeMs: +typeMs.toFixed(1), commitMs, engChar: +eng[0].toFixed(1), engEnter: +eng[1].toFixed(1), scrollAvg: Math.round(sc.avg), scrollMax: Math.round(sc.max), jumpMs, saveMs });
    await t.close();
  } finally { if (!process.env.PERF_KEEP) fs.unlinkSync(file); }
}
console.log("\n" + JSON.stringify(rows));
finish();
