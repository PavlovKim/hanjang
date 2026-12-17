// 편집 중 쪽 수 == 저장 후 다시 연 쪽 수 (node test/hwp-reflow.test.mjs)
// 엔진은 편집되지 않은 문단의 저장 배치(LineSeg·문단 높이·쪽 나눔 증거)를 계속 쓰고,
// 고친 문단만 자체 규칙으로 다시 배치한다 — 그래서 편집 중 배치와 다시 연 배치가 같아야 한다.
// 표본 5개(t.hwp · zz-ax.hwp · t.hwpx · hwp-chart.hwpx · 200쪽 hwp)에 무작위 편집(본문·표 칸)을 넣고 비교한다.
import { open, ok, finish, D, clickAt, bodyPara, reopen, fs, path, HERE } from "./hwp-help.mjs";

// ---- 1. t.hwp: 손으로 한 문단 넣기 ----
{
  console.log("\n== t.hwp 한 문단 넣기");
  const t = await open("t.hwp"); await t.page.waitForTimeout(300);
  ok((await D(t, "return doc.pageCount()")) === 3, "편집 전: 원본 3쪽");
  const P = await bodyPara(t);
  await clickAt(t, P, 0); await t.page.keyboard.press("End");
  await t.page.keyboard.press("Enter"); await t.page.keyboard.type("새 문단 하나를 넣어 쪽 수가 그대로인지 본다");
  await t.page.waitForTimeout(600);
  const pe = await D(t, "return doc.pageCount()");
  await reopen(t, "hwp", async (u) => { const pr = await D(u, "return doc.pageCount()"); ok(pe === pr, `편집 중 ${pe}쪽 == 다시 연 뒤 ${pr}쪽`); });
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 300));
  await t.close();
}

// ---- 2. 표본 5개 무작위 편집 ----
// 200쪽 hwp: t.hwpx 에 문단을 붙여 만든 뒤 hwp 로 저장한 것
async function make200() {
  const { createRequire } = await import("node:module");
  const JSZip = createRequire(import.meta.url)("../build/node_modules/jszip");
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(HERE, "samples", "t.hwpx")));
  let sec = await zip.file("Contents/section0.xml").async("string");
  const tbl = (sec.match(/<hp:p [^>]*><hp:run[^>]*><hp:tbl [\s\S]*?<\/hp:tbl>[\s\S]*?<\/hp:p>/) || [""])[0];
  const line = "가나다라마바사 아자차카타파하 ABCDEFG 0123456789 한글 문서 쪽 수 시험 문장입니다. ";
  let add = "";
  for (let k = 0; k < 1980; k++) {
    add += `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>${k + 1}. ${line.repeat(3)}</hp:t></hp:run></hp:p>`;
    if (tbl && k % 40 === 39) add += tbl;
  }
  zip.file("Contents/section0.xml", sec.replace(/<\/hs:sec>\s*$/, add + "</hs:sec>"));
  const z2 = new JSZip(); z2.file("mimetype", "application/hwp+zip", { compression: "STORE" });
  for (const n of Object.keys(zip.files)) if (n !== "mimetype" && !zip.files[n].dir) z2.file(n, await zip.file(n).async("uint8array"));
  const tmp = "_reflowsrc.hwpx"; fs.writeFileSync(path.join(HERE, "samples", tmp), await z2.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  try {
    const g = await open(tmp);
    const b = await g.page.evaluate(() => Array.from(window.__fraxgenState().doc.exportHwp()));
    await g.close();
    return Buffer.from(b);
  } finally { fs.unlinkSync(path.join(HERE, "samples", tmp)); }
}

// 페이지 안에서 씨앗 고정 무작위 편집 (본문 넣기·나누기·지우기·합치기 + 표 칸 글 넣기)
const EDIT = `
  let st = (arg * 2654435761) >>> 0 || 1;
  const rnd = (n) => { st ^= st << 13; st >>>= 0; st ^= st >>> 17; st ^= st << 5; st >>>= 0; return st % Math.max(1, n); };
  const tables = JSON.parse(doc.getObjects()).filter((o) => o.kind === "table" && (o.section ?? o.sec ?? 0) === 0);
  const log = [];
  for (let i = 0; i < 8; i++) {
    const np = doc.getParagraphCount(0), p = rnd(np), len = doc.getParagraphLength(0, p), k = rnd(5);
    try {
      if (k === 0) doc.insertText(0, p, rnd(len + 1), "무작위 편집 글자 가나다라 마바사 아자차카 타파하 ");
      else if (k === 1) doc.splitParagraph(0, p, rnd(len + 1));
      else if (k === 2 && len > 2) doc.deleteText(0, p, 0, Math.max(1, rnd(len)));
      else if (k === 3 && p + 1 < np) doc.mergeParagraph(0, p + 1);
      else if (k === 4 && tables.length) {
        const tb = tables[rnd(tables.length)], pp = tb.para, ci = tb.controlIndex ?? 0;
        doc.insertTextInCell(0, pp, ci, 0, 0, 0, "칸 안 무작위 글 넣기 시험 ");
      } else doc.insertText(0, p, 0, "끝");
      log.push(k + "@" + p);
    } catch (e) { log.push(k + "@" + p + "!"); }
  }
  return { pages: doc.pageCount(), log: log.join(" ") };`;

const big = await make200();
const BIG = "_reflow200.hwp"; fs.writeFileSync(path.join(HERE, "samples", BIG), big);
try {
  for (const [name, seeds] of [["t.hwp", 4], ["zz-ax.hwp", 4], ["t.hwpx", 3], ["hwp-chart.hwpx", 3], [BIG, 2]]) {
    const ext = name.endsWith(".hwpx") ? "hwpx" : "hwp";
    console.log(`\n== ${name} 무작위 편집`);
    for (let s = 1; s <= seeds; s++) {
      const t = await open(name); await t.page.waitForTimeout(300);
      const p0 = await D(t, "return doc.pageCount()");
      if (name === BIG && s === 1) ok(p0 >= 150, `200쪽 표본 ${p0}쪽`);
      const r = await D(t, EDIT, s);
      await reopen(t, ext, async (u) => {
        const pr = await D(u, "return doc.pageCount()");
        ok(r.pages === pr, `씨앗 ${s}: 편집 중 ${r.pages}쪽 == 다시 연 뒤 ${pr}쪽 (원본 ${p0}쪽, ${r.log})`);
      });
      ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 300));
      ok(t.external.length === 0, "바깥 요청 없음");
      await t.close();
    }
  }
} finally { fs.unlinkSync(path.join(HERE, "samples", BIG)); }
finish();
