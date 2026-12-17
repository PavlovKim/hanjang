// docx 다단·단 나눔·번호 형식: 문서 중간 연속 구역의 다단(단 폭·간격·구분선·폭이 다른 단·단 균형), 단 나눔(w:br column),
// 동아시아 번호 형식(가나다·①·ㄱ·한글 수 …)이 실제로 그렇게 그려지는지(글 상자 x 위치·번호 글자) · 저장 왕복 · 오류 0 · 바깥 요청 0
//   node test/docx-columns.test.mjs   (변환 견본은 conv-doc/conv-odt 시험이 만든 samples/_conv-*.docx 를 쓴다)
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import fs from "node:fs";
process.chdir(new URL(".", import.meta.url).pathname);
fs.mkdirSync("out", { recursive: true });
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };

// ───── 시험 문서 만들기 ─────
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;");
const LONG = "솔바람 마을 공방은 매주 화요일과 목요일에 문을 엽니다. 처음 오시는 분은 안내 데스크에서 이름표를 받아 주세요.";
const P = (txt, extra = "") => `<w:p>${extra ? `<w:pPr>${extra}</w:pPr>` : ""}<w:r><w:t xml:space="preserve">${esc(txt)}</w:t></w:r></w:p>`;
const PG = "<w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
const SECT = (type, cols) => `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ""}${PG}${cols}</w:sectPr>`;
const LIST = [["ganada", "%1.", 1], ["decimalEnclosedCircle", "%1", 1], ["chosung", "%1)", 1], ["koreanCounting", "%1.", 9], ["koreanLegal", "%1.", 1], ["ideographDigital", "%1.", 9], ["upperRoman", "(%1)", 3], ["lowerLetter", "%1.", 26], ["koreanDigital", "%1.", 10]];
const EXPECT = { ganada: ["가.", "나.", "다."], decimalEnclosedCircle: ["①", "②", "③"], chosung: ["ㄱ)", "ㄴ)", "ㄷ)"], koreanCounting: ["구.", "십.", "십일."], koreanLegal: ["하나.", "둘.", "셋."],
  ideographDigital: ["九.", "一〇.", "一一."], upperRoman: ["(III)", "(IV)", "(V)"], lowerLetter: ["z.", "aa.", "bb."], koreanDigital: ["일영.", "일일.", "일이."] };
const body = [
  P("머리 문단: 이 문단은 한 단입니다."), P("첫 구역 끝.", SECT("", '<w:cols w:space="720"/>')),
  ...[1, 2, 3, 4, 5, 6].map((i) => P(`두 단 ${i}: ${LONG}`, i === 6 ? SECT("continuous", '<w:cols w:num="2" w:space="720" w:sep="1"/>') : "")),
  P("다시 한 단: 두 단 구역이 끝난 뒤 문단.", SECT("continuous", '<w:cols w:space="720"/>')),
  `<w:p><w:r><w:t xml:space="preserve">단 나눔 앞</w:t><w:br w:type="column"/><w:t xml:space="preserve">단 나눔 뒤</w:t></w:r></w:p>`,
  P(`폭 다른 단: ${LONG}`),
  P("폭 다른 단 끝.", SECT("continuous", '<w:cols w:num="2" w:space="526" w:sep="1" w:equalWidth="0"><w:col w:w="2500" w:space="526"/><w:col w:w="6000"/></w:cols>')),
  ...LIST.flatMap(([fmt], k) => [1, 2, 3].map((j) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${k + 1}"/></w:numPr></w:pPr><w:r><w:t>${fmt} 항목 ${j}</w:t></w:r></w:p>`)),
  `<w:p><w:r><w:t xml:space="preserve">한 단 구역의 단 나눔</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t xml:space="preserve">다음 쪽으로 간 글</w:t></w:r></w:p>`,
].join("");
const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">` +
  LIST.map(([fmt, txt, start], k) => `<w:abstractNum w:abstractNumId="${k}"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="${start}"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${txt}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="480"/></w:pPr></w:lvl></w:abstractNum>`).join("") +
  LIST.map((_, k) => `<w:num w:numId="${k + 1}"><w:abstractNumId w:val="${k}"/></w:num>`).join("") + "</w:numbering>";
{
  const z = new JSZip();
  z.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>');
  z.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file("word/_rels/document.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>');
  z.file("word/numbering.xml", numbering);
  z.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}"><w:body>${body}${SECT("nextPage", '<w:cols w:space="720"/>')}</w:body></w:document>`);
  fs.writeFileSync("samples/_cols.docx", await z.generateAsync({ type: "nodebuffer" }));
}

// ───── 화면에서 읽기 ─────
// 글이 든 문단 조각마다 {쪽, x(쪽 왼쪽 기준), y, w, h, 번호 글자}
const frags = (p) => p.evaluate(() => [...document.querySelectorAll(".layout-page")].flatMap((pg, i) => {
  const r = pg.getBoundingClientRect();
  return [...pg.querySelectorAll(".layout-paragraph")].map((e) => { const b = e.getBoundingClientRect(), m = e.querySelector(".layout-list-marker");
    return { page: i, x: Math.round(b.left - r.left), y: Math.round(b.top - r.top), w: Math.round(b.width), h: Math.round(b.height), text: e.textContent, mark: m ? m.textContent.trim() : "" }; });
}));
const find = (F, s) => F.filter((f) => f.text.includes(s));
const seps = (p) => p.evaluate(() => [...document.querySelectorAll(".layout-page")].flatMap((pg, i) => { const r = pg.getBoundingClientRect();
  return [...pg.querySelectorAll(".fx-colsep")].map((e) => { const b = e.getBoundingClientRect(); return { page: i, x: Math.round(b.left - r.left), y: Math.round(b.top - r.top), h: Math.round(b.height) }; }); }));
async function shotPage(t, i, out) { const el = t.page.locator(".layout-page").nth(i); await el.scrollIntoViewIfNeeded(); await t.page.waitForTimeout(200); await el.screenshot({ path: out }); }

async function checkCols(F, S, tag) {
  // ① 두 단 구역: 두 x 위치, 같은 쪽, 단 균형(두 단 아래 끝 차이 < 한 줄 반), 구분선
  const two = F.filter((f) => /두 단 \d/.test(f.text));
  const xs = [...new Set(two.map((f) => f.x))].sort((a, b) => a - b);
  ok(xs.length === 2 && xs[1] - xs[0] > 250, `${tag} 두 단 구역이 두 단으로 나뉨 x=${xs.join(",")}`);
  const pg = two[0]?.page, sameP = two.every((f) => f.page === pg);
  ok(sameP, `${tag} 두 단 구역이 한 쪽 안(쪽 ${pg + 1})`);
  const bot = (x) => Math.max(...two.filter((f) => f.x === x).map((f) => f.y + f.h));
  const b0 = bot(xs[0]), b1 = bot(xs[1]);
  ok(Math.abs(b0 - b1) <= 32, `${tag} 단 균형: 두 단 아래 끝 ${b0} / ${b1}`);
  const after = find(F, "다시 한 단")[0];
  ok(after && after.page === pg && after.x === find(F, "첫 구역 끝")[0].x && after.y >= Math.max(b0, b1) - 1, `${tag} 구역 뒤 문단은 한 단으로 가장 긴 단 아래(y=${after && after.y})`);
  const s1 = S.filter((s) => s.page === pg && s.x > xs[0] && s.x < xs[1]);
  ok(s1.length >= 1 && s1[0].h > 50, `${tag} 구분선(w:sep) 두 단 사이 x=${s1[0] && s1[0].x}, 높이 ${s1[0] && s1[0].h}`);
  // ② 단 나눔 + 폭이 다른 단(2500 / 526 / 6000 twip)
  const pre = find(F, "단 나눔 앞")[0], post = find(F, "단 나눔 뒤")[0];
  ok(pre && post && pre.page === post.page && post.x - pre.x > 180 && post.x - pre.x < 220, `${tag} 단 나눔 뒤 글은 다음 단 x ${pre && pre.x} → ${post && post.x} (예상 +202)`);
  const wide = find(F, "폭 다른 단:");
  ok(wide.length && wide.every((f) => f.x === post.x) && wide[0].w > 380 && wide[0].w < 420, `${tag} 넓은 둘째 단 폭 ${wide[0] && wide[0].w}px (예상 400)`);
  ok(pre && pre.w > 150 && pre.w < 185, `${tag} 좁은 첫째 단 폭 ${pre && pre.w}px (예상 167)`);
  const s2 = S.filter((s) => s.page === post.page && s.x > pre.x + 150 && s.x < post.x);
  ok(s2.length >= 1, `${tag} 폭 다른 단 구분선 x=${s2[0] && s2[0].x}`);
  // ③ 한 단 구역의 단 나눔 → 다음 쪽
  const c1 = find(F, "한 단 구역의 단 나눔")[0], c2 = find(F, "다음 쪽으로 간 글")[0];
  ok(c1 && c2 && c2.page === c1.page + 1, `${tag} 한 단 구역의 단 나눔은 다음 쪽으로(쪽 ${c1 && c1.page + 1} → ${c2 && c2.page + 1})`);
  // ④ 번호 글자
  for (const [fmt, exp] of Object.entries(EXPECT)) {
    const got = [1, 2, 3].map((j) => (find(F, `${fmt} 항목 ${j}`)[0] || {}).mark);
    ok(JSON.stringify(got) === JSON.stringify(exp), `${tag} 번호 ${fmt}: ${got.join(" ")}`);
  }
}

// ───── 직접 만든 문서 ─────
let saved;
{
  const t = await open("_cols.docx", { height: 1500 }); const p = t.page; await p.waitForTimeout(1500);
  const F = await frags(p), S = await seps(p);
  await checkCols(F, S, "[만든 문서]");
  const pg = find(F, "두 단 1")[0].page;
  await shotPage(t, pg, "out/docx-columns.png");
  await shotPage(t, find(F, "다음 쪽으로 간 글")[0].page - 1, "out/docx-columns-numbers.png");
  // 저장 ①: 고치지 않고
  const b0 = await t.save("out/docx-columns-saved0.docx");
  // 저장 ②: 글자 하나 넣고(문서 다시 쓰기)
  const at = await p.evaluate(() => { let a = -1; window.__fxDocx.view.state.doc.descendants((x, pos) => { if (a < 0 && x.isText && x.text.includes("머리 문단")) a = pos + 2; }); return a; });
  await p.evaluate((a) => { const v = window.__fxDocx.view; v.dispatch(v.state.tr.insertText("★", a)); }, at);
  await p.waitForTimeout(800);
  saved = await t.save("out/docx-columns-saved.docx");
  ok(t.errors.length === 0, "[만든 문서] 페이지 오류 0 " + t.errors.slice(0, 2).join("|"));
  ok(t.external.length === 0, "[만든 문서] 바깥 요청 0 " + t.external.slice(0, 2).join(" "));
  await t.close();
  for (const [b, tag] of [[b0, "그대로 저장"], [saved, "고쳐 저장"]]) {
    const z = await JSZip.loadAsync(b), d = await z.file("word/document.xml").async("string"), nb = await z.file("word/numbering.xml").async("string");
    ok((d.match(/<w:br w:type="column"\/>/g) || []).length === 2, `${tag}: 단 나눔 2개 남음`);
    ok((d.match(/<w:cols [^>]*w:num="2"[^>]*w:sep="1"|<w:cols [^>]*w:sep="1"[^>]*w:num="2"/g) || []).length === 2, `${tag}: 두 단·구분선 구역 2개 남음`);
    ok(/<w:col w:w="2500"[^>]*\/>/.test(d) && /<w:col w:w="6000"/.test(d) && /w:equalWidth="0"/.test(d), `${tag}: 폭이 다른 단(w:col) 남음`);
    ok((d.match(/<w:type w:val="continuous"\/>/g) || []).length === 3, `${tag}: 연속 구역 나누기 3개 남음`);
    ok(Object.keys(EXPECT).every((f) => nb.includes(`w:val="${f}"`)), `${tag}: 번호 형식(numFmt) 남음`);
  }
  ok(/★/.test(await (await JSZip.loadAsync(saved)).file("word/document.xml").async("string")), "고쳐 저장: 고친 글자 들어감");
  fs.writeFileSync("samples/_cols-saved.docx", saved);
}
// 저장한 것을 다시 열어 같은 모양인지
{
  const t = await open("_cols-saved.docx", { height: 1500 }); const p = t.page; await p.waitForTimeout(1500);
  const F = await frags(p), S = await seps(p);
  await checkCols(F, S, "[다시 연 문서]");
  ok(t.errors.length === 0 && t.external.length === 0, "[다시 연 문서] 오류·바깥 요청 0");
  await t.close();
}
// 어두운 화면
{
  const t = await open("_cols.docx", { height: 1500, query: "&dark=1" }); const p = t.page; await p.waitForTimeout(1500);
  const F = await frags(p), S = await seps(p);
  const two = F.filter((f) => /두 단 \d/.test(f.text));
  ok(new Set(two.map((f) => f.x)).size === 2 && S.length >= 2, "[어두운 화면] 두 단·구분선 그대로");
  await shotPage(t, two[0].page, "out/docx-columns-dark.png");
  ok(t.errors.length === 0 && t.external.length === 0, "[어두운 화면] 오류·바깥 요청 0");
  await t.close();
}

// ───── 변환 견본(.odt / .doc → docx) ─────
for (const [f, tag] of [["_conv-odt-rich.docx", "odt"], ["_conv-doc-rich.doc.docx", "doc"]]) {
  if (!fs.existsSync("samples/" + f)) { ok(false, `${f} 없음 — 먼저 node test/conv-${tag}.test.mjs`); continue; }
  const t = await open(f, { height: 1500 }); const p = t.page; await p.waitForTimeout(2000);
  const F = await frags(p), S = await seps(p);
  if (tag === "odt") {
    const two = F.filter((f) => f.text.startsWith("두 단 구역"));
    const xs = [...new Set(two.map((f) => f.x))];
    ok(xs.length === 2, `[odt] 연속 구역 두 단으로 나뉨 x=${xs.join(",")}`);
    const bot = (x) => Math.max(...two.filter((f) => f.x === x).map((f) => f.y + f.h));
    ok(xs.length === 2 && Math.abs(bot(xs[0]) - bot(xs[1])) <= 32, `[odt] 단 균형 ${xs.map(bot).join(" / ")}`);
    const end = find(F, "구역이 끝나고 다시 한 단")[0];
    ok(end && end.page === two[0].page && end.y >= Math.max(...xs.map(bot)) - 1 && end.x === Math.min(...xs), "[odt] 구역 뒤 문단은 한 단으로 두 단 아래");
    ok(S.some((s) => s.page === two[0].page), "[odt] 구분선(w:sep) 보임");
    await shotPage(t, two[0].page, "out/docx-columns-odt.png");
  } else {
    const pre = find(F, "단 나눔 앞")[0], post = find(F, "단 나눔 뒤")[0];
    ok(pre && post && (post.page > pre.page || post.x > pre.x + 200), `[doc] 단 나눔 뒤 글은 다음 단(쪽 ${pre && pre.page + 1}, x ${pre && pre.x} → 쪽 ${post && post.page + 1}, x ${post && post.x})`);
    const land = F.filter((f) => f.page === pre.page);
    ok(new Set(land.map((f) => f.x)).size >= 2, "[doc] 가로 쪽 2단 구역 두 단");
    const sub = find(F, "하위 번호")[0];
    ok(sub && sub.mark === "가)", `[doc] 가나다 번호 「${sub && sub.mark}」`);
    await shotPage(t, pre.page, "out/docx-columns-doc.png");
  }
  ok(t.errors.length === 0 && t.external.length === 0, `[${tag}] 오류·바깥 요청 0 ` + t.errors.slice(0, 2).join("|"));
  await t.close();
}
stop();
console.log(process.exitCode ? "실패 있음" : "모두 통과");
