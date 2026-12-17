// 옛 PowerPoint(.ppt) → .pptx 변환기 시험 — node test/conv-ppt.test.mjs
//   ① node 에서 변환 → pptx 구조 검사(pptx-validate · ECMA-376 XSD) ② LibreOffice 의 ppt→pptx 결과와 내용 대조(슬라이드 수 · 글 · 그림 · 노트)
//   ③ 원본 ppt 와 결과 pptx 를 LibreOffice 로 PDF/PNG 로 바꿔 나란히 비교 ④ 우리 편집기에서 열기(오류 0 · 바깥 요청 0 · 슬라이드 보임 · 한글)
//   견본이 없으면 test/gen/make-ppt-samples.mjs 로 만든다. 그림: test/out/conv-ppt/
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import vm from "node:vm"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { validatePptx } from "./pptx-validate.mjs";
import { open, stop } from "./lib.mjs";
const require = createRequire(import.meta.url);
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, ".."), SAM = path.join(HERE, "samples"), OUT = path.join(HERE, "out", "conv-ppt");
fs.mkdirSync(OUT, { recursive: true });
const JSZip = require("../build/node_modules/jszip");
let pass = 0, fails = 0; const ok = (c, m) => { c ? pass++ : fails++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
const PROFILE = "file:///tmp/claude-1000/lo-ppt-test";
const PY = fs.existsSync(path.join(ROOT, "build/pyvenv-pptx/bin/python")) ? path.join(ROOT, "build/pyvenv-pptx/bin/python") : "python3";
const XSDPY = path.join(HERE, "ooxml-tools/.venv/bin/python");

// 견본
if (!fs.existsSync(path.join(SAM, "t.ppt")) || !fs.existsSync(path.join(SAM, "ppt-more.ppt"))) execFileSync("node", [path.join(HERE, "gen/make-ppt-samples.mjs")], { stdio: "inherit" });

// 브라우저와 같은 전역을 node 에 차려 변환기를 읽는다
globalThis.XLSX = require("../ext/media/lib/xlsx.full.min.js");
globalThis.JSZip = JSZip;
globalThis.pako = require("../ext/media/lib/pako_inflate.min.js");
vm.runInThisContext(fs.readFileSync(path.join(ROOT, "ext/media/lib/conv-ppt.js"), "utf8"), { filename: "conv-ppt.js" });
const conv = globalThis.FxConv.ppt2pptx;

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "convppt-"));
const lo = (file, to, outdir = tmp) => { execFileSync("/usr/bin/soffice", [`-env:UserInstallation=${PROFILE}`, "--headless", "--norestore", "--convert-to", to, "--outdir", outdir, file], { stdio: "pipe", timeout: 180000 }); return path.join(outdir, path.basename(file).replace(/\.[^.]+$/, "." + to)); };
const pdfPages = (pdf) => +(/Pages:\s+(\d+)/.exec(execFileSync("pdfinfo", [pdf]).toString()) || [])[1];

// pptx 내용 뽑기: 슬라이드별 글 · 그림 수 · 노트 글 · 숨김
async function digest(bytes) {
  const z = await JSZip.loadAsync(bytes);
  const pres = await z.file("ppt/presentation.xml").async("string");
  const prels = await z.file("ppt/_rels/presentation.xml.rels").async("string");
  const rid = (id) => new RegExp(`Id="${id}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${id}"`).exec(prels);
  const out = [];
  for (const m of pres.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)) {
    const r = rid(m[1]); const p = "ppt/" + (r[1] || r[2]); const x = await z.file(p).async("string");
    const rels = z.file(p.replace(/([^/]+)$/, "_rels/$1.rels")) ? await z.file(p.replace(/([^/]+)$/, "_rels/$1.rels")).async("string") : "";
    const texts = [...x.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((q) => q[1]).join("");
    const pics = (x.match(/<a:blip r:embed=/g) || []).length;
    const nr = /Target="\.\.\/notesSlides\/([^"]+)"/.exec(rels); let notes = "";
    if (nr) { const nx = await z.file("ppt/notesSlides/" + nr[1]).async("string"); const body = /<p:ph type="body"[\s\S]*?<\/p:sp>/.exec(nx); notes = body ? [...body[0].matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((q) => q[1]).join("") : ""; }
    out.push({ texts, pics, notes, hidden: /<p:sld [^>]*show="0"/.test(x), tbl: (x.match(/<a:tbl>/g) || []).length });
  }
  return out;
}
const norm = (s) => s.replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/[\s ]+/g, "");

function sideBySide(pdfA, pdfB, outName) {
  const d = fs.mkdtempSync(path.join(tmp, "png-"));
  execFileSync("pdftoppm", ["-r", "40", "-png", pdfA, path.join(d, "a")]); execFileSync("pdftoppm", ["-r", "40", "-png", pdfB, path.join(d, "b")]);
  return JSON.parse(execFileSync(PY, ["-c", `
import sys, glob, json
from PIL import Image, ImageChops, ImageStat
d, out = sys.argv[1], sys.argv[2]
A = sorted(glob.glob(f"{d}/a-*.png")); B = sorted(glob.glob(f"{d}/b-*.png"))
res = []; ims = []
for x, y in zip(A, B):
    p, q = Image.open(x).convert("RGB"), Image.open(y).convert("RGB")
    if q.size != p.size: q = q.resize(p.size)
    st = ImageStat.Stat(ImageChops.difference(p, q)); res.append(round(sum(st.mean) / 3, 2)); ims.append((p, q))
w, h = ims[0][0].size
m = Image.new("RGB", (w * 2 + 10, (h + 10) * len(ims)), "#888")
for i, (p, q) in enumerate(ims): m.paste(p, (0, i * (h + 10))); m.paste(q, (w + 10, i * (h + 10)))
m.save(out); print(json.dumps(res))
`, d, path.join(OUT, outName)]).toString());
}

const SAMPLES = [
  { f: "t.ppt", slides: 11, must: ["견본마을 작은 도서관", "A Tiny Library for Everyone", "고맙습니다 · Thank you", "책꽂이", "636,000"], tbl: 1, notes: 11, lim: 8, src: "t.pptx", limSrc: 3 },
  { f: "ppt-more.ppt", slides: 5, must: ["한장 옛 형식 시험", "글머리와 글자 서식", "둘째 수준 들여쓰기", "숨긴 슬라이드의 표", "합쳐진 칸", "바깥 링크"], hidden: [3], tbl: 1, notes: 3, lim: 20 },
];
const times = {};
for (const S of SAMPLES) {
  console.log(`\n■ ${S.f}`);
  const src = fs.readFileSync(path.join(SAM, S.f));
  const t0 = performance.now(); const r = await conv(new Uint8Array(src)); const ms = Math.round(performance.now() - t0); times[S.f] = ms;
  ok(r.bytes instanceof Uint8Array && r.bytes.length > 1000, `변환됨 ${src.length}B → ${r.bytes.length}B, ${ms}ms`);
  ok(Array.isArray(r.warnings) && r.warnings.every((w) => typeof w === "string" && /[가-힣]/.test(w)), `경고는 한국어 문장(${r.warnings.length}개): ${r.warnings.join(" / ")}`);
  const outName = `_conv-${S.f}.pptx`; fs.writeFileSync(path.join(SAM, outName), r.bytes); fs.copyFileSync(path.join(SAM, outName), path.join(OUT, outName.slice(1)));

  // ① 구조
  console.log(" ① 구조 검사");
  const v = await validatePptx(Buffer.from(r.bytes), { python: true, lo: false });
  ok(v.problems.length === 0, `pptx-validate 문제 없음 ${v.problems.slice(0, 3).join(" | ")}`);
  ok(v.info.slides === S.slides, `슬라이드 ${v.info.slides}장(기대 ${S.slides})`);
  ok(!v.info.python || /^\d+ \d+$/.test(v.info.python) || /건너뜀/.test(v.info.python), `python-pptx 로 열림: ${v.info.python}`);
  if (fs.existsSync(XSDPY) && fs.existsSync(path.join(HERE, "ooxml-tools/xsd/all.xsd"))) {
    const f = path.join(tmp, "x.pptx"); fs.writeFileSync(f, r.bytes);
    // PowerPoint 가 실제로 쓰는 buSzPct="100000"(정수) 는 Transitional XSD 의 '%' 무늬와 어긋나므로 뺀다
    const res = execFileSync(XSDPY, ["-I", "-c", "import sys,zipfile\nfrom lxml import etree\nx=etree.XMLSchema(etree.parse(sys.argv[2]))\nz=zipfile.ZipFile(sys.argv[1]);n=0;msg=[]\nfor f in z.namelist():\n  if not(f.startswith('ppt/') and f.endswith('.xml')): continue\n  if not x.validate(etree.fromstring(z.read(f))):\n    for e in x.error_log:\n      if 'buSzPct' in e.message: continue\n      n+=1; msg.append(f+':'+str(e.line)+' '+e.message[:160])\nprint(n); print('\\n'.join(msg[:5]))", f, path.join(HERE, "ooxml-tools/xsd/all.xsd")]).toString().trim().split("\n");
    ok(res[0] === "0", `ECMA-376 XSD(pml·dml) 오류 ${res[0]}개 ${res.slice(1, 3).join(" | ")}`);
  } else console.log("  - XSD 검사 건너뜀(test/ooxml-tools 없음)");
  const xmlAll = []; const z = await JSZip.loadAsync(r.bytes); for (const n of Object.keys(z.files)) if (/\.xml$/.test(n)) xmlAll.push(await z.file(n).async("string"));
  ok(!xmlAll.some((s) => s.includes("�")), "깨진 글자(U+FFFD) 없음");

  // ② 내용 대조
  console.log(" ② 내용 대조(LibreOffice ppt→pptx 와)");
  const mine = await digest(r.bytes);
  const srcCopy = path.join(tmp, S.f); fs.copyFileSync(path.join(SAM, S.f), srcCopy);
  const ref = await digest(fs.readFileSync(lo(srcCopy, "pptx")));
  ok(mine.length === ref.length, `슬라이드 수 같음 ${mine.length}/${ref.length}`);
  const allMine = norm(mine.map((s) => s.texts).join(""));
  for (const m of S.must) ok(allMine.includes(norm(m)), `글 있음: ${m}`);
  let textOk = 0; for (let i = 0; i < Math.min(mine.length, ref.length); i++) { const a = norm(mine[i].texts), b = norm(ref[i].texts).replace(/‹#›|<#>/g, ""); const miss = [...new Set(b.match(/[가-힣A-Za-z0-9]+/g) || [])].filter((w) => !a.includes(w) && !/^\d+$/.test(w)); if (!miss.length) textOk++; else console.log(`    슬라이드 ${i + 1} 에 없는 낱말: ${miss.slice(0, 5).join(", ")}`); }
  ok(textOk === Math.min(mine.length, ref.length), `슬라이드마다 글 일치 ${textOk}/${Math.min(mine.length, ref.length)}`);
  const pm = mine.reduce((a, s) => a + s.pics, 0), pr = ref.reduce((a, s) => a + s.pics, 0);
  ok(pm >= pr && pm > 0, `그림 수 ${pm}(LibreOffice ${pr})`);
  const nm = mine.filter((s) => s.notes).length, nr = ref.filter((s) => norm(s.notes)).length;
  ok(nm === S.notes && nm >= nr, `노트 있는 슬라이드 ${nm}(기대 ${S.notes}, LibreOffice ${nr})`);
  let notesOk = true; for (let i = 0; i < mine.length; i++) if (norm(ref[i] ? ref[i].notes : "") && !norm(mine[i].notes).includes(norm(ref[i].notes).slice(0, 10))) notesOk = false;
  ok(notesOk, "노트 글 일치");
  ok(mine.reduce((a, s) => a + s.tbl, 0) >= S.tbl, `표(a:tbl) ${mine.reduce((a, s) => a + s.tbl, 0)}개`);
  if (S.hidden) ok(S.hidden.every((i) => mine[i].hidden) && mine.filter((s) => s.hidden).length === S.hidden.length, `숨긴 슬라이드 ${S.hidden.map((i) => i + 1).join(",")}`);

  // ③ 그림으로 비교
  console.log(" ③ LibreOffice 렌더 비교");
  const conv1 = path.join(tmp, "conv-" + S.f.replace(/\.ppt$/, ".pptx")); fs.writeFileSync(conv1, r.bytes);
  const pdfA = lo(srcCopy, "pdf"), pdfB = lo(conv1, "pdf");
  const pa = pdfPages(pdfA), pb = pdfPages(pdfB);
  ok(pa === pb, `PDF 쪽 수 같음 ${pb}/${pa}(숨긴 슬라이드 빠짐)`);
  fs.copyFileSync(pdfB, path.join(OUT, S.f + ".conv.pdf"));
  const base = S.f.replace(/\.ppt$/, "");
  const diffs = sideBySide(pdfA, pdfB, base + "-side.png");
  console.log(`    쪽별 평균 차이(0=같음): ${diffs.join(" ")}`);
  // LibreOffice 는 자기가 써낸 .ppt 의 사용자 정의 도형(둥근 상자 · 화살표 · 별 등)을 스스로 못 그려 빈칸으로 둔다 — 우리 결과가 오히려 더 그려서 차이가 난다
  ok(diffs.every((d) => d < S.lim), `원본 ppt 렌더와 비슷함(쪽마다 평균 차이 < ${S.lim}) — 나란히: test/out/conv-ppt/${base}-side.png`);
  if (S.src) { // 처음 pptx(원본) 렌더와도 비교
    const pdfC = lo(path.join(SAM, S.src), "pdf");
    const d2 = sideBySide(pdfC, pdfB, base + "-vs-source.png");
    console.log(`    처음 pptx 와 쪽별 평균 차이: ${d2.join(" ")}`);
    ok(d2.every((d) => d < S.limSrc), `처음 ${S.src} 렌더와 비슷함(< ${S.limSrc}) — 나란히: test/out/conv-ppt/${base}-vs-source.png`);
  }

  // ④ 우리 편집기에서 열기
  console.log(" ④ 편집기에서 열기");
  const t = await open(outName, { width: 1500, height: 950 }); const P = t.page; await P.waitForTimeout(800);
  const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
  ok(t.errors.length === 0, `페이지 오류 없음 ${t.errors.slice(0, 2).join(" | ")}`);
  ok(t.external.length === 0, `바깥 요청 없음 ${t.external.slice(0, 2).join(" ")}`);
  ok((await api("count")) === S.slides, `편집기 슬라이드 ${await api("count")}장`);
  const sw = await P.evaluate(() => Math.max(0, ...[...document.querySelectorAll(".px-slide")].map((e) => e.getBoundingClientRect().width)));
  ok(sw > 300, `슬라이드 보임(너비 ${Math.round(sw)}px)`);
  ok((await P.locator(".px-thumb").count()) === S.slides, `축소판 ${await P.locator(".px-thumb").count()}개`);
  const txt = await P.evaluate(() => { const a = [...document.querySelectorAll(".px-slide")].sort((x, y) => y.getBoundingClientRect().width - x.getBoundingClientRect().width)[0]; return a ? a.innerText || "" : ""; });
  ok(/[가-힣]/.test(txt) && !txt.includes("�"), `첫 슬라이드 한글 보임: ${txt.replace(/\s+/g, " ").slice(0, 40)}`);
  const msgs = (await t.msgs()).map((m) => m.msg || "").join(" ");
  ok(!/열기 실패/.test(msgs), "열기 실패 없음");
  await t.shot(`out/conv-ppt/editor-${base}-1.png`);
  const second = S.f === "t.ppt" ? 5 : 2;
  await P.locator(".px-thumb").nth(second).click(); await P.waitForTimeout(400);
  await t.shot(`out/conv-ppt/editor-${base}-${second + 1}.png`);
  ok(t.errors.length === 0, "슬라이드 옮겨도 오류 없음");
  await t.close();
}

// 오류 처리
console.log("\n■ 알아볼 수 있는 오류");
const expectErr = async (bytes, re, label) => { try { await conv(bytes); ok(false, `${label}: 오류가 나야 함`); } catch (e) { ok(re.test(e.message) && /[가-힣]/.test(e.message), `${label}: ${e.message}`); } };
await expectErr(new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9]), /PowerPoint|파일/, "아무 바이트");
await expectErr(new Uint8Array(fs.readFileSync(path.join(SAM, "t.pptx"))), /pptx/, "pptx 를 ppt 로");
await expectErr(new Uint8Array(fs.readFileSync(path.join(SAM, "formulas.xls"))), /PowerPoint 문서가 아닙니다/, "엑셀 xls");
// 암호: Current User 의 headerToken 을 암호 표시로 바꾼 사본
{
  const CFB = globalThis.XLSX.CFB; const c = CFB.read(fs.readFileSync(path.join(SAM, "t.ppt")), { type: "buffer" });
  const cu = CFB.find(c, "Current User"); const b = Buffer.from(cu.content); b.writeUInt32LE(0xF3D1C4DF, 12); cu.content = b;
  const enc = CFB.write(c, { type: "buffer" });
  await expectErr(new Uint8Array(enc), /암호/, "암호 걸린 파일");
}
// PowerPoint 95: PowerPoint Document 대신 옛 스트림만 있는 복합 문서
{
  const CFB = globalThis.XLSX.CFB; const c = CFB.utils.cfb_new(); CFB.utils.cfb_add(c, "PP40", Buffer.from("old")); CFB.utils.cfb_add(c, "Header", Buffer.from("x"));
  await expectErr(new Uint8Array(CFB.write(c, { type: "buffer" })), /95/, "PowerPoint 95");
}

fs.rmSync(tmp, { recursive: true, force: true });
stop();
console.log(`\n변환 시간: ${Object.entries(times).map(([k, v]) => `${k} ${v}ms`).join(", ")}`);
console.log(`\n${fails ? "실패" : "통과"}: ${pass}개 통과, ${fails}개 실패`);
process.exit(fails ? 1 : 0);
