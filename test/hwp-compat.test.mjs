// 호환성: 여러 기능을 넣고 저장한 파일을 바깥 도구로 검사 (node test/hwp-compat.test.mjs)
//  hwpx — zip 구조(mimetype 맨 앞·무압축) · 모든 XML 이 바른 XML · 목록(content.hpf) 의 파일이 다 있음 · binaryItemIDRef/chartIDRef 가 가리키는 것이 있음 · rhwp 로 다시 열기
//  hwp  — pyhwp(test/.venv, AGPL, 시험 전용·확장에 안 들어감)의 hwp5proc ls · hwp5txt 가 오류 없이 읽고 글이 같음 · rhwp 로 다시 열기
import { open, ok, finish, D, clickAt, bodyPara, dlgFill, dlgOk, fs, path, HERE } from "./hwp-help.mjs";
import { execFileSync } from "node:child_process";
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");
const { DOMParser } = require("../build/node_modules/@xmldom/xmldom");
const VENV = path.join(HERE, ".venv", "bin");
const hasPyhwp = fs.existsSync(path.join(VENV, "hwp5txt"));
const MARK = "호환시험글자";

// 기능 잔뜩 넣기 (편집기 기능으로)
async function build(t, ext) {
  const P = await bodyPara(t);
  await clickAt(t, P, await D(t, "return doc.getParagraphLength(0,arg)", P));
  await t.page.keyboard.press("Enter"); await t.page.keyboard.type(MARK + " 사과 바나나");
  const Q = P + 1;
  await D(t, "T.insertTable(2,2)");
  await D(t, "T.pos={sec:0,para:arg,off:3}; T.anchor={sec:0,para:arg,off:0}", Q);
  await t.page.keyboard.press("Control+k"); await t.page.keyboard.press("h"); await dlgFill(t, { uri: "https://example.com/" }); await dlgOk(t);
  await D(t, "T.pos={sec:0,para:arg,off:6}; T.anchor={sec:0,para:arg,off:4}", Q);
  await t.page.keyboard.press("Control+n"); await t.page.keyboard.press("o"); await dlgFill(t, { text: "메모" }); await dlgOk(t);
  await D(t, "T.pos={sec:0,para:arg,off:1}", Q);
  await t.page.keyboard.press("Control+k"); await t.page.keyboard.press("b"); await dlgFill(t, { name: "북" }); await dlgOk(t, "넣기");
  await t.page.keyboard.press("Control+n"); await t.page.keyboard.press("n"); await dlgFill(t, { text: "각주글" }); await dlgOk(t);
  await D(t, "T.pos={sec:0,para:arg,off:doc.getParagraphLength(0,arg)}", Q);
  await D(t, "T.insertShape('ellipse')"); await D(t, "T.selObj=null");
  await D(t, "T.pos={sec:0,para:arg,off:doc.getParagraphLength(0,arg)}", Q);
  await D(t, "T.insertPrst('star5')"); await D(t, "T.selObj=null");
  await t.page.keyboard.press("Control+n"); await t.page.keyboard.press("h"); await dlgFill(t, { text: "머리 {쪽}" }); await dlgOk(t);
  await t.page.keyboard.press("Control+3");
  await D(t, "T.pos={sec:0,para:arg,off:0}", Q);
  if (ext === "hwpx") { await t.page.keyboard.press("Control+n"); await t.page.keyboard.press("c"); await t.page.waitForSelector(".fx-dlg"); await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForTimeout(1200); }
  return t.errors.length === 0;
}
const textOf = (t) => D(t, "const o=[];for(let s=0;s<doc.getSectionCount();s++)for(let i=0;i<doc.getParagraphCount(s);i++)o.push(doc.getTextRange(s,i,0,doc.getParagraphLength(s,i)));return o.join('\\n')");

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 호환`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  ok(await build(t, ext), "기능 넣기 오류 없음 " + t.errors.join(" | ").slice(0, 200));
  const pages = await D(t, "return doc.pageCount()"), text = await textOf(t);
  const bytes = Buffer.from(await t.save(`out/compat.${ext}`));
  const file = path.join(HERE, "out", `compat.${ext}`); fs.writeFileSync(file, bytes);
  if (ext === "hwpx") {
    const zip = await JSZip.loadAsync(bytes);
    ok(bytes.slice(30, 38).toString() === "mimetype" && bytes.readUInt16LE(8) === 0, "mimetype 이 맨 앞 · 무압축");
    ok((await zip.file("mimetype").async("string")) === "application/hwp+zip", "mimetype 내용");
    let bad = [];
    const xmls = Object.keys(zip.files).filter((n) => /\.(xml|hpf|rdf)$/i.test(n));
    for (const n of xmls) {
      const s = await zip.file(n).async("string"); let err = null;
      new DOMParser({ onError: (lvl, msg) => { if (lvl !== "warning") err = msg; } }).parseFromString(s, "application/xml");
      if (err) bad.push(n + ": " + String(err).slice(0, 80));
    }
    ok(!bad.length, `XML ${xmls.length}개 모두 바른 XML ${bad.join(" / ")}`);
    const hpf = await zip.file("Contents/content.hpf").async("string");
    const items = [...hpf.matchAll(/<opf:item [^>]*id="([^"]+)"[^>]*href="([^"]+)"/g)].map((m) => ({ id: m[1], href: m[2] }));
    const missing = items.filter((i) => !zip.file(i.href));
    ok(items.length > 0 && !missing.length, `목록 항목 ${items.length}개가 zip 에 다 있음 ${missing.map((m) => m.href).join(",")}`);
    const secs = Object.keys(zip.files).filter((n) => /Contents\/section\d+\.xml$/.test(n));
    const ids = new Set(items.map((i) => i.id)); const refs = [], charts = [];
    for (const n of secs) { const s = await zip.file(n).async("string"); for (const m of s.matchAll(/binaryItemIDRef="([^"]+)"/g)) refs.push(m[1]); for (const m of s.matchAll(/chartIDRef="([^"]+)"/g)) charts.push(m[1]); }
    const dang = refs.filter((r) => !ids.has(r));
    ok(!dang.length, `binaryItemIDRef ${refs.length}개 모두 목록에 있음 ${dang.join(",")}`);
    ok(charts.length >= 1 && charts.every((c) => zip.file(c)), `chartIDRef ${charts.length}개 파일 있음`);
    const sec0 = await zip.file("Contents/section0.xml").async("string");
    ok(sec0.includes("사과 바나나"), "본문 XML 에 넣은 글");
    ok(/<hp:fieldBegin[^>]*type="HYPERLINK"/.test(sec0) || /HYPERLINK|hyperlink/.test(sec0), "하이퍼링크 필드 저장");
    ok(/<hp:footNote/.test(sec0), "각주 저장");
    ok(/<hp:ellipse|<hp:polygon/.test(sec0), "도형(타원·다각형) 저장");
  } else {
    ok(bytes.slice(0, 8).equals(Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])), "CFB(복합 문서) 머리");
    if (hasPyhwp) {
      let ls = "", txt = "", e1 = null;
      try { ls = execFileSync(path.join(VENV, "hwp5proc"), ["ls", file], { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] }); } catch (e) { e1 = e.stderr || e.message; }
      ok(!e1 && /FileHeader/.test(ls) && /BodyText\/Section0/.test(ls) && /DocInfo/.test(ls), `pyhwp hwp5proc ls — 스트림 ${ls.split("\n").filter(Boolean).length}개 ${e1 ? String(e1).slice(0, 200) : ""}`);
      try { txt = execFileSync(path.join(VENV, "hwp5txt"), [file], { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] }); } catch (e) { e1 = e.stderr || e.message; }
      ok(!e1 && txt.includes("사과 바나나"), `pyhwp hwp5txt 로 읽힘 · 넣은 글 있음 ${e1 ? String(e1).slice(0, 200) : ""}`);
      try { execFileSync(path.join(VENV, "hwp5proc"), ["models", file, "BodyText/Section0"], { stdio: ["ignore", "ignore", "pipe"] }); ok(true, "pyhwp 본문 레코드 해석 오류 없음"); }
      catch (e) { ok(false, "pyhwp 본문 레코드 해석 " + String(e.stderr || e.message).slice(-300)); }
    } else console.log("  (test/.venv 의 pyhwp 가 없어 건너뜀)");
  }
  // rhwp 로 다시 열기
  const name = `_cp${Date.now() % 100000}.${ext}`; fs.writeFileSync(path.join(HERE, "samples", name), bytes);
  try {
    const u = await open(name); await u.page.waitForTimeout(300);
    const pu = await D(u, "return doc.pageCount()"); const praw = await D(u, "return new (Object.getPrototypeOf(doc).constructor)(doc.exportHwp ? (arg=='hwp'? doc.exportHwp(): doc.exportHwpx()) : null).pageCount()", ext).catch(() => -1);
    // rhwp 는 편집 중에 새로 넣은 표의 쪽 배치가 저장·다시 열기 뒤와 한 쪽까지 다를 수 있다(엔진 한계 — 보고서에 적음).
    // 그래서 「다시 연 파일을 한 번 더 저장·열기 해도 쪽 수가 그대로」(저장이 안정적인지)와 차이가 한 쪽 안인지를 본다.
    ok(pu === praw && Math.abs(pu - pages) <= 1, `다시 열기: 쪽 수 안정 (편집 중 ${pages} → 다시 연 뒤 ${pu} → 한 번 더 ${praw})`);
    ok(await textOf(u) === text, "다시 열기: 글 같음");
    ok(u.errors.length === 0, "다시 열기 오류 없음");
    await u.close();
  } finally { fs.unlinkSync(path.join(HERE, "samples", name)); }
  await t.close();
}
finish();
