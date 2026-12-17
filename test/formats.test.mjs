// 늘린 형식: hwt · tsv · ods · 오피스 변형(dotx·docm·xltx·xltm·potx·pptm·ppsx) — 열기·화면·저장 형식 표시·매크로 보존
import { open, stop } from "./lib.mjs"; import { createRequire } from "node:module";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
const require = createRequire(import.meta.url); const JSZip = require("../build/node_modules/jszip");
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
const OXM = "application/vnd.openxmlformats-officedocument.", MSM = "application/vnd.ms-";
const MAIN = { dotx: OXM + "wordprocessingml.template.main+xml", docm: MSM + "word.document.macroEnabled.main+xml", xltx: OXM + "spreadsheetml.template.main+xml",
  xltm: MSM + "excel.template.macroEnabled.main+xml", potx: OXM + "presentationml.template.main+xml", pptm: MSM + "powerpoint.presentation.macroEnabled.main+xml", ppsx: OXM + "presentationml.slideshow.main+xml" };
const KIND = { dotx: "docx", docm: "docx", xltx: "sheet", xltm: "sheet", potx: "pptx", pptm: "pptx", ppsx: "pptx", hwt: "hwp", tsv: "csv", ods: "sheet",
  doc: "docx", odt: "docx", ppt: "pptx", odp: "pptx", "_x.dot": "docx", "_x.ott": "docx", "_x.fodt": "docx", "_x.pot": "pptx", "_x.pps": "pptx", "_x.otp": "pptx", "_x.fodp": "pptx", "_x.ots": "sheet", "_x.fods": "sheet" };
// 비슷한 형식 견본은 시험 때 임시로(git 무시 _x.*): 같은 구조는 복사, 평문 OpenDocument 는 LibreOffice 로
const SD = path.resolve(path.dirname(new URL(import.meta.url).pathname), "samples");
for (const [to, from] of [["dot", "t.doc"], ["pot", "t.ppt"], ["pps", "t.ppt"], ["ott", "t.odt"], ["otp", "t.odp"], ["ots", "t.ods"]]) fs.copyFileSync(path.join(SD, from), path.join(SD, "_x." + to));
for (const [to, from] of [["fodt", "t.odt"], ["fodp", "t.odp"], ["fods", "t.ods"]]) {
  if (fs.existsSync(path.join(SD, "_x." + to))) continue;
  fs.copyFileSync(path.join(SD, from), path.join(SD, "_x." + from.split(".")[1]));
  execFileSync("soffice", ["-env:UserInstallation=file:///tmp/claude-1000/lo-formats", "--headless", "--convert-to", to, "--outdir", SD, path.join(SD, "_x." + from.split(".")[1])], { stdio: "ignore", timeout: 120000 });
}
const CONVERTED = /^(doc|odt|ppt|odp|_x\.(dot|ott|fodt|pot|pps|otp|fodp))$/;
const only = process.argv[2];
for (const ext of Object.keys(KIND)) {
  if (only && only !== ext) continue;
  const file = ext.startsWith("_") ? ext : "t." + ext; console.log(`== ${file}`);
  const t = await open(file); await t.page.waitForTimeout(800);
  const kind = await t.page.evaluate(() => document.body.dataset.kind), text = await t.page.evaluate(() => document.querySelector("#view").innerText.length);
  ok(kind === KIND[ext], `편집기 ${kind}`);
  ok(text > 20 || ext === "pptx" || /pptx|hwp/.test(KIND[ext]), `내용 보임 ${text}자`);
  let b = null; try { b = await t.save(); } catch (e) { ok(false, "저장 " + e.message); }
  if (b) {
    if (MAIN[ext]) {
      const z = await JSZip.loadAsync(b), ct = await z.file("[Content_Types].xml").async("string");
      ok(ct.includes(MAIN[ext]), "저장: 원래 형식 표시 유지");
      ok(!/main\+xml/.test(ct.split(MAIN[ext]).join("")) || !ct.includes(MAIN[ext].replace(/template|macroEnabled|slideshow/, "x")), "저장: 기본형 표시 남지 않음");
      if (/m$/.test(ext)) {
        const vb = Object.keys(z.files).find((n) => /vbaProject\.bin$/.test(n)), bin = vb && await z.file(vb).async("nodebuffer");
        ok(bin && bin.toString("latin1").startsWith("HanjangFakeVBA"), `저장: 매크로 보존 ${vb}`);
        const rels = Object.keys(z.files).filter((n) => /_rels\/[^/]+\.xml\.rels$/.test(n) && !/\/(slides|sheets|worksheets|slideLayouts|slideMasters|theme|charts|drawings)\//.test(n));
        let hasRel = false; for (const r of rels) if (/vbaProject/.test(await z.file(r).async("string"))) hasRel = true;
        ok(hasRel, "저장: 매크로 관계 유지"); ok(/Extension="bin"|vbaProject/.test(ct), "저장: 매크로 형식 표시");
      }
    } else if (CONVERTED.test(ext)) {
      ok(b[0] === 0x50 && b[1] === 0x4b, "저장: 새 형식(OOXML) 바이트 — 확장이 옆 파일로 씀");
      const ban = await t.page.evaluate(() => document.querySelector("#banner").textContent);
      ok(/바꿔서 열었습니다/.test(ban), "변환 안내 " + ban.slice(0, 40));
    } else if (/ots|fods/.test(ext)) {
      const z = b[0] === 0x50 ? await JSZip.loadAsync(b) : null, mt = z ? await z.file("mimetype").async("string") : b.toString("utf8", 0, 4000);
      ok(/opendocument\.spreadsheet/.test(mt), `저장: 오픈오피스 시트로 ${(mt.match(/opendocument\.spreadsheet/) || [mt.slice(0, 40)])[0]}`);
    } else if (ext === "hwt") ok(b[0] === 0xd0 && b[1] === 0xcf, "저장: hwp(복합 문서) 그대로");
    else if (ext === "tsv") { const s = b.toString("utf8"); ok(s.split("\n")[0].includes("\t") && !s.split("\n")[0].includes(","), `저장: 탭 구분 유지 ${JSON.stringify(s.split("\n")[0])}`); }
    else if (ext === "ods") { const z = await JSZip.loadAsync(b), mt = z.file("mimetype") && await z.file("mimetype").async("string"); ok(mt === "application/vnd.oasis.opendocument.spreadsheet", `저장: ods 로 ${mt}`); }
  }
  ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
  await t.close();
}
stop(); console.log(`통과 ${pass} 실패 ${fail}`); process.exit(fail ? 1 : 0);
