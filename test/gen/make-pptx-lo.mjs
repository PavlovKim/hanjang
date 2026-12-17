// LibreOffice 가 써낸 pptx 견본 셋 만들기 — node test/gen/make-pptx-lo.mjs → test/samples/pptx-lo-{Beehive,Focus,Vivid}.pptx
// 빈 서식에서 테마 색 · 마스터 배경 · 마스터 장식 도형을 바꾼 덱을 짜고, 레이아웃을 여러 개 쓰는 슬라이드를 넣은 뒤
// LibreOffice 로 pptx → pptx 변환한다. LibreOffice 는 쓰인 레이아웃마다 마스터를 따로 써내므로
// 「마스터 여러 개 · 테마 여러 개 · LibreOffice 식 구조(10080625×5670550)」 덱이 된다. 이름은 꾸밈 이름일 뿐 LibreOffice 서식을 쓰지 않는다.
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import { execFileSync } from "node:child_process";
import { deckFromBlank, run, para, ph, sp, SAM, xf } from "./pptx-lib.mjs";

const W = 10080625, H = 5670550;
const THEMES = {
  Beehive: { colors: ["3B2F1E", "FFF8E7", "E0A100", "C46A00", "8C5A2B", "F2C14E", "6B8E23", "A0522D"], bg: "FFF8E7",
    deco: (c) => [0, 1, 2, 3].map((i) => sp(100 + i, "벌집 " + (i + 1), W - 2200000 + (i % 2) * 700000, 300000 + i * 560000, 800000, 700000, { prst: "hexagon", fill: i % 2 ? c[3] : c[2] })).join("") },
  Focus: { colors: ["FFFFFF", "1E2A38", "4FC3F7", "29B6F6", "0288D1", "B3E5FC", "FFB300", "90A4AE"], bg: "1E2A38", dark: true,
    deco: (c) => sp(100, "초점 띠", 0, H - 300000, W, 300000, { fill: c[2] }) + sp(101, "초점 원", W - 1300000, 250000, 1000000, 1000000, { prst: "donut", fill: c[3] }) },
  Vivid: { colors: ["222222", "FFFFFF", "E53935", "8E24AA", "1E88E5", "43A047", "FDD835", "FB8C00"], bg: "FFFFFF",
    deco: (c) => [2, 3, 4, 5, 6, 7].map((k, i) => sp(100 + i, "색 띠 " + (i + 1), Math.round(i * W / 6), 0, Math.round(W / 6), 180000, { fill: c[k] })).join("") },
};
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "pxlo-"));
for (const [name, th] of Object.entries(THEMES)) {
  const fg = th.dark ? "FFFFFF" : "222222";
  const t = (s, o = {}) => para(run(s, { color: fg, ...o }));
  const zip = await deckFromBlank({
    size: [W, H], title: `한장 견본 — ${name} 꾸밈`,
    slides: [
      { layout: 1, body: ph(2, "제목 1", 'type="ctrTitle"', [t(`한장 견본 발표 · ${name}`)], xf(800000, 1300000, 8400000, 1400000)) + ph(3, "부제목 2", 'type="subTitle" idx="1"', [t("테마 색 · 마스터 장식 시험 / Theme test")], xf(800000, 2900000, 8400000, 900000)) },
      { layout: 2, body: ph(2, "제목 1", 'type="title"', [t("목록 레이아웃")], xf(600000, 400000, 8800000, 900000)) + ph(3, "내용 개체 틀 2", 'idx="1"', [t("첫째 줄 — 테마 글꼴"), t("둘째 줄 · Second line"), para(run("강조 색 글자", { color: th.colors[2], b: true }))], xf(600000, 1450000, 8800000, 3500000)) },
      { layout: 3, body: ph(2, "제목 1", 'type="title"', [t("제목만 레이아웃")], xf(600000, 400000, 8800000, 900000)) + [2, 3, 4, 5].map((k, i) => sp(10 + i, `강조 ${k - 1}`, 600000 + i * 2200000, 1800000, 1900000, 1900000, { prst: "roundRect", fill: th.colors[k], anchor: "ctr", paras: [para(run(`accent${k - 1}`, { color: "FFFFFF", sz: 1600 }), { algn: "ctr" })] })).join("") },
      { layout: 4, body: sp(10, "빈 화면 글", 600000, 2200000, 8800000, 1000000, { anchor: "ctr", paras: [para(run("빈 화면 레이아웃 · Blank", { color: fg, sz: 2800 }), { algn: "ctr" })] }) },
    ],
  });
  // 테마 색 · 이름
  let theme = await zip.file("ppt/theme/theme1.xml").async("string");
  const keys = ["dk1", "lt1", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
  keys.forEach((k, i) => { theme = theme.replace(new RegExp(`<a:${k}>[\\s\\S]*?</a:${k}>`), `<a:${k}><a:srgbClr val="${th.colors[i]}"/></a:${k}>`); });
  theme = theme.replace(/<a:clrScheme name="[^"]*"/, `<a:clrScheme name="한장 ${name}"`).replace(/<a:theme ([^>]*)name="[^"]*"/, `<a:theme $1name="한장 ${name}"`);
  zip.file("ppt/theme/theme1.xml", theme);
  // 마스터 배경 · 장식
  let m = await zip.file("ppt/slideMasters/slideMaster1.xml").async("string");
  m = m.replace(/<p:bg>[\s\S]*?<\/p:bg>/, `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${th.bg}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`);
  m = m.replace(/(<p:spTree>[\s\S]*?<\/p:grpSpPr>)/, `$1${th.deco(th.colors)}`);
  zip.file("ppt/slideMasters/slideMaster1.xml", m);
  const src = path.join(tmp, `pptx-lo-${name}.pptx`), outDir = path.join(tmp, "out");
  fs.writeFileSync(src, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  execFileSync("soffice", ["-env:UserInstallation=file://" + path.join(tmp, "lo-profile"), "--headless", "--convert-to", "pptx", "--outdir", outDir, src], { stdio: "ignore", timeout: 180000 });
  fs.copyFileSync(path.join(outDir, `pptx-lo-${name}.pptx`), path.join(SAM, `pptx-lo-${name}.pptx`));
  console.log("만듦", `pptx-lo-${name}.pptx`, fs.statSync(path.join(SAM, `pptx-lo-${name}.pptx`)).size + "B");
}
fs.rmSync(tmp, { recursive: true, force: true });
