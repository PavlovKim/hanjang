// 옛 PowerPoint(.ppt, 97–2003) 견본 만들기 — node test/gen/make-ppt-samples.mjs
//   test/samples/t.ppt        : t.pptx(견본 발표) 를 LibreOffice 로 .ppt 로 바꾼 것
//   test/samples/ppt-more.ppt : 자리표시자(제목·본문 글머리 수준) · 회전/뒤집기 · 그러데이션 · 화살표 선 · 묶음 · 병합 표 · 숨긴 슬라이드 · 전환 · 노트 · 그림 · 하이퍼링크
// LibreOffice 는 시험 도구로만 쓴다(변환기는 LibreOffice 코드를 쓰지 않는다). 다른 작업과 겹치지 않게 혼자 쓰는 프로필로 돈다.
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import { execFileSync } from "node:child_process";
import { deckFromBlank, run, para, ph, sp, pic, table, SAM, xf, RT } from "./pptx-lib.mjs";

const PROFILE = "file:///tmp/claude-1000/lo-ppt";
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "mkppt-"));
function toPpt(src, outName) {
  const base = path.basename(src).replace(/\.pptx$/, "");
  const work = path.join(tmp, base + ".pptx"); if (path.resolve(src) !== work) fs.copyFileSync(src, work);
  execFileSync("/usr/bin/soffice", [`-env:UserInstallation=${PROFILE}`, "--headless", "--norestore", "--convert-to", "ppt", "--outdir", tmp, work], { stdio: "pipe", timeout: 180000 });
  const out = path.join(SAM, outName); fs.copyFileSync(path.join(tmp, base + ".ppt"), out);
  const n = fs.statSync(out).size; if (n > 1024 * 1024) throw new Error(`${outName} 가 1MB 를 넘음(${n})`);
  console.log("만듦", out, n + "B");
}

// 1) t.ppt
toPpt(path.join(SAM, "t.pptx"), "t.ppt");

// 2) ppt-more.ppt
const W = 12192000;
const t = (s, o) => para(run(s, o));
const lv = (s, lvl, o) => `<a:p><a:pPr lvl="${lvl}"/>${run(s, o)}</a:p>`;
const gradSp = (id, name, x, y, w, h, prst, a, b, ang) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xf(x, y, w, h)}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="${a}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${b}"/></a:gs></a:gsLst><a:lin ang="${ang}" scaled="0"/></a:gradFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;
const shape = (id, name, x, y, w, h, prst, fill, o = {}) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${o.rot ? ` rot="${o.rot}"` : ""}${o.flipH ? ' flipH="1"' : ""}${o.flipV ? ' flipV="1"' : ""}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>${o.line ? `<a:ln w="25400"><a:solidFill><a:srgbClr val="${o.line}"/></a:solidFill></a:ln>` : "<a:ln><a:noFill/></a:ln>"}</p:spPr>${o.text ? `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>${run(o.text, { color: "FFFFFF", sz: 1800, b: true })}</a:p></p:txBody>` : ""}</p:sp>`;
const arrow = (id, x, y, w, h) => `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="화살표 ${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xf(x, y, w, h)}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="38100"><a:solidFill><a:srgbClr val="C0392B"/></a:solidFill><a:prstDash val="dash"/><a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>`;
const group = (id, x, y, inner) => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="묶음 ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="2400000" cy="1200000"/><a:chOff x="0" y="0"/><a:chExt cx="2400000" cy="1200000"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`;
const zip = await deckFromBlank({
  title: "한장 옛 형식 시험",
  slides: [
    { layout: 1, notes: "첫 장 노트 — 인사하고 시험 목적을 말한다.",
      body: ph(2, "제목 1", 'type="ctrTitle"', [t("한장 옛 형식 시험 · Legacy PPT")]) + ph(3, "부제목 2", 'type="subTitle" idx="1"', [t("견본 문서 — 지어낸 내용만")]) },
    { layout: 2, notes: "글머리 수준 셋, 굵게·기울임·밑줄·색 글자.", extra: '<p:transition spd="med"><p:push dir="u"/></p:transition>',
      body: ph(2, "제목 1", 'type="title"', [t("글머리와 글자 서식")]) +
        ph(3, "내용 개체 틀 2", 'idx="1"', [lv("첫째 수준 · First level", 0), lv("둘째 수준 들여쓰기", 1), lv("셋째 수준 Third", 2),
          `<a:p>${run("굵게 ", { b: true })}${run("기울임 ", { i: true })}${run("밑줄 ", { u: true })}${run("빨간 글자", { color: "C0392B" })}</a:p>`]) },
    { layout: 4, extra: '<p:transition spd="slow"><p:fade/></p:transition>',
      body: shape(2, "회전 사각형", 700000, 900000, 2000000, 1200000, "rect", "2E86C1", { rot: 1800000, text: "30도" }) +
        shape(3, "뒤집은 삼각형", 3400000, 800000, 1600000, 1600000, "rtTriangle", "27AE60", { flipH: true }) +
        gradSp(4, "그러데이션 타원", 5600000, 800000, 2200000, 1500000, "ellipse", "F1C40F", "E67E22", 0) +
        shape(5, "둥근 사각형", 8400000, 800000, 2600000, 1400000, "roundRect", "8E44AD", { text: "둥근 상자", line: "4A235A" }) +
        arrow(6, 900000, 3300000, 4200000, 0) +
        group(7, 6000000, 3000000, shape(8, "묶음 안 1", 0, 0, 1100000, 1200000, "ellipse", "E74C3C") + shape(9, "묶음 안 2", 1300000, 0, 1100000, 1200000, "star5", "34495E")) +
        sp(10, "설명 글상자", 700000, 4800000, 10000000, 700000, { txBox: true, paras: [t("도형 · 회전 · 뒤집기 · 그러데이션 · 화살표 · 묶음 시험", { sz: 2000 })] }) },
    { layout: 3, hidden: true, notes: "숨긴 슬라이드 — 표 병합 시험.",
      body: ph(2, "제목 1", 'type="title"', [t("숨긴 슬라이드의 표")]) +
        table(3, "표 1", 900000, 1700000, [2600000, 2600000, 2600000], 600000, [
          [{ t: "구분", fill: "1F618D" }, { t: "상반기", fill: "1F618D" }, { t: "하반기", fill: "1F618D" }],
          ["책", "120", "150"],
          [{ t: "합쳐진 칸", gridSpan: 2 }, { hMerge: true }, "270"],
        ]) },
    { layout: 4, bg: '<a:solidFill><a:srgbClr val="EAF2F8"/></a:solidFill>', rels: [["rId2", RT("image"), "../media/ppt-more.png"], ["rId3", RT("hyperlink"), "https://example.com/", true]],
      files: {},
      body: pic(2, "그림 1", "rId2", 900000, 900000, 3000000, 3000000, "견본 그림") +
        `<p:sp><p:nvSpPr><p:cNvPr id="3" name="링크 글상자"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xf(4500000, 1500000, 6500000, 900000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" sz="2400" dirty="0"/><a:t>바깥 링크: </a:t></a:r><a:r><a:rPr lang="en-US" sz="2400" dirty="0"><a:hlinkClick r:id="rId3"/></a:rPr><a:t>example.com</a:t></a:r></a:p></p:txBody></p:sp>` },
  ],
  files: { "ppt/media/ppt-more.png": fs.readFileSync(path.join(SAM, "pptx-img.png")) },
  defaults: { png: "image/png" },
});
void W;
const more = path.join(tmp, "ppt-more.pptx");
fs.writeFileSync(more, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
toPpt(more, "ppt-more.ppt");
fs.rmSync(tmp, { recursive: true, force: true });
