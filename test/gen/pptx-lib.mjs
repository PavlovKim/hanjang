// 파워포인트 견본 생성기 공용 도구 — 빈 서식(ext/media/templates/blank.pptx)에서 덱을 짠다.
// deckFromBlank({ slides:[{ layout, body, rels, extra, bg, notes }], files, defaults, overrides, size, title })
//   layout 1 제목 슬라이드 · 2 제목 및 내용 · 3 제목만 · 4 빈 화면
//   rels: [[id, 형식, 대상, 바깥?]] (rId1 은 레이아웃 몫) · notes: 노트 글(있으면 notesSlideN.xml)
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url"; import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
export const JSZip = require("../../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url));
export const ROOT = path.resolve(HERE, "../.."), SAM = path.join(ROOT, "test/samples");
export const NS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
export const RT = (s) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + s;
export const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`;
export const GRP = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
export const xf = (x, y, w, h, rot) => `<a:xfrm${rot ? ` rot="${rot}"` : ""}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
export const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
export const rels = (list) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, t, tg, ext]) => `<Relationship Id="${id}" Type="${t}" Target="${tg}"${ext ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`;
const CTP = "application/vnd.openxmlformats-officedocument.presentationml.";

// 글 한 줄(run) · 문단
export const run = (t, o = {}) => `<a:r><a:rPr lang="${o.lang || "ko-KR"}" altLang="en-US"${o.sz ? ` sz="${o.sz}"` : ""}${o.b ? ' b="1"' : ""}${o.i ? ' i="1"' : ""}${o.u ? ' u="sng"' : ""} dirty="0">${o.color ? `<a:solidFill><a:srgbClr val="${o.color}"/></a:solidFill>` : ""}${o.font ? `<a:latin typeface="${o.font}"/><a:ea typeface="${o.font}"/>` : ""}</a:rPr><a:t>${esc(t)}</a:t></a:r>`;
export const para = (runs, o = {}) => `<a:p><a:pPr${o.algn ? ` algn="${o.algn}"` : ""}${o.lvl ? ` lvl="${o.lvl}"` : ""}${o.noBu ? ' marL="0" indent="0"' : ""}>${o.noBu ? "<a:buNone/>" : ""}</a:pPr>${Array.isArray(runs) ? runs.join("") : runs}</a:p>`;
// 도형(글 포함) · 글 상자 · 그림 · 자리표시자
export function sp(id, name, x, y, w, h, o = {}) {
  const fill = o.fill === null || !o.fill ? "<a:noFill/>" : `<a:solidFill><a:srgbClr val="${o.fill}"/></a:solidFill>`;
  const ln = o.line ? `<a:ln w="${o.lineW || 12700}"><a:solidFill><a:srgbClr val="${o.line}"/></a:solidFill></a:ln>` : "<a:ln><a:noFill/></a:ln>";
  const tx = o.paras ? `<p:txBody><a:bodyPr wrap="square" lIns="${o.ins ?? 91440}" tIns="${o.ins ?? 45720}" rIns="${o.ins ?? 91440}" bIns="${o.ins ?? 45720}" rtlCol="0" anchor="${o.anchor || "t"}"/><a:lstStyle/>${o.paras.join("")}</p:txBody>` : "";
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvSpPr${o.txBox ? ' txBox="1"' : ""}/><p:nvPr/></p:nvSpPr><p:spPr>${xf(x, y, w, h, o.rot)}<a:prstGeom prst="${o.prst || "rect"}"><a:avLst/></a:prstGeom>${fill}${ln}${o.effects || ""}</p:spPr>${tx}</p:sp>`;
}
export const pic = (id, name, rid, x, y, w, h, descr = "") => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(name)}" descr="${esc(descr)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xf(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
export const ph = (id, name, phAttr, paras, spPr = "") => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${phAttr}/></p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paras.join("")}</p:txBody></p:sp>`;
// 표(graphicFrame) — rows: [[글 | {t, span, vMerge, hMerge, fill, rowSpan, gridSpan}]]
export function table(id, name, x, y, colW, rowH, rows, o = {}) {
  const cell = (c) => {
    const v = typeof c === "object" && c ? c : { t: c };
    const attrs = `${v.gridSpan ? ` gridSpan="${v.gridSpan}"` : ""}${v.rowSpan ? ` rowSpan="${v.rowSpan}"` : ""}${v.hMerge ? ' hMerge="1"' : ""}${v.vMerge ? ' vMerge="1"' : ""}`;
    return `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${v.t != null && v.t !== "" ? run(v.t, { sz: o.sz || 1600, b: v.b }) : '<a:endParaRPr lang="ko-KR" dirty="0"/>'}</a:p></a:txBody><a:tcPr>${v.fill ? `<a:solidFill><a:srgbClr val="${v.fill}"/></a:solidFill>` : ""}</a:tcPr></a:tc>`;
  };
  const W = colW.reduce((a, b) => a + b, 0), H = rowH * rows.length;
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${W}" cy="${H}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid>${colW.map((w) => `<a:gridCol w="${w}"/>`).join("")}</a:tblGrid>${rows.map((r) => `<a:tr h="${rowH}">${r.map(cell).join("")}</a:tr>`).join("")}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}
export const chartFrame = (id, name, rid, x, y, w, h) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`;

// 아주 작은 xlsx(시트 하나) — rows: [[값...]] 첫 행 · 첫 열은 글, 나머지 숫자
export async function makeXlsx(rows, sheetName = "Sheet1") {
  const z = new JSZip();
  const col = (j) => String.fromCharCode(65 + j);
  const cells = rows.map((r, i) => `<row r="${i + 1}">${r.map((v, j) => v == null ? "" : typeof v === "number" ? `<c r="${col(j)}${i + 1}"><v>${v}</v></c>` : `<c r="${col(j)}${i + 1}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`).join("")}</row>`).join("");
  const ref = `A1:${col(Math.max(...rows.map((r) => r.length)) - 1)}${rows.length}`;
  z.file("[Content_Types].xml", `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
  z.file("_rels/.rels", rels([["rId1", RT("officeDocument"), "xl/workbook.xml"]]));
  z.file("xl/workbook.xml", `${HEAD}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${sheetName}" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  z.file("xl/_rels/workbook.xml.rels", rels([["rId1", RT("worksheet"), "worksheets/sheet1.xml"], ["rId2", RT("styles"), "styles.xml"]]));
  z.file("xl/styles.xml", `${HEAD}<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`);
  z.file("xl/worksheets/sheet1.xml", `${HEAD}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="${ref}"/><sheetData>${cells}</sheetData></worksheet>`);
  return z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

const notesXml = (text) => `${HEAD}<p:notes ${NS}><p:cSld><p:spTree>${GRP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="슬라이드 이미지 개체 틀 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="슬라이드 노트 개체 틀 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${String(text).split("\n").map((l) => `<a:p>${l ? run(l) : '<a:endParaRPr lang="ko-KR"/>'}</a:p>`).join("")}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`;

export async function deckFromBlank({ slides, files = {}, defaults = {}, overrides = {}, size, title = "한장 견본 발표" }) {
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(ROOT, "ext/media/templates/blank.pptx")));
  let ct = await zip.file("[Content_Types].xml").async("string");
  let pres = await zip.file("ppt/presentation.xml").async("string"), prels = await zip.file("ppt/_rels/presentation.xml.rels").async("string");
  // 빈 서식의 슬라이드 지우기
  for (const m of prels.matchAll(/<Relationship [^>]*Type="[^"]*\/slide"[^>]*Target="([^"]+)"[^>]*\/>/g)) { zip.remove("ppt/" + m[1]); zip.remove("ppt/" + m[1].replace("slides/", "slides/_rels/") + ".rels"); }
  prels = prels.replace(/<Relationship [^>]*Type="[^"]*\/slide"[^>]*\/>/g, "");
  ct = ct.replace(/<Override PartName="\/ppt\/slides\/[^"]+"[^>]*\/>/g, "");
  let mx = Math.max(...[...prels.matchAll(/Id="rId(\d+)"/g)].map((m) => +m[1])), ids = "";
  slides.forEach((s, k) => {
    const n = k + 1;
    const bg = s.bg ? `<p:bg><p:bgPr>${s.bg}<a:effectLst/></p:bgPr></p:bg>` : "";
    zip.file(`ppt/slides/slide${n}.xml`, `${HEAD}<p:sld ${NS}${s.hidden ? ' show="0"' : ""}><p:cSld>${bg}<p:spTree>${GRP}${s.body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${s.extra || ""}</p:sld>`);
    const rl = [["rId1", RT("slideLayout"), `../slideLayouts/slideLayout${s.layout || 4}.xml`], ...(s.rels || [])];
    if (s.notes != null) {
      rl.push(["rIdN", RT("notesSlide"), `../notesSlides/notesSlide${n}.xml`]);
      zip.file(`ppt/notesSlides/notesSlide${n}.xml`, notesXml(s.notes));
      zip.file(`ppt/notesSlides/_rels/notesSlide${n}.xml.rels`, rels([["rId1", RT("notesMaster"), "../notesMasters/notesMaster1.xml"], ["rId2", RT("slide"), `../slides/slide${n}.xml`]]));
      ct = ct.replace("</Types>", `<Override PartName="/ppt/notesSlides/notesSlide${n}.xml" ContentType="${CTP}notesSlide+xml"/></Types>`);
    }
    zip.file(`ppt/slides/_rels/slide${n}.xml.rels`, rels(rl));
    ct = ct.replace("</Types>", `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="${CTP}slide+xml"/></Types>`);
    mx++; prels = prels.replace("</Relationships>", `<Relationship Id="rId${mx}" Type="${RT("slide")}" Target="slides/slide${n}.xml"/></Relationships>`); ids += `<p:sldId id="${255 + n}" r:id="rId${mx}"/>`;
  });
  pres = pres.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>|<p:sldIdLst\/>/, `<p:sldIdLst>${ids}</p:sldIdLst>`);
  if (size) pres = pres.replace(/<p:sldSz [^>]*\/>/, `<p:sldSz cx="${size[0]}" cy="${size[1]}"/>`);
  for (const [p, b] of Object.entries(files)) zip.file(p, b);
  for (const [e, t] of Object.entries(defaults)) if (!ct.includes(`Extension="${e}"`)) ct = ct.replace(/<Override/, `<Default Extension="${e}" ContentType="${t}"/><Override`);
  for (const [p, t] of Object.entries(overrides)) ct = ct.replace("</Types>", `<Override PartName="/${p}" ContentType="${t}"/></Types>`);
  let core = await zip.file("docProps/core.xml").async("string"); core = core.replace(/<dc:title>[^<]*<\/dc:title>/, `<dc:title>${esc(title)}</dc:title>`);
  let app = await zip.file("docProps/app.xml").async("string"); app = app.replace(/<Slides>\d+<\/Slides>/, `<Slides>${slides.length}</Slides>`);
  zip.file("docProps/core.xml", core); zip.file("docProps/app.xml", app);
  zip.file("ppt/presentation.xml", pres); zip.file("ppt/_rels/presentation.xml.rels", prels); zip.file("[Content_Types].xml", ct);
  return zip;
}
export async function writeZip(zip, name) {
  const out = path.join(SAM, name);
  fs.writeFileSync(out, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("만듦", out, fs.statSync(out).size + "B");
  return out;
}
// 작은 PNG 아이콘을 PIL 로 그린다: specs = [[파일 이름, 모양(circle|square|triangle|diamond|bars), 색 RRGGBB]]
export function drawIcons(dir, specs, size = 96) {
  const { execFileSync } = require("node:child_process");
  const PY = fs.existsSync(path.join(ROOT, "build/pyvenv-pptx/bin/python")) ? path.join(ROOT, "build/pyvenv-pptx/bin/python") : "python3";
  execFileSync(PY, ["-c", `
import sys, json
from PIL import Image, ImageDraw
d, n, specs = sys.argv[1], int(sys.argv[2]), json.loads(sys.argv[3])
for name, kind, col in specs:
    c = tuple(int(col[i:i+2], 16) for i in (0, 2, 4))
    im = Image.new("RGBA", (n, n), (0, 0, 0, 0)); g = ImageDraw.Draw(im); m = n // 8
    if kind == "circle": g.ellipse([m, m, n - m, n - m], fill=c + (255,)); g.ellipse([n//3, n//3, n - n//3, n - n//3], fill=(255, 255, 255, 255))
    elif kind == "square": g.rounded_rectangle([m, m, n - m, n - m], radius=n // 6, fill=c + (255,)); g.line([(n//3, n//2), (n//2 - 2, n - n//3), (n - n//4, n//3)], fill=(255, 255, 255, 255), width=max(3, n // 12))
    elif kind == "triangle": g.polygon([(n // 2, m), (n - m, n - m), (m, n - m)], fill=c + (255,)); g.rectangle([n//2 - n//24, n//3, n//2 + n//24, n - n//3], fill=(255, 255, 255, 255))
    elif kind == "diamond": g.polygon([(n // 2, m), (n - m, n // 2), (n // 2, n - m), (m, n // 2)], fill=c + (255,))
    else:
        for i, hh in enumerate([0.4, 0.65, 0.9]): x0 = m + i * (n - 2 * m) // 3; g.rectangle([x0 + 2, n - m - int((n - 2 * m) * hh), x0 + (n - 2 * m) // 3 - 2, n - m], fill=c + (255,))
    im.save(d + "/" + name, optimize=True)
`, dir, String(size), JSON.stringify(specs)]);
}
