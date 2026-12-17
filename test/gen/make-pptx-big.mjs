// 큰 덱 만들기(성능 시험용) — node test/gen/make-pptx-big.mjs [장수=200] [그림 수=100]
// 빈 서식에 슬라이드 N 장: 장마다 제목 · 글 상자 3개 · 사진(JPEG 1600×1000) 2장 · 노트. 그림은 PIL 로 만든다(사진처럼 잡음 섞인 그라데이션).
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import { fileURLToPath } from "node:url"; import { createRequire } from "node:module"; import { execFileSync } from "node:child_process";
const require = createRequire(import.meta.url);
const JSZip = require("../../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, "../..");
const N = +(process.argv[2] || 200), NI = +(process.argv[3] || 100);
const out = path.join(ROOT, "test/samples/pptx-big.pptx");
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "pxbig-"));
execFileSync("python3", ["-c", `
import sys, random
from PIL import Image, ImageDraw, ImageFilter
n=int(sys.argv[2]); d=sys.argv[1]
for i in range(n):
    random.seed(i); w,h=1600,1000
    im=Image.new("RGB",(w,h)); dr=ImageDraw.Draw(im)
    c1=[random.randint(0,255) for _ in range(3)]; c2=[random.randint(0,255) for _ in range(3)]
    for y in range(h):
        t=y/h; dr.line([(0,y),(w,y)], fill=tuple(int(a+(b-a)*t) for a,b in zip(c1,c2)))
    for k in range(40):
        x,y,r=random.randint(0,w),random.randint(0,h),random.randint(20,220); dr.ellipse([x-r,y-r,x+r,y+r], fill=tuple(random.randint(0,255) for _ in range(3)))
    nz=Image.effect_noise((w,h), 40).convert("RGB"); im=Image.blend(im, nz, 0.18).filter(ImageFilter.SMOOTH)
    im.save(f"{d}/p{i+1}.jpg", quality=85)
`, tmp, String(NI)]);
const zip = await JSZip.loadAsync(fs.readFileSync(path.join(ROOT, "ext/media/templates/blank.pptx")));
const NS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const RT = (s) => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + s;
const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`;
const GRP = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
const xf = (x, y, w, h) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
const tb = (id, x, y, w, h, t, sz = 1800) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xf(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" sz="${sz}"/><a:t>${t}</a:t></a:r></a:p></p:txBody></p:sp>`;
const pic = (id, rid, x, y, w, h) => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="그림 ${id}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xf(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
let ct = await zip.file("[Content_Types].xml").async("string");
if (!ct.includes('Extension="jpg"')) ct = ct.replace("<Override", '<Default Extension="jpg" ContentType="image/jpeg"/><Override');
for (let i = 1; i <= NI; i++) zip.file(`ppt/media/image${i}.jpg`, fs.readFileSync(path.join(tmp, `p${i}.jpg`)), { compression: "STORE" });
let pres = await zip.file("ppt/presentation.xml").async("string"), prels = await zip.file("ppt/_rels/presentation.xml.rels").async("string");
// 빈 서식의 기존 슬라이드는 지우고 새로 넣는다
for (const m of prels.matchAll(/<Relationship [^>]*Type="[^"]*\/slide"[^>]*Target="([^"]+)"[^>]*\/>/g)) { zip.remove("ppt/" + m[1]); zip.remove("ppt/" + m[1].replace("slides/", "slides/_rels/") + ".rels"); }
prels = prels.replace(/<Relationship [^>]*Type="[^"]*\/slide"[^>]*\/>/g, "");
ct = ct.replace(/<Override PartName="\/ppt\/slides\/[^"]+"[^>]*\/>/g, "");
let mx = Math.max(...[...prels.matchAll(/Id="rId(\d+)"/g)].map((m) => +m[1])), ids = "";
const W = 12192000;
for (let s = 1; s <= N; s++) {
  const a = ((s * 2 - 2) % NI) + 1, b = ((s * 2 - 1) % NI) + 1;
  const body = tb(2, 600000, 300000, W - 1200000, 800000, `${s}번 슬라이드 — 큰 덱 성능 시험`, 3600) + tb(3, 600000, 1200000, 5200000, 500000, `항목 ${s}-1 · 그림 ${a}`) + tb(4, 600000, 1800000, 5200000, 500000, `항목 ${s}-2 · 그림 ${b}`) + tb(5, 600000, 2400000, 5200000, 500000, `항목 ${s}-3 · 한글 English 123`)
    + pic(6, "rId2", 6200000, 1200000, 5400000, 3375000) + pic(7, "rId3", 600000, 3100000, 5200000, 3250000);
  zip.file(`ppt/slides/slide${s}.xml`, `${HEAD}<p:sld ${NS}><p:cSld><p:spTree>${GRP}${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  zip.file(`ppt/slides/_rels/slide${s}.xml.rels`, `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT("slideLayout")}" Target="../slideLayouts/slideLayout4.xml"/><Relationship Id="rId2" Type="${RT("image")}" Target="../media/image${a}.jpg"/><Relationship Id="rId3" Type="${RT("image")}" Target="../media/image${b}.jpg"/></Relationships>`);
  ct = ct.replace("</Types>", `<Override PartName="/ppt/slides/slide${s}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
  mx++; prels = prels.replace("</Relationships>", `<Relationship Id="rId${mx}" Type="${RT("slide")}" Target="slides/slide${s}.xml"/></Relationships>`); ids += `<p:sldId id="${255 + s}" r:id="rId${mx}"/>`;
}
pres = pres.includes("<p:sldIdLst") ? pres.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>|<p:sldIdLst\/>/, `<p:sldIdLst>${ids}</p:sldIdLst>`) : pres.replace(/(<p:sldMasterIdLst>[\s\S]*?<\/p:sldMasterIdLst>(?:<p:notesMasterIdLst>[\s\S]*?<\/p:notesMasterIdLst>)?)/, `$1<p:sldIdLst>${ids}</p:sldIdLst>`);
zip.file("ppt/presentation.xml", pres); zip.file("ppt/_rels/presentation.xml.rels", prels); zip.file("[Content_Types].xml", ct);
fs.writeFileSync(out, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
fs.rmSync(tmp, { recursive: true, force: true });
console.log("만듦", out, (fs.statSync(out).size / 1e6).toFixed(1) + "MB", N + "장", NI + "그림");
