// 파워포인트 시험용 그림 · 소리 · 동영상 만들기 — node test/gen/make-pptx-media.mjs
// 모두 이 스크립트가 처음부터 그린다(바깥 그림 · 서식 없음).
//   pptx-img.png         160×120 PNG 풍경 그림(하늘 · 해 · 언덕)          — PIL
//   pptx-pic.tif         320×200 LZW TIFF                                  — PIL
//   pptx-pic-deflate.tif 320×200 deflate(Adobe) TIFF                       — PIL
//   pptx-pic.emf         노란 바탕 + 파란 타원(베지어 경로) · 빨간 사각형 · 초록 삼각형 — SVG 를 LibreOffice 로 EMF 변환
//   pptx-pic-text.emf    같은 그림 + 글자 「Hanjang 견본」(EXTTEXTOUTW)
//   pptx-pic.wmf         같은 그림을 WMF 로
//   pptx-tone.wav        2초 · 22050Hz · 16비트 모노 사인파(440Hz → 660Hz)
//   pptx-clip.webm       2초 · 10fps · 320×180 VP8 (색 바탕 위를 움직이는 상자) — ffmpeg lavfi
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import { fileURLToPath } from "node:url"; import { execFileSync } from "node:child_process";
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, "../.."), SAM = path.join(ROOT, "test/samples");
fs.mkdirSync(SAM, { recursive: true });
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "pxmedia-"));
const PY = fs.existsSync(path.join(ROOT, "build/pyvenv-pptx/bin/python")) ? path.join(ROOT, "build/pyvenv-pptx/bin/python") : "python3";

// 1) PNG · TIFF (PIL)
execFileSync(PY, ["-c", `
import sys
from PIL import Image, ImageDraw
out = sys.argv[1]
# 160×120 풍경
w, h = 160, 120
im = Image.new("RGB", (w, h)); d = ImageDraw.Draw(im)
for y in range(h):
    t = y / h; d.line([(0, y), (w, y)], fill=(int(120 + 100 * t), int(180 + 50 * t), 250))
d.ellipse([112, 14, 142, 44], fill=(255, 210, 60))
d.polygon([(0, 90), (40, 60), (85, 88), (120, 66), (160, 92), (160, 120), (0, 120)], fill=(70, 150, 80))
d.polygon([(0, 104), (60, 86), (110, 102), (160, 96), (160, 120), (0, 120)], fill=(50, 120, 60))
d.rectangle([20, 92, 34, 108], fill=(200, 90, 60)); d.polygon([(17, 92), (27, 82), (37, 92)], fill=(150, 50, 40))
im.save(out + "/pptx-img.png", optimize=True)
# 320×200 TIFF: 색 띠 + 원 + 대각선
t = Image.new("RGB", (320, 200), (250, 248, 240)); d = ImageDraw.Draw(t)
for i, c in enumerate([(230, 80, 70), (240, 170, 50), (90, 170, 90), (60, 120, 200), (130, 90, 180)]):
    d.rectangle([i * 64, 0, i * 64 + 63, 40], fill=c)
d.ellipse([30, 60, 150, 180], fill=(60, 120, 200)); d.rectangle([180, 70, 300, 170], outline=(40, 40, 40), width=4)
d.line([(180, 170), (300, 70)], fill=(230, 80, 70), width=5)
t.save(out + "/pptx-pic.tif", compression="tiff_lzw")
t2 = t.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
t2.save(out + "/pptx-pic-deflate.tif", compression="tiff_adobe_deflate")
`, SAM]);

// 2) EMF · WMF — SVG 를 그려 LibreOffice 로 변환(파란 것은 타원 하나뿐: 시험이 파란 점으로 원 모양을 잰다)
const svg = (text) => `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="240" viewBox="0 0 320 240">
<rect x="0" y="0" width="320" height="240" fill="#FFF2B0"/>
<ellipse cx="110" cy="115" rx="85" ry="72" fill="#1F5FD0"/>
<rect x="212" y="30" width="88" height="62" fill="#D9534F"/>
<polygon points="256,112 302,196 210,196" fill="#2E9E4F"/>
${text ? `<text x="16" y="228" font-family="DejaVu Sans" font-size="22" fill="#333333">${text}</text>` : ""}
</svg>`;
fs.writeFileSync(path.join(tmp, "pic.svg"), svg(""));
fs.writeFileSync(path.join(tmp, "pictext.svg"), svg("Hanjang 견본"));
const prof = "file://" + path.join(tmp, "lo-profile");
const lo = (fmt, f) => execFileSync("soffice", ["-env:UserInstallation=" + prof, "--headless", "--convert-to", fmt, "--outdir", tmp, path.join(tmp, f)], { stdio: "ignore", timeout: 180000 });
lo("emf", "pic.svg"); lo("wmf", "pic.svg"); lo("emf", "pictext.svg");
fs.copyFileSync(path.join(tmp, "pic.emf"), path.join(SAM, "pptx-pic.emf"));
fs.copyFileSync(path.join(tmp, "pic.wmf"), path.join(SAM, "pptx-pic.wmf"));
fs.copyFileSync(path.join(tmp, "pictext.emf"), path.join(SAM, "pptx-pic-text.emf"));

// 3) WAV — 2초 사인파(앞 1초 440Hz, 뒤 1초 660Hz, 끝을 부드럽게)
{
  const rate = 22050, n = rate * 2, data = Buffer.alloc(n * 2);
  for (let i = 0; i < n; i++) { const f = i < rate ? 440 : 660, env = Math.min(1, i / 500, (n - i) / 2000); data.writeInt16LE(Math.round(Math.sin(2 * Math.PI * f * i / rate) * 0.4 * 32767 * env), i * 2); }
  const h = Buffer.alloc(44);
  h.write("RIFF", 0); h.writeUInt32LE(36 + data.length, 4); h.write("WAVE", 8); h.write("fmt ", 12); h.writeUInt32LE(16, 16); h.writeUInt16LE(1, 20); h.writeUInt16LE(1, 22);
  h.writeUInt32LE(rate, 24); h.writeUInt32LE(rate * 2, 28); h.writeUInt16LE(2, 32); h.writeUInt16LE(16, 34); h.write("data", 36); h.writeUInt32LE(data.length, 40);
  fs.writeFileSync(path.join(SAM, "pptx-tone.wav"), Buffer.concat([h, data]));
}

// 4) WebM — 파란 바탕 위를 노란 상자가 왼쪽에서 오른쪽으로
execFileSync("ffmpeg", ["-v", "error", "-y", "-f", "lavfi", "-i", "color=c=0x1F4E79:s=320x180:r=10:d=2",
  "-vf", "drawbox=x='20+t*110':y=60:w=60:h=60:color=0xFFC000@1:t=fill,drawbox=x=0:y=150:w=320:h=30:color=0x2E9E4F@1:t=fill",
  "-c:v", "libvpx", "-b:v", "200k", "-an", path.join(SAM, "pptx-clip.webm")]);

fs.rmSync(tmp, { recursive: true, force: true });
for (const f of ["pptx-img.png", "pptx-pic.tif", "pptx-pic-deflate.tif", "pptx-pic.emf", "pptx-pic-text.emf", "pptx-pic.wmf", "pptx-tone.wav", "pptx-clip.webm"]) console.log("만듦", f, fs.statSync(path.join(SAM, f)).size + "B");
