// 옛 Word 바이너리(.doc, Word 97–2003) → .docx 변환기.
//   (globalThis.FxConv ||= {}).doc2docx(u8) → Promise<{ bytes: Uint8Array(docx), warnings: string[] }>
// 마이크로소프트 공개 명세 [MS-DOC]·[MS-ODRAW]·[MS-OLEPS]·ECMA-376 을 보고 직접 구현했다(다른 변환기 코드를 옮기지 않음).
// 기대는 전역: XLSX.CFB(복합 문서 읽기), JSZip(docx 묶기), pako(압축 그림 풀기). 인터넷 요청 없음. node 에서도 돈다.
(function () {
  "use strict";
  const G = typeof globalThis !== "undefined" ? globalThis : window;

  // ───────────────────────── 바이트 읽기 ─────────────────────────
  const u8at = (b, o) => b[o];
  const u16 = (b, o) => b[o] | (b[o + 1] << 8);
  const i16 = (b, o) => (u16(b, o) << 16) >> 16;
  const u32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
  const i32 = (b, o) => b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24);
  const toU8 = (x) => (x instanceof Uint8Array ? x : x instanceof ArrayBuffer ? new Uint8Array(x) : ArrayBuffer.isView(x) ? new Uint8Array(x.buffer, x.byteOffset, x.byteLength) : Uint8Array.from(x || []));
  const utf16 = (b, o, n) => { let s = ""; for (let i = 0; i < n && o + i * 2 + 1 < b.length; i++) s += String.fromCharCode(u16(b, o + i * 2)); return s; };
  const utf16z = (b, o, end) => { let s = ""; for (let p = o; p + 1 < end; p += 2) { const c = u16(b, p); if (!c) break; s += String.fromCharCode(c); } return s; };
  const hex2 = (n) => (n & 255).toString(16).padStart(2, "0").toUpperCase();
  const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  // XML 에 못 넣는 글자 제거
  const clean = (s) => s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "").replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(^|[^\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "$1");
  // cp1252 0x80–0x9F
  const CP1252 = [0x20AC, 0x81, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160, 0x2039, 0x0152, 0x8D, 0x017D, 0x8F, 0x90, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x9D, 0x017E, 0x0178];
  const fromCp1252 = (c) => (c >= 0x80 && c < 0xA0 ? CP1252[c - 0x80] : c);

  // ───────────────────────── sprm ─────────────────────────
  // 연산 대상 크기(spra): 0,1→1 · 2,4,5→2 · 3→4 · 7→3 · 6→가변
  function sprms(gp, start = 0, end = gp ? gp.length : 0) {
    const out = [];
    if (!gp) return out;
    let p = start;
    while (p + 2 <= end) {
      const op = u16(gp, p); p += 2;
      const spra = op >> 13;
      let n, at = p;
      switch (spra) {
        case 0: case 1: n = 1; break;
        case 2: case 4: case 5: n = 2; break;
        case 3: n = 4; break;
        case 7: n = 3; break;
        default:
          if (op === 0xD608 || op === 0xD606) { n = u16(gp, p) - 1; at = p + 2; p += 2; }
          else if (op === 0xC615) {
            n = gp[p]; at = p + 1; p += 1;
            if (n === 255) { const cDel = gp[at]; const cAdd = gp[at + 1 + cDel * 4]; n = 1 + cDel * 4 + 1 + cAdd * 3; }
          } else { n = gp[p]; at = p + 1; p += 1; }
      }
      if (n < 0 || at + n > end) break;
      out.push({ op, v: gp.subarray(at, at + n), sgc: (op >> 10) & 7 });
      p = at + n;
    }
    return out;
  }
  const sv8 = (s) => s.v[0], sv16 = (s) => u16(s.v, 0), si16 = (s) => i16(s.v, 0), sv32 = (s) => u32(s.v, 0);

  // ───────────────────────── 색·테두리·음영 ─────────────────────────
  const ICO = ["auto", "000000", "0000FF", "00FFFF", "00FF00", "FF00FF", "FF0000", "FFFF00", "FFFFFF", "000080", "008080", "008000", "800080", "800000", "808000", "808080", "C0C0C0"];
  const HIGHLIGHT = [null, "black", "blue", "cyan", "green", "magenta", "red", "yellow", "white", "darkBlue", "darkCyan", "darkGreen", "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray"];
  const cref = (b, o) => (b[o + 3] === 0xFF ? "auto" : hex2(b[o]) + hex2(b[o + 1]) + hex2(b[o + 2]));
  const BRC = { 0: "none", 1: "single", 2: "thick", 3: "double", 5: "single", 6: "dotted", 7: "dashed", 8: "dotDash", 9: "dotDotDash", 10: "triple", 11: "thinThickSmallGap", 12: "thickThinSmallGap", 13: "thinThickThinSmallGap", 14: "thinThickMediumGap", 15: "thickThinMediumGap", 16: "thinThickThinMediumGap", 17: "thinThickLargeGap", 18: "thickThinLargeGap", 19: "thinThickThinLargeGap", 20: "wave", 21: "doubleWave", 22: "dashSmallGap", 23: "dashDotStroked", 24: "threeDEmboss", 25: "threeDEngrave", 26: "outset", 27: "inset" };
  // Brc80(4) / Brc(8) → {val, sz, space, color} | null(지정 없음)
  function brc80(b, o) {
    if (b[o] === 0xFF && b[o + 1] === 0xFF && b[o + 2] === 0xFF && b[o + 3] === 0xFF) return { val: "nil" };
    if (!b[o] && !b[o + 1]) return null;
    return { val: BRC[b[o + 1]] || "single", sz: b[o], space: b[o + 3] & 31, color: ICO[b[o + 2]] || "auto", shadow: !!(b[o + 3] & 32) };
  }
  function brc(b, o) {
    if (u32(b, o) === 0xFFFFFFFF && u32(b, o + 4) === 0xFFFFFFFF) return { val: "nil" };
    if (!b[o + 4] && !b[o + 5]) return b[o + 5] === 0 && b[o + 4] === 0 && u32(b, o) === 0xFF000000 ? null : null;
    return { val: BRC[b[o + 5]] || "single", sz: b[o + 4], space: b[o + 6] & 31, color: cref(b, o), shadow: !!(b[o + 6] & 32) };
  }
  const brcXml = (tag, x) => (x ? x.val === "nil" || x.val === "none" ? `<w:${tag} w:val="${x.val}"/>` : `<w:${tag} w:val="${x.val}" w:sz="${Math.max(2, Math.min(96, x.sz))}" w:space="${x.space || 0}" w:color="${x.color}"${x.shadow ? ' w:shadow="1"' : ""}/>` : "");
  const IPAT = { 0: "clear", 1: "solid", 2: "pct5", 3: "pct10", 4: "pct20", 5: "pct25", 6: "pct30", 7: "pct40", 8: "pct50", 9: "pct60", 10: "pct70", 11: "pct75", 12: "pct80", 13: "pct90", 14: "horzStripe", 15: "vertStripe", 16: "reverseDiagStripe", 17: "diagStripe", 18: "horzCross", 19: "diagCross" };
  function shd80(v) { const icoF = v & 31, icoB = (v >> 5) & 31, ipat = v >> 10; if (v === 0xFFFF) return null; return { val: IPAT[ipat] || "clear", color: ICO[icoF] || "auto", fill: ICO[icoB] || "auto" }; }
  function shd(b, o) { const ipat = u16(b, o + 8); if (ipat === 0xFFFF) return null; return { val: IPAT[ipat] || "clear", color: cref(b, o), fill: cref(b, o + 4) }; }
  const shdXml = (x) => (x ? `<w:shd w:val="${x.val}" w:color="${x.color}" w:fill="${x.fill}"/>` : "");

  const LID = { 0x0409: "en-US", 0x0809: "en-GB", 0x0412: "ko-KR", 0x0411: "ja-JP", 0x0804: "zh-CN", 0x0404: "zh-TW", 0x0C04: "zh-HK", 0x0407: "de-DE", 0x040C: "fr-FR", 0x0410: "it-IT", 0x0C0A: "es-ES", 0x040A: "es-ES", 0x0416: "pt-BR", 0x0816: "pt-PT", 0x0419: "ru-RU", 0x0413: "nl-NL", 0x041D: "sv-SE", 0x0406: "da-DK", 0x0414: "nb-NO", 0x040B: "fi-FI", 0x0415: "pl-PL", 0x0405: "cs-CZ", 0x040E: "hu-HU", 0x041F: "tr-TR", 0x0408: "el-GR", 0x040D: "he-IL", 0x0401: "ar-SA", 0x041E: "th-TH", 0x042A: "vi-VN", 0x0421: "id-ID", 0x0422: "uk-UA" };
  const lidName = (n) => LID[n] || (n && n !== 0x0400 && n !== 0x0000 ? null : null);

  const KUL = { 0: "none", 1: "single", 2: "words", 3: "double", 4: "dotted", 6: "thick", 7: "dash", 9: "dotDash", 10: "dotDotDash", 11: "wave", 20: "dottedHeavy", 23: "dashedHeavy", 25: "dashDotHeavy", 26: "dashDotDotHeavy", 27: "wavyHeavy", 39: "dashLong", 43: "wavyDouble", 55: "dashLongHeavy" };
  const NFC = ["decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter", "ordinal", "cardinalText", "ordinalText", "hex", "chicago", "ideographDigital", "japaneseCounting", "aiueo", "iroha", "decimalFullWidth", "decimalHalfWidth", "japaneseLegal", "japaneseDigitalTenThousand", "decimalEnclosedCircle", "decimalFullWidth2", "aiueoFullWidth", "irohaFullWidth", "decimalZero", "bullet", "ganada", "chosung", "decimalEnclosedFullstop", "decimalEnclosedParen", "decimalEnclosedCircleChinese", "ideographEnclosedCircle", "ideographTraditional", "ideographZodiac", "ideographZodiacTraditional", "taiwaneseCounting", "ideographLegalTraditional", "taiwaneseCountingThousand", "taiwaneseDigital", "chineseCounting", "chineseLegalSimplified", "chineseCountingThousand", "decimal", "koreanDigital", "koreanCounting", "koreanLegal", "koreanDigital2", "hebrew1", "arabicAlpha", "hebrew2", "arabicAbjad", "hindiVowels", "hindiConsonants", "hindiNumbers", "hindiCounting", "thaiLetters", "thaiNumbers", "thaiCounting", "vietnameseCounting", "numberInDash", "russianLower", "russianUpper"];
  const nfcName = (n) => (n === 255 ? "none" : NFC[n] || "decimal");

  // 내장 스타일(sti) 이름 — docx 가 알아보는 이름으로
  const STI = { 0: "Normal", 1: "heading 1", 2: "heading 2", 3: "heading 3", 4: "heading 4", 5: "heading 5", 6: "heading 6", 7: "heading 7", 8: "heading 8", 9: "heading 9", 19: "toc 1", 20: "toc 2", 21: "toc 3", 22: "toc 4", 23: "toc 5", 24: "toc 6", 25: "toc 7", 26: "toc 8", 27: "toc 9", 29: "footnote text", 30: "annotation text", 31: "header", 32: "footer", 34: "caption", 38: "footnote reference", 39: "annotation reference", 41: "page number", 42: "endnote reference", 43: "endnote text", 47: "List", 48: "List Bullet", 49: "List Number", 62: "Title", 65: "Default Paragraph Font", 66: "Body Text", 75: "Subtitle", 85: "Hyperlink", 86: "FollowedHyperlink", 87: "Strong", 88: "Emphasis", 105: "Normal Table", 106: "Table Grid", 107: "No List", 179: "List Paragraph" };
  const STI_ID = { 0: "Normal", 29: "FootnoteText", 30: "CommentText", 31: "Header", 32: "Footer", 34: "Caption", 38: "FootnoteReference", 39: "CommentReference", 42: "EndnoteReference", 43: "EndnoteText", 62: "Title", 65: "DefaultParagraphFont", 75: "Subtitle", 85: "Hyperlink", 86: "FollowedHyperlink", 87: "Strong", 88: "Emphasis", 105: "TableNormal", 106: "TableGrid", 107: "NoList", 179: "ListParagraph" };

  // ───────────────────────── OfficeArt(그림) ─────────────────────────
  function oaRecs(b, start, end) {
    const out = []; let p = start;
    while (p + 8 <= end) {
      const vi = u16(b, p), type = u16(b, p + 2), len = u32(b, p + 4);
      if (type < 0xF000 || type > 0xFFFF) break;
      const e = Math.min(p + 8 + len, end);
      out.push({ ver: vi & 15, inst: vi >> 4, type, start: p + 8, end: e, pos: p });
      p = p + 8 + len;
    }
    return out;
  }
  function oaProps(b, r) { // FOPT/SecondaryFOPT/TertiaryFOPT → Map(pid → {v, data})
    const m = new Map(); const n = r.inst; let cx = r.start + n * 6;
    for (let i = 0; i < n; i++) {
      const o = r.start + i * 6; const id = u16(b, o), v = u32(b, o + 2);
      const pid = id & 0x3FFF, complex = !!(id & 0x8000);
      let data = null; if (complex) { data = b.subarray(cx, Math.min(cx + v, r.end)); cx += v; }
      m.set(pid, { v, data, bid: !!(id & 0x4000) });
    }
    return m;
  }
  // BLIP 레코드 → { ext, mime, bytes } | null
  function readBlip(b, r, warn) {
    const two = r.inst & 1;
    const bitmap = { 0xF01D: ["jpeg", "image/jpeg"], 0xF02A: ["jpeg", "image/jpeg"], 0xF01E: ["png", "image/png"], 0xF01F: ["bmp", "image/bmp"], 0xF029: ["tiff", "image/tiff"] }[r.type];
    if (bitmap) {
      let data = b.subarray(r.start + 16 + (two ? 16 : 0) + 1, r.end);
      if (r.type === 0xF01F) data = dibToBmp(data);
      return { ext: bitmap[0], mime: bitmap[1], bytes: data };
    }
    const meta = { 0xF01A: ["emf", "image/x-emf"], 0xF01B: ["wmf", "image/x-wmf"], 0xF01C: ["pict", "image/pict"] }[r.type];
    if (!meta) return null;
    const h = r.start + 16 + (two ? 16 : 0);
    const cbSave = u32(b, h + 28), comp = b[h + 32];
    let data = b.subarray(h + 34, Math.min(h + 34 + cbSave, r.end));
    if (comp === 0) { try { data = G.pako.inflate(data); } catch (e) { warn("압축된 그림 하나를 풀지 못했습니다."); return null; } }
    if (r.type === 0xF01C) { warn("Mac PICT 그림은 옮기지 못했습니다."); return null; }
    if (r.type === 0xF01B && u32(data, 0) !== 0x9AC6CDD7) data = wmfPlaceable(data, b, h);
    return { ext: meta[0], mime: meta[1], bytes: data };
  }
  function dibToBmp(d) {
    const biSize = u32(d, 0), bits = u16(d, 14), compr = u32(d, 16); let clr = u32(d, 32);
    if (!clr && bits <= 8) clr = 1 << bits;
    const off = 14 + biSize + clr * 4 + (compr === 3 && biSize === 40 ? 12 : 0);
    const out = new Uint8Array(14 + d.length); out[0] = 0x42; out[1] = 0x4D;
    const dv = new DataView(out.buffer); dv.setUint32(2, out.length, true); dv.setUint32(10, off, true); out.set(d, 14); return out;
  }
  // 자리 머리(placeable header) 없는 WMF 에 머리를 붙인다(창 크기 레코드 · ptSize 로 계산)
  function wmfPlaceable(d, b, h) {
    let ox = 0, oy = 0, ex = 0, ey = 0, p = u16(d, 2) * 2;
    for (let k = 0; k < 64 && p + 6 <= d.length; k++) {
      const sz = u32(d, p) * 2, fn = u16(d, p + 4); if (sz < 6) break;
      if (fn === 0x020C) { ey = i16(d, p + 6); ex = i16(d, p + 8); }
      if (fn === 0x020B) { oy = i16(d, p + 6); ox = i16(d, p + 8); }
      p += sz;
    }
    const ptx = i32(b, h + 20), pty = i32(b, h + 24);
    if (!ex || !ey) { ex = Math.round(ptx / 635) || 1440; ey = Math.round(pty / 635) || 1440; ox = oy = 0; }
    const inch = ptx > 0 ? Math.max(1, Math.round(Math.abs(ex) / (ptx / 914400))) : 1440;
    const hd = new Uint8Array(22), dv = new DataView(hd.buffer);
    dv.setUint32(0, 0x9AC6CDD7, true); dv.setInt16(6, ox, true); dv.setInt16(8, oy, true); dv.setInt16(10, ox + ex, true); dv.setInt16(12, oy + ey, true); dv.setUint16(14, Math.min(inch, 0xFFFF), true);
    let x = 0; for (let i = 0; i < 20; i += 2) x ^= dv.getUint16(i, true); dv.setUint16(20, x, true);
    const out = new Uint8Array(22 + d.length); out.set(hd); out.set(d, 22); return out;
  }

  // ───────────────────────── 요약 정보(제목·작성자) ─────────────────────────
  function summaryInfo(s) {
    const r = {}; if (!s || s.length < 48) return r;
    try {
      const so = u32(s, 44); const cnt = u32(s, so + 4); let cpg = 1252;
      const props = [];
      for (let i = 0; i < cnt; i++) props.push([u32(s, so + 8 + i * 8), so + u32(s, so + 12 + i * 8)]);
      for (const [pid, o] of props) if (pid === 1 && u32(s, o) === 2) cpg = u16(s, o + 4);
      const dec = (o, n) => { const raw = s.subarray(o, o + n); let t; if (cpg === 1200) t = utf16z(s, o, o + n); else { try { t = new TextDecoder(cpg === 65001 ? "utf-8" : cpg === 949 ? "euc-kr" : "windows-" + cpg).decode(raw); } catch (e) { t = String.fromCharCode(...raw); } } return t.replace(/\0[\s\S]*$/, ""); };
      for (const [pid, o] of props) {
        const t = u32(s, o);
        if (t === 30 && [2, 3, 4, 5, 8].includes(pid)) r[{ 2: "title", 3: "subject", 4: "author", 5: "keywords", 8: "lastAuthor" }[pid]] = dec(o + 8, u32(s, o + 4));
        if (t === 64 && (pid === 12 || pid === 13)) { const ft = u32(s, o + 4) + u32(s, o + 8) * 4294967296; const ms = ft / 1e4 - 11644473600000; if (ms > 0 && ms < 4e12) r[pid === 12 ? "created" : "modified"] = new Date(ms).toISOString().replace(/\.\d+Z$/, "Z"); }
      }
    } catch (e) { /* 요약 정보는 없어도 된다 */ }
    return r;
  }

  // ═════════════════════════ 본 변환 ═════════════════════════
  async function doc2docx(input) {
    const u8 = toU8(input);
    const warnings = []; const wseen = new Set();
    const warn = (m) => { if (!wseen.has(m)) { wseen.add(m); warnings.push(m); } };
    if (u8.length < 512) throw new Error("파일이 너무 작아 Word 문서로 읽을 수 없습니다.");
    if (u8[0] === 0x50 && u8[1] === 0x4B) throw new Error("이 파일은 .doc 가 아니라 zip 형식(docx 등) 문서입니다. 확장자를 .docx 로 바꿔 열어 주세요.");
    if (u8[0] === 0x7B && u8[1] === 0x5C && u8[2] === 0x72 && u8[3] === 0x74) throw new Error("이 파일은 RTF 문서입니다(.doc 확장자를 단 RTF). 지금은 RTF 를 열 수 없습니다.");
    if (u32(u8, 0) !== 0xE011CFD0 || u32(u8, 4) !== 0xE11AB1A1) {
      if (u16(u8, 0) === 0xA5DB || u16(u8, 0) === 0xA59B || u16(u8, 0) === 0xA5DC) throw new Error("Word 2.0 이하의 아주 옛 문서라 열 수 없습니다. Word 97 이후 형식(.doc 또는 .docx)으로 다시 저장해 주세요.");
      throw new Error("Word 97–2003 문서(.doc)가 아닙니다(복합 문서 서명이 없음).");
    }
    const CFB = G.XLSX && G.XLSX.CFB; if (!CFB) throw new Error("복합 문서 읽기 도구(XLSX.CFB)가 없습니다.");
    let cfb; try { cfb = CFB.read(u8, { type: "array" }); } catch (e) { throw new Error("복합 문서 구조가 망가져 읽을 수 없습니다: " + e.message); }
    const streamOf = (name) => {
      const want = ("Root Entry/" + name).toLowerCase();
      const i = cfb.FullPaths.findIndex((p) => p.toLowerCase() === want);
      if (i < 0) return null; const c = cfb.FileIndex[i].content; return c ? toU8(c) : new Uint8Array(0);
    };
    const wd = streamOf("WordDocument");
    if (!wd) {
      if (streamOf("EncryptedPackage")) throw new Error("암호가 걸린 문서라 열 수 없습니다. Word 에서 암호를 푼 뒤 다시 열어 주세요.");
      if (streamOf("Workbook") || streamOf("Book")) throw new Error("이 파일은 Word 문서가 아니라 엑셀 통합 문서(.xls)입니다.");
      if (streamOf("PowerPoint Document")) throw new Error("이 파일은 Word 문서가 아니라 파워포인트 문서(.ppt)입니다.");
      throw new Error("Word 문서 흐름(WordDocument)이 없습니다 — Word 97–2003 문서가 아닙니다.");
    }

    // ───── FIB ─────
    const wIdent = u16(wd, 0); let nFib = u16(wd, 2);
    if (wIdent !== 0xA5EC && wIdent !== 0xA5DC) throw new Error("Word 문서 머리(FIB)를 알아볼 수 없습니다.");
    const flags = u16(wd, 0x0A);
    if (flags & 0x0100) throw new Error(flags & 0x8000 ? "XOR 난독화(암호)가 걸린 문서라 열 수 없습니다. Word 에서 암호를 푼 뒤 다시 열어 주세요." : "암호가 걸린 문서라 열 수 없습니다. Word 에서 암호를 푼 뒤 다시 열어 주세요.");
    if (nFib < 0xC0 && nFib !== 0) throw new Error(`Word 6.0/95 이하(nFib ${nFib})로 저장된 문서라 열 수 없습니다. Word 97 이후 형식으로 다시 저장해 주세요.`);
    const tbl = streamOf(flags & 0x0200 ? "1Table" : "0Table");
    if (!tbl) throw new Error("Word 문서의 표 흐름(" + (flags & 0x0200 ? "1Table" : "0Table") + ")이 없어 읽을 수 없습니다.");
    const data = streamOf("Data") || new Uint8Array(0);
    const csw = u16(wd, 32); const lwAt = 34 + csw * 2 + 2; const cslw = u16(wd, 34 + csw * 2);
    const lw = (i) => i32(wd, lwAt + i * 4);
    const fcAt = lwAt + cslw * 4 + 2; const cbRgFcLcb = u16(wd, lwAt + cslw * 4);
    const fcl = (i) => (i < cbRgFcLcb ? [u32(wd, fcAt + i * 8), u32(wd, fcAt + i * 8 + 4)] : [0, 0]);
    { const cswNewAt = fcAt + cbRgFcLcb * 8; if (cswNewAt + 4 <= wd.length && u16(wd, cswNewAt) > 0) nFib = u16(wd, cswNewAt + 2) || nFib; }
    const ccp = { text: lw(3), ftn: lw(4), hdd: lw(5), mcr: lw(6), atn: lw(7), edn: lw(8), txbx: lw(9), hdrTxbx: lw(10) };
    for (const k in ccp) if (ccp[k] < 0) ccp[k] = 0;
    const tblRange = (i) => { const [fc, lcb] = fcl(i); return lcb && fc + lcb <= tbl.length ? [fc, lcb] : [0, 0]; };
    const F = { Stshf: 1, PlcffndRef: 2, PlcffndTxt: 3, PlcfandRef: 4, PlcfandTxt: 5, PlcfSed: 6, PlcfHdd: 11, PlcfBteChpx: 12, PlcfBtePapx: 13, SttbfFfn: 15, PlcfFldMom: 16, SttbfBkmk: 21, PlcfBkf: 22, PlcfBkl: 23, Dop: 31, Clx: 33, GrpXstAtnOwners: 36, PlcSpaMom: 40, PlcSpaHdr: 41, PlcfendRef: 46, PlcfendTxt: 47, DggInfo: 50, PlcftxbxTxt: 56, PlcfHdrtxbxTxt: 58, PlfLst: 73, PlfLfo: 74 };

    // PLC 읽기: n+1 CP + n 개 cb 바이트 자료
    const plc = (i, cb) => {
      const [fc, lcb] = tblRange(i); if (!lcb) return { cps: [], at: (k) => 0, n: 0 };
      const n = cb ? Math.floor((lcb - 4) / (4 + cb)) : lcb / 4 - 1;
      const cps = []; for (let k = 0; k <= n; k++) cps.push(i32(tbl, fc + k * 4));
      return { cps, n, at: (k) => fc + (n + 1) * 4 + k * cb };
    };

    // ───── 조각 표(CLX) ─────
    const [clxFc, clxLcb] = tblRange(F.Clx);
    const prcs = []; const pieces = [];
    {
      let p = clxFc; const end = clxFc + clxLcb;
      while (p < end && tbl[p] === 1) { const cb = i16(tbl, p + 1); prcs.push(tbl.subarray(p + 3, p + 3 + cb)); p += 3 + cb; }
      if (tbl[p] !== 2) throw new Error("문서 글 조각 표(CLX)를 찾지 못했습니다 — 파일이 망가졌을 수 있습니다.");
      const lcb = u32(tbl, p + 1); const q = p + 5; const n = (lcb - 4) / 12;
      for (let k = 0; k < n; k++) {
        const cp0 = i32(tbl, q + k * 4), cp1 = i32(tbl, q + k * 4 + 4); const d = q + (n + 1) * 4 + k * 8;
        const fcRaw = u32(tbl, d + 2); const comp = !!(fcRaw & 0x40000000); const fc = comp ? (fcRaw & 0x3FFFFFFF) / 2 : fcRaw & 0x3FFFFFFF;
        const prm = u16(tbl, d + 6);
        let prmS = [];
        if (prm & 1) { const g = prcs[prm >> 1]; if (g) prmS = sprms(g); }
        else if (prm & 0xFE) warn("일부 글 조각의 짧은 서식 표시(Prm0)는 옮기지 못했습니다.");
        if (cp1 > cp0) pieces.push({ cp0, cp1, fc, comp, prmS });
      }
    }
    const cpMax = pieces.length ? pieces[pieces.length - 1].cp1 : 0;
    // 전체 글
    const chars = new Uint16Array(cpMax);
    for (const pc of pieces) {
      const n = pc.cp1 - pc.cp0;
      if (pc.comp) for (let i = 0; i < n; i++) chars[pc.cp0 + i] = fromCp1252(wd[pc.fc + i] || 0);
      else for (let i = 0; i < n; i++) chars[pc.cp0 + i] = pc.fc + i * 2 + 1 < wd.length ? u16(wd, pc.fc + i * 2) : 0;
    }
    const pieceAt = (cp) => { let lo = 0, hi = pieces.length - 1; while (lo < hi) { const m = (lo + hi + 1) >> 1; if (pieces[m].cp0 <= cp) lo = m; else hi = m - 1; } return pieces[lo]; };
    const fcOf = (cp) => { const pc = pieceAt(cp); return pc.fc + (cp - pc.cp0) * (pc.comp ? 1 : 2); };

    // ───── FKP(글자·문단 서식) ─────
    const chpx = [], papx = [];
    {
      const [fc, lcb] = tblRange(F.PlcfBteChpx); const n = (lcb - 4) / 8;
      for (let k = 0; k < n; k++) {
        const pn = u32(tbl, fc + (n + 1) * 4 + k * 4) & 0x3FFFFF; const pg = pn * 512; if (pg + 512 > wd.length) continue;
        const crun = wd[pg + 511];
        for (let r = 0; r < crun; r++) {
          const f0 = u32(wd, pg + r * 4), f1 = u32(wd, pg + r * 4 + 4); const b = wd[pg + (crun + 1) * 4 + r] * 2;
          chpx.push({ fc0: f0, fc1: f1, gp: b ? wd.subarray(pg + b + 1, pg + b + 1 + wd[pg + b]) : null });
        }
      }
      chpx.sort((a, b) => a.fc0 - b.fc0);
    }
    {
      const [fc, lcb] = tblRange(F.PlcfBtePapx); const n = (lcb - 4) / 8;
      for (let k = 0; k < n; k++) {
        const pn = u32(tbl, fc + (n + 1) * 4 + k * 4) & 0x3FFFFF; const pg = pn * 512; if (pg + 512 > wd.length) continue;
        const cpara = wd[pg + 511];
        for (let r = 0; r < cpara; r++) {
          const f0 = u32(wd, pg + r * 4), f1 = u32(wd, pg + r * 4 + 4); const bo = wd[pg + (cpara + 1) * 4 + r * 13] * 2;
          let istd = 0, gp = null;
          if (bo) { let cb = wd[pg + bo], st = pg + bo + 1, len; if (cb === 0) { cb = wd[pg + bo + 1]; st++; len = cb * 2; } else len = cb * 2 - 1; istd = u16(wd, st); gp = wd.subarray(st + 2, st + len); }
          papx.push({ fc0: f0, fc1: f1, istd, gp });
        }
      }
      papx.sort((a, b) => a.fc0 - b.fc0);
    }
    const findFk = (arr, fc) => { let lo = 0, hi = arr.length - 1, r = -1; while (lo <= hi) { const m = (lo + hi) >> 1; if (arr[m].fc0 <= fc) { r = m; lo = m + 1; } else hi = m - 1; } return r >= 0 && fc < arr[r].fc1 ? r : -1; };

    // ───── 글꼴 ─────
    const fonts = [];
    {
      const [fc, lcb] = tblRange(F.SttbfFfn);
      if (lcb) {
        let p = fc; let cData = u16(tbl, p); p += 2; if (cData === 0xFFFF) { cData = u16(tbl, p); p += 2; } p += 2;
        for (let k = 0; k < cData && p < fc + lcb; k++) {
          const len = tbl[p]; const e = p + 1 + len;
          const ff = tbl[p + 1]; const chs = tbl[p + 4]; const alt = tbl[p + 5];
          const name = utf16z(tbl, p + 40, e); let altName = "";
          if (alt) altName = utf16z(tbl, p + 40 + alt * 2, e);
          fonts.push({ name: name || "Times New Roman", alt: altName, chs, ff: (ff >> 4) & 7, prq: ff & 3 });
          p = e;
        }
      }
    }
    const fontName = (ftc) => (fonts[ftc] ? fonts[ftc].name : null);

    // ───── 스타일시트 ─────
    const styles = []; let stshi = { ftcAsci: 0, ftcFE: 0, ftcOther: 0 };
    {
      const [fc, lcb] = tblRange(F.Stshf);
      if (lcb) {
        const cbStshi = u16(tbl, fc); const si = fc + 2;
        const cstd = u16(tbl, si), cbBase = u16(tbl, si + 2);
        stshi = { ftcAsci: u16(tbl, si + 12), ftcFE: u16(tbl, si + 14), ftcOther: u16(tbl, si + 16) };
        let p = si + cbStshi;
        for (let istd = 0; istd < cstd && p + 2 <= fc + lcb; istd++) {
          const cb = u16(tbl, p); p += 2;
          if (!cb) { styles[istd] = null; continue; }
          const b = p; p += cb;
          const sti = u16(tbl, b) & 0xFFF, stk = u16(tbl, b + 2) & 0xF, istdBase = u16(tbl, b + 2) >> 4, cupx = u16(tbl, b + 4) & 0xF, istdNext = u16(tbl, b + 4) >> 4;
          const grf = u16(tbl, b + 8);
          let o = b + cbBase; const cch = u16(tbl, o); const name = utf16(tbl, o + 2, cch); o += 2 + cch * 2 + 2;
          const upx = [];
          for (let k = 0; k < cupx && o + 2 <= p; k++) { if ((o - b) & 1) o++; const n = u16(tbl, o); upx.push(tbl.subarray(o + 2, o + 2 + n)); o += 2 + n; }
          const st = { istd, sti, stk, istdBase: istdBase === 0xFFF ? -1 : istdBase, istdNext: istdNext === 0xFFF ? -1 : istdNext, name, hidden: !!(grf & 2), pS: [], cS: [], tS: [] };
          if (stk === 1) { if (upx[0]) st.pS = sprms(upx[0], 2); if (upx[1]) st.cS = sprms(upx[1]); }
          else if (stk === 2) { if (upx[0]) st.cS = sprms(upx[0]); }
          else if (stk === 3) { if (upx[0]) st.tS = sprms(upx[0]); if (upx[1]) st.pS = sprms(upx[1], 2); if (upx[2]) st.cS = sprms(upx[2]); }
          else if (stk === 4) { if (upx[0]) st.pS = sprms(upx[0], 2); }
          styles[istd] = st;
        }
      }
    }
    // 스타일 id
    {
      const used = new Set();
      for (const st of styles) {
        if (!st) continue;
        let id = STI_ID[st.sti] || (st.sti >= 1 && st.sti <= 9 ? "Heading" + st.sti : st.sti >= 19 && st.sti <= 27 ? "TOC" + (st.sti - 18) : null);
        if (!id) { id = (st.name.split(",")[0] || "").replace(/[^A-Za-z0-9]/g, ""); if (!id || /^\d/.test(id)) id = "S" + st.istd; }
        while (used.has(id.toLowerCase())) id += "_" + st.istd;
        used.add(id.toLowerCase()); st.id = id;
        st.docxName = st.sti < 4094 && STI[st.sti] ? STI[st.sti] : (st.name.split(",")[0] || st.id);
        if (st.sti === 4094 && !st.name) st.docxName = st.id;
      }
    }
    const sty = (i) => (i >= 0 && styles[i] ? styles[i] : null);
    // 스타일 사슬에서 글자 토글 값(굵게 등) 풀기
    const TOG = { 0x0835: "b", 0x0836: "i", 0x0837: "strike", 0x0838: "outline", 0x0839: "shadow", 0x083A: "smallCaps", 0x083B: "caps", 0x083C: "vanish", 0x085C: "bCs", 0x085D: "iCs", 0x0858: "emboss", 0x0854: "imprint" };
    const togCache = new Map();
    function styleToggles(istd, depth = 0) {
      if (togCache.has(istd)) return togCache.get(istd);
      const st = sty(istd); let base = {};
      if (st && st.istdBase >= 0 && depth < 20) base = styleToggles(st.istdBase, depth + 1);
      const r = { ...base };
      if (st) for (const s of st.cS) { const k = TOG[s.op]; if (!k) continue; const v = s.v[0]; r[k] = v === 0 ? false : v === 1 ? true : v === 0x81 ? !base[k] : base[k]; }
      togCache.set(istd, r); return r;
    }
    const styleNum = (istd, d = 0) => { const st = sty(istd); if (!st || d > 20) return 0; for (const s of st.pS) if (s.op === 0x460B) return sv16(s); return st.istdBase >= 0 ? styleNum(st.istdBase, d + 1) : 0; };

    // ───── 목록 ─────
    const lsts = [], lfos = [];
    {
      const [fc, lcb] = tblRange(F.PlfLst);
      if (lcb) {
        const n = u16(tbl, fc); let p = fc + 2 + n * 28;
        for (let k = 0; k < n; k++) { const o = fc + 2 + k * 28; lsts.push({ lsid: i32(tbl, o), tplc: u32(tbl, o + 4), simple: !!(tbl[o + 26] & 1), hybrid: !!(tbl[o + 26] & 16), istds: Array.from({ length: 9 }, (_, i) => u16(tbl, o + 8 + i * 2)), lvls: [] }); }
        const readLvl = () => {
          const o = p; const lv = { start: i32(tbl, o), nfc: tbl[o + 4], jc: tbl[o + 5] & 3, legal: !!(tbl[o + 5] & 4), noRestart: !!(tbl[o + 5] & 8), nums: Array.from(tbl.subarray(o + 6, o + 15)), follow: tbl[o + 15], restartLim: tbl[o + 26] };
          const cbC = tbl[o + 24], cbP = tbl[o + 25]; p = o + 28;
          lv.pS = sprms(tbl.subarray(p, p + cbP)); p += cbP; lv.cS = sprms(tbl.subarray(p, p + cbC)); p += cbC;
          const cch = u16(tbl, p); lv.xst = utf16(tbl, p + 2, cch); p += 2 + cch * 2;
          return lv;
        };
        for (const l of lsts) for (let i = 0; i < (l.simple ? 1 : 9) && p < tbl.length; i++) l.lvls.push(readLvl());
      }
    }
    {
      const [fc, lcb] = tblRange(F.PlfLfo);
      if (lcb) {
        const n = u32(tbl, fc); let p = fc + 4 + n * 16;
        for (let k = 0; k < n; k++) { const o = fc + 4 + k * 16; lfos.push({ lsid: i32(tbl, o), clfolvl: tbl[o + 12], over: [] }); }
        for (const lf of lfos) {
          p += 4;
          for (let i = 0; i < lf.clfolvl && p + 8 <= tbl.length; i++) {
            const st = i32(tbl, p), fl = u32(tbl, p + 4); p += 8;
            const o = { ilvl: fl & 15, startAt: fl & 16 ? st : null, lvl: null };
            if (fl & 32) { // 바뀐 서식 LVL
              const q = p; const lv = { start: i32(tbl, q), nfc: tbl[q + 4], jc: tbl[q + 5] & 3, legal: !!(tbl[q + 5] & 4), nums: Array.from(tbl.subarray(q + 6, q + 15)), follow: tbl[q + 15] };
              const cbC = tbl[q + 24], cbP = tbl[q + 25]; p = q + 28; lv.pS = sprms(tbl.subarray(p, p + cbP)); p += cbP; lv.cS = sprms(tbl.subarray(p, p + cbC)); p += cbC;
              const cch = u16(tbl, p); lv.xst = utf16(tbl, p + 2, cch); p += 2 + cch * 2; o.lvl = lv;
            }
            lf.over.push(o);
          }
        }
      }
    }
    const lstIdx = new Map(lsts.map((l, i) => [l.lsid, i]));
    const validIlfo = (n) => n > 0 && n <= lfos.length && lstIdx.has(lfos[n - 1].lsid);

    // ───── 구역 ─────
    const sections = [];
    {
      const pl = plc(F.PlcfSed, 12);
      for (let k = 0; k < pl.n; k++) {
        const fcSepx = u32(tbl, pl.at(k) + 2); let ss = [];
        if (fcSepx !== 0xFFFFFFFF && fcSepx + 2 <= wd.length) { const cb = u16(wd, fcSepx); ss = sprms(wd.subarray(fcSepx + 2, fcSepx + 2 + cb)); }
        sections.push({ cp0: pl.cps[k], cp1: pl.cps[k + 1], ss });
      }
      if (!sections.length) sections.push({ cp0: 0, cp1: ccp.text, ss: [] });
    }
    // DOP
    const dop = {}; { const [fc, lcb] = tblRange(F.Dop); if (lcb >= 12) { dop.facing = !!(tbl[fc] & 1); dop.fpc = (tbl[fc] >> 5) & 3; dop.dxaTab = u16(tbl, fc + 10); if (lcb >= 56) dop.epc = tbl[fc + 54] & 3; } }

    // 이야기 시작점
    const S = {}; { let c = 0; S.main = [0, ccp.text]; c = ccp.text; S.ftn = [c, c + ccp.ftn]; c += ccp.ftn; S.hdd = [c, c + ccp.hdd]; c += ccp.hdd + ccp.mcr; S.atn = [c, c + ccp.atn]; c += ccp.atn; S.edn = [c, c + ccp.edn]; c += ccp.edn; S.txbx = [c, c + ccp.txbx]; c += ccp.txbx; S.hdrTxbx = [c, c + ccp.hdrTxbx]; }

    // 각주·미주 위치
    const noteRefs = new Map(); // cp → {kind, id, auto}
    const notes = { footnote: [], endnote: [] };
    for (const [kind, refI, txtI, base] of [["footnote", F.PlcffndRef, F.PlcffndTxt, S.ftn[0]], ["endnote", F.PlcfendRef, F.PlcfendTxt, S.edn[0]]]) {
      const r = plc(refI, 2), t = plc(txtI, 0);
      for (let k = 0; k < r.n; k++) {
        const id = k + 1; noteRefs.set(r.cps[k], { kind, id, auto: i16(tbl, r.at(k)) !== 0 });
        if (k + 1 < t.cps.length) notes[kind].push({ id, cp0: base + t.cps[k], cp1: base + t.cps[k + 1] });
      }
    }
    // 메모(주석)
    const atnRefs = new Map(), comments = [], cmStarts = new Map(), cmEnds = new Map();
    {
      const r = plc(F.PlcfandRef, 30), t = plc(F.PlcfandTxt, 0);
      const owners = []; { const [fc, lcb] = tblRange(F.GrpXstAtnOwners); let p = fc; while (p + 2 <= fc + lcb) { const n = u16(tbl, p); owners.push(utf16(tbl, p + 2, n)); p += 2 + n * 2; } }
      for (let k = 0; k < r.n; k++) {
        const o = r.at(k); const ini = utf16(tbl, o + 2, Math.min(9, u16(tbl, o))); const ibst = u16(tbl, o + 20);
        const c = { id: k, initials: ini, author: owners[ibst] || ini || "작성자", cp0: S.atn[0] + (t.cps[k] || 0), cp1: S.atn[0] + (t.cps[k + 1] || 0), tag: i32(tbl, o + 26) };
        comments.push(c); atnRefs.set(r.cps[k], c);
      }
      // 메모가 걸린 범위(PlcfAtnBkf/Bkl + SttbfAtnBkmk 의 lTag)
      const [sf, sl] = tblRange(37); const tags = [];
      if (sl) { let p = sf; let n = u16(tbl, p); p += 2; if (n === 0xFFFF) { n = u16(tbl, p); p += 2; } const cbExtra = u16(tbl, p); p += 2; for (let k = 0; k < n; k++) { const cch = u16(tbl, p); p += 2 + cch * 2; tags.push(i32(tbl, p + 2)); p += cbExtra; } }
      const bf = plc(42, 4), bl = plc(43, 0);
      for (let k = 0; k < bf.n && k < tags.length; k++) {
        const c = comments.find((x) => x.tag === tags[k]); const e = bl.cps[u16(tbl, bf.at(k))]; if (!c || e == null) continue;
        c.rs = bf.cps[k]; c.re = e;
        (cmStarts.get(c.rs) || cmStarts.set(c.rs, []).get(c.rs)).push(c.id); (cmEnds.get(c.re) || cmEnds.set(c.re, []).get(c.re)).push(c.id);
      }
    }
    // 책갈피
    const bkStarts = new Map(), bkEnds = new Map();
    {
      const [fc, lcb] = tblRange(F.SttbfBkmk); const names = [];
      if (lcb) { let p = fc; let ext = false, n = u16(tbl, p); p += 2; if (n === 0xFFFF) { ext = true; n = u16(tbl, p); p += 2; } p += 2; for (let k = 0; k < n; k++) { if (ext) { const c = u16(tbl, p); names.push(utf16(tbl, p + 2, c)); p += 2 + c * 2; } else { const c = tbl[p]; names.push(String.fromCharCode(...tbl.subarray(p + 1, p + 1 + c))); p += 1 + c; } } }
      const f = plc(F.PlcfBkf, 4), l = plc(F.PlcfBkl, 0);
      for (let k = 0; k < f.n && k < names.length; k++) {
        const ibkl = u16(tbl, f.at(k)); const e = l.cps[ibkl]; if (e === undefined) continue;
        const nm = names[k].replace(/[^\wÀ-￿-]/g, "_").slice(0, 40) || "bk" + k;
        (bkStarts.get(f.cps[k]) || bkStarts.set(f.cps[k], []).get(f.cps[k])).push({ id: k, name: nm });
        (bkEnds.get(e) || bkEnds.set(e, []).get(e)).push(k);
      }
    }

    // ───── 그림(OfficeArt) ─────
    const blipStore = []; // FBSE
    const shapes = new Map(); // spid → {type, props, group, anchor...}
    {
      const [fc, lcb] = tblRange(F.DggInfo);
      if (lcb) {
        const end = fc + lcb; let p = fc;
        const top = oaRecs(tbl, p, end);
        const dgg = top[0];
        if (dgg && dgg.type === 0xF000) {
          for (const r of oaRecs(tbl, dgg.start, dgg.end)) if (r.type === 0xF001) for (const f of oaRecs(tbl, r.start, r.end)) {
            if (f.type !== 0xF007) { blipStore.push(null); continue; }
            const cbName = tbl[f.start + 33]; const size = u32(tbl, f.start + 20), foDelay = u32(tbl, f.start + 28);
            const inner = f.start + 36 + cbName;
            let blip = null;
            if (inner + 8 <= f.end) { const br = oaRecs(tbl, inner, f.end)[0]; if (br) blip = { buf: tbl, r: br }; }
            else if (size && foDelay !== 0xFFFFFFFF && foDelay + 8 <= wd.length) { const br = oaRecs(wd, foDelay, Math.min(wd.length, foDelay + size))[0]; if (br) blip = { buf: wd, r: br }; }
            blipStore.push(blip);
          }
          p = dgg.end;
          // 그림판들: dgglbl(1) + DgContainer
          while (p + 9 <= end) {
            const lbl = tbl[p]; const dg = oaRecs(tbl, p + 1, end)[0]; if (!dg || dg.type !== 0xF002) break;
            const walk = (s, e, groupOf) => {
              for (const r of oaRecs(tbl, s, e)) {
                if (r.type === 0xF003) { const kids = oaRecs(tbl, r.start, r.end); const first = kids[0]; let gid = null; if (first && first.type === 0xF004) { const fsp = oaRecs(tbl, first.start, first.end).find((x) => x.type === 0xF00A); if (fsp) gid = u32(tbl, fsp.start); } walk(r.start, r.end, gid); }
                else if (r.type === 0xF004) {
                  const sub = oaRecs(tbl, r.start, r.end); const fsp = sub.find((x) => x.type === 0xF00A); if (!fsp) continue;
                  const spid = u32(tbl, fsp.start), fl = u32(tbl, fsp.start + 4);
                  const props = new Map(); for (const x of sub) if (x.type === 0xF00B || x.type === 0xF122 || x.type === 0xF121) for (const [k, v] of oaProps(tbl, x)) props.set(k, v);
                  const sh = { spid, type: fsp.inst, group: !!(fl & 1), child: !!(fl & 2), patriarch: !!(fl & 4), flipH: !!(fl & 64), flipV: !!(fl & 128), props, hdr: lbl === 1, parent: groupOf !== spid ? groupOf : null, children: [] };
                  const ca = sub.find((x) => x.type === 0xF010 || x.type === 0xF00F); if (ca && sh.child && ca.end - ca.start >= 16) sh.childRect = [i32(tbl, ca.start), i32(tbl, ca.start + 4), i32(tbl, ca.start + 8), i32(tbl, ca.start + 12)];
                  const gr = sub.find((x) => x.type === 0xF009); if (gr) sh.groupRect = [i32(tbl, gr.start), i32(tbl, gr.start + 4), i32(tbl, gr.start + 8), i32(tbl, gr.start + 12)];
                  shapes.set(spid, sh);
                  if (sh.parent != null && shapes.get(sh.parent)) shapes.get(sh.parent).children.push(spid);
                }
              }
            };
            walk(dg.start, dg.end, null);
            p = dg.end;
          }
        }
      }
    }
    const fspa = (idx, base) => { const m = new Map(); const pl = plc(idx, 26); for (let k = 0; k < pl.n; k++) { const o = pl.at(k); const fl = u16(tbl, o + 20); m.set(base + pl.cps[k], { spid: u32(tbl, o), x0: i32(tbl, o + 4), y0: i32(tbl, o + 8), x1: i32(tbl, o + 12), y1: i32(tbl, o + 16), hdr: !!(fl & 1), bx: (fl >> 1) & 3, by: (fl >> 3) & 3, wr: (fl >> 5) & 15, wrk: (fl >> 9) & 15, below: !!(fl & 0x4000) }); } return m; };
    const spaMain = fspa(F.PlcSpaMom, 0), spaHdr = fspa(F.PlcSpaHdr, S.hdd[0]);
    // 글상자 이야기
    const txbxStory = new Map(); // spid(lid) → [cp0, cp1]
    for (const [idx, base] of [[F.PlcftxbxTxt, S.txbx[0]], [F.PlcfHdrtxbxTxt, S.hdrTxbx[0]]]) {
      const pl = plc(idx, 22);
      for (let k = 0; k < pl.n - 1 + 1 && k + 1 < pl.cps.length; k++) { const lid = i32(tbl, pl.at(k) + 14); if (lid > 0 && !txbxStory.has(lid)) txbxStory.set(lid, [base + pl.cps[k], base + pl.cps[k + 1]]); }
    }

    // LibreOffice 가 쓴 .doc: 글 없는 글상자 도형 바로 뒤에 같은 자리·크기의 글 틀(202, 겹침)을 따로 둔다 → 하나로 합친다
    {
      const onlyMarks = (r) => { for (let cp = r[0]; cp < r[1]; cp++) if (![13, 7, 32].includes(chars[cp])) return false; return true; };
      for (const spa of [spaMain, spaHdr]) {
        const list = [...spa].sort((a, b) => a[0] - b[0]);
        for (let k = 0; k + 1 < list.length; k++) {
          const [ca, a] = list[k], [cb, b] = list[k + 1]; const A = shapes.get(a.spid), B = shapes.get(b.spid);
          if (!A || !B || cb - ca > 2 || B.type !== 202 || b.wr !== 3) continue;
          const ra = txbxStory.get(a.spid), rb = txbxStory.get(b.spid);
          if (!ra || !rb || !onlyMarks(ra) || onlyMarks(rb)) continue;
          if (Math.abs(a.x0 - b.x0) > 30 || Math.abs(a.x1 - b.x1) > 30) continue;
          txbxStory.set(a.spid, rb); B.dropped = true;
        }
      }
    }
    // ═════════ 서식 → XML ═════════
    // 문단 서식 모으기
    function papFrom(list, pap = {}) {
      for (const s of list) {
        switch (s.op) {
          case 0x4600: pap.istd = sv16(s); break;
          case 0x2403: case 0x2461: pap.jc = sv8(s); break;
          case 0x2405: pap.keepLines = !!sv8(s); break;
          case 0x2406: pap.keepNext = !!sv8(s); break;
          case 0x2407: pap.pageBreakBefore = !!sv8(s); break;
          case 0x2431: pap.widow = !!sv8(s); break;
          case 0x260A: pap.ilvl = sv8(s); break;
          case 0x460B: pap.ilfo = i16(s.v, 0); break;
          case 0x840F: case 0x845E: pap.left = si16(s); break;
          case 0x840E: case 0x845D: pap.right = si16(s); break;
          case 0x8411: case 0x8460: pap.first = si16(s); break;
          case 0x6412: pap.line = [i16(s.v, 0), i16(s.v, 2)]; break;
          case 0xA413: pap.before = sv16(s); break;
          case 0xA414: pap.after = sv16(s); break;
          case 0x245B: pap.beforeAuto = !!sv8(s); break;
          case 0x245C: pap.afterAuto = !!sv8(s); break;
          case 0x2416: pap.inTable = !!sv8(s); break;
          case 0x2417: pap.ttp = !!sv8(s); break;
          case 0x6649: pap.itap = sv32(s); break;
          case 0x664A: pap.dtap = (pap.dtap || 0) + i32(s.v, 0); break;
          case 0x244B: pap.innerCell = !!sv8(s); break;
          case 0x244C: pap.innerTtp = !!sv8(s); break;
          case 0x2640: pap.outline = sv8(s); break;
          case 0x442D: pap.shd = shd80(sv16(s)); break;
          case 0xC64D: pap.shd = shd(s.v, 0); break;
          case 0x6424: pap.bTop = brc80(s.v, 0); break; case 0x6425: pap.bLeft = brc80(s.v, 0); break; case 0x6426: pap.bBottom = brc80(s.v, 0); break; case 0x6427: pap.bRight = brc80(s.v, 0); break; case 0x6428: pap.bBetween = brc80(s.v, 0); break;
          case 0xC64E: pap.bTop = brc(s.v, 0); break; case 0xC64F: pap.bLeft = brc(s.v, 0); break; case 0xC650: pap.bBottom = brc(s.v, 0); break; case 0xC651: pap.bRight = brc(s.v, 0); break; case 0xC652: pap.bBetween = brc(s.v, 0); break;
          case 0x246D: pap.ctxSpacing = !!sv8(s); break;
          case 0x2441: pap.bidi = !!sv8(s); break;
          case 0x2433: pap.kinsoku = !!sv8(s); break;
          case 0x2434: pap.wordWrap = !!sv8(s); break;
          case 0x2435: pap.overflowPunct = !!sv8(s); break;
          case 0x2437: pap.autoSpaceDE = !!sv8(s); break;
          case 0x2438: pap.autoSpaceDN = !!sv8(s); break;
          case 0x2447: pap.snapToGrid = !!sv8(s); break;
          case 0xC60D: case 0xC615: {
            const v = s.v; pap.tabs = pap.tabs || new Map(); let o = 0; const nd = v[o++];
            for (let i = 0; i < nd; i++) pap.tabs.set(i16(v, o + i * 2), { clear: true }); o += nd * 2 * (s.op === 0xC615 ? 2 : 1);
            const na = v[o++];
            for (let i = 0; i < na; i++) { const pos = i16(v, o + i * 2), tbd = v[o + na * 2 + i]; pap.tabs.set(pos, { jc: tbd & 7, tlc: (tbd >> 3) & 7 }); }
            break;
          }
          case 0x261B: case 0x8418: case 0x8419: case 0x841A: pap.frame = true; break;
          default: break;
        }
      }
      return pap;
    }
    const JC = ["left", "center", "right", "both", "distribute", "mediumKashida", "numTab", "lowKashida", "highKashida", "thaiDistribute"];
    const TABJC = ["left", "center", "right", "decimal", "bar", "left", "clear", "left"];
    const TLC = ["none", "dot", "hyphen", "underscore", "heavy", "middleDot", "none", "none"];
    function pPrXml(pap, extra = {}) {
      let s = "";
      if (extra.style) s += `<w:pStyle w:val="${extra.style}"/>`;
      if (pap.keepNext != null) s += pap.keepNext ? "<w:keepNext/>" : '<w:keepNext w:val="0"/>';
      if (pap.keepLines != null) s += pap.keepLines ? "<w:keepLines/>" : '<w:keepLines w:val="0"/>';
      if (pap.pageBreakBefore != null) s += pap.pageBreakBefore ? "<w:pageBreakBefore/>" : '<w:pageBreakBefore w:val="0"/>';
      if (pap.widow != null) s += pap.widow ? "<w:widowControl/>" : '<w:widowControl w:val="0"/>';
      if (extra.num != null) s += `<w:numPr><w:ilvl w:val="${extra.ilvl || 0}"/><w:numId w:val="${extra.num}"/></w:numPr>`;
      if (pap.bTop || pap.bLeft || pap.bBottom || pap.bRight || pap.bBetween) s += `<w:pBdr>${brcXml("top", pap.bTop)}${brcXml("left", pap.bLeft)}${brcXml("bottom", pap.bBottom)}${brcXml("right", pap.bRight)}${brcXml("between", pap.bBetween)}</w:pBdr>`;
      if (pap.shd) s += shdXml(pap.shd);
      if (pap.tabs && pap.tabs.size) s += `<w:tabs>${[...pap.tabs].sort((a, b) => a[0] - b[0]).map(([pos, t]) => (t.clear ? `<w:tab w:val="clear" w:pos="${pos}"/>` : `<w:tab w:val="${TABJC[t.jc]}"${t.tlc ? ` w:leader="${TLC[t.tlc]}"` : ""} w:pos="${pos}"/>`)).join("")}</w:tabs>`;
      if (pap.kinsoku != null) s += `<w:kinsoku w:val="${pap.kinsoku ? 1 : 0}"/>`;
      if (pap.wordWrap != null) s += `<w:wordWrap w:val="${pap.wordWrap ? 1 : 0}"/>`;
      if (pap.overflowPunct != null) s += `<w:overflowPunct w:val="${pap.overflowPunct ? 1 : 0}"/>`;
      if (pap.autoSpaceDE != null) s += `<w:autoSpaceDE w:val="${pap.autoSpaceDE ? 1 : 0}"/>`;
      if (pap.autoSpaceDN != null) s += `<w:autoSpaceDN w:val="${pap.autoSpaceDN ? 1 : 0}"/>`;
      if (pap.bidi) s += "<w:bidi/>";
      if (pap.snapToGrid != null) s += `<w:snapToGrid w:val="${pap.snapToGrid ? 1 : 0}"/>`;
      let sp = "";
      if (pap.before != null) sp += ` w:before="${pap.before}"`;
      if (pap.beforeAuto != null) sp += ` w:beforeAutospacing="${pap.beforeAuto ? 1 : 0}"`;
      if (pap.after != null) sp += ` w:after="${pap.after}"`;
      if (pap.afterAuto != null) sp += ` w:afterAutospacing="${pap.afterAuto ? 1 : 0}"`;
      if (pap.line) { const [dy, mult] = pap.line; if (mult) sp += ` w:line="${dy}" w:lineRule="auto"`; else if (dy < 0) sp += ` w:line="${-dy}" w:lineRule="exact"`; else sp += ` w:line="${dy}" w:lineRule="atLeast"`; }
      if (sp) s += `<w:spacing${sp}/>`;
      let ind = "";
      if (pap.left != null) ind += ` w:left="${pap.left}"`;
      if (pap.right != null) ind += ` w:right="${pap.right}"`;
      if (pap.first != null) ind += pap.first < 0 ? ` w:hanging="${-pap.first}"` : ` w:firstLine="${pap.first}"`;
      if (ind) s += `<w:ind${ind}/>`;
      if (pap.ctxSpacing != null) s += pap.ctxSpacing ? "<w:contextualSpacing/>" : '<w:contextualSpacing w:val="0"/>';
      if (pap.jc != null) s += `<w:jc w:val="${JC[pap.jc] || "left"}"/>`;
      if (pap.outline != null && pap.outline < 9) s += `<w:outlineLvl w:val="${pap.outline}"/>`;
      if (extra.rPr) s += extra.rPr;
      if (extra.sectPr) s += extra.sectPr;
      return s;
    }
    // 글자 서식 모으기(toggleBase = 스타일 사슬 토글 값)
    function chpFrom(list, chp = {}, tb = {}) {
      for (const s of list) {
        const k = TOG[s.op];
        if (k) { const v = s.v[0]; const base = !!tb[k]; chp[k] = v === 0 ? false : v === 1 ? true : v === 0x81 ? !base : v === 0x80 ? base : !!v; continue; }
        switch (s.op) {
          case 0x4A30: chp.istd = sv16(s); break;
          case 0x2A53: chp.dstrike = !!sv8(s); break;
          case 0x2A3E: chp.kul = sv8(s); break;
          case 0x6877: chp.kulColor = cref(s.v, 0); break;
          case 0x2A42: chp.color = ICO[sv8(s)] || "auto"; break;
          case 0x6870: chp.color = cref(s.v, 0); break;
          case 0x4A43: chp.sz = sv16(s); break;
          case 0x4A61: chp.szCs = sv16(s); break;
          case 0x2A48: chp.iss = sv8(s); break;
          case 0x4845: chp.pos = si16(s); break;
          case 0x8840: chp.spacing = si16(s); break;
          case 0x4852: chp.scale = sv16(s); break;
          case 0x484B: chp.kern = sv16(s); break;
          case 0x2A0C: chp.hl = HIGHLIGHT[sv8(s)] || null; break;
          case 0x4A4F: chp.ftc0 = sv16(s); break;
          case 0x4A50: chp.ftc1 = sv16(s); break;
          case 0x4A51: chp.ftc2 = sv16(s); break;
          case 0x4A5E: chp.ftcBi = sv16(s); break;
          case 0x486D: case 0x4873: chp.lid0 = sv16(s); break;
          case 0x486E: case 0x4874: chp.lid1 = sv16(s); break;
          case 0x485F: chp.lidBi = sv16(s); break;
          case 0x4866: chp.shd = shd80(sv16(s)); break;
          case 0xCA71: chp.shd = shd(s.v, 0); break;
          case 0x6865: chp.bdr = brc80(s.v, 0); break;
          case 0xCA72: chp.bdr = brc(s.v, 0); break;
          case 0x2A34: chp.kcd = sv8(s); break;
          case 0x0855: chp.spec = !!sv8(s); break;
          case 0x6A03: chp.picLoc = sv32(s); break;
          case 0x0806: chp.fData = !!sv8(s); break;
          case 0x080A: chp.ole2 = !!sv8(s); break;
          case 0x0856: chp.obj = !!sv8(s); break;
          case 0x0800: chp.del = !!sv8(s); break;
          case 0x0801: chp.ins = !!sv8(s); break;
          case 0x6A09: chp.sym = [sv16(s), u16(s.v, 2)]; break;
          case 0x085A: chp.rtl = !!sv8(s); break;
          case 0x0882: chp.cs = !!sv8(s); break;
          case 0x0818: chp.specVanish = !!sv8(s); break;
          default: break;
        }
      }
      return chp;
    }
    const EM = [null, "dot", "comma", "circle", "underDot"];
    function rPrXml(c, styleId) {
      let s = "";
      if (styleId) s += `<w:rStyle w:val="${styleId}"/>`;
      const f0 = c.ftc0 != null ? fontName(c.ftc0) : null, f1 = c.ftc1 != null ? fontName(c.ftc1) : null, f2 = c.ftc2 != null ? fontName(c.ftc2) : null, fb = c.ftcBi != null ? fontName(c.ftcBi) : null;
      if (f0 || f1 || f2 || fb) s += `<w:rFonts${f0 ? ` w:ascii="${esc(f0)}"` : ""}${f2 ? ` w:hAnsi="${esc(f2)}"` : ""}${f1 ? ` w:eastAsia="${esc(f1)}"` : ""}${fb ? ` w:cs="${esc(fb)}"` : ""}/>`;
      const t = (k, tag) => { if (c[k] != null) s += c[k] ? `<w:${tag}/>` : `<w:${tag} w:val="0"/>`; };
      t("b", "b"); t("bCs", "bCs"); t("i", "i"); t("iCs", "iCs"); t("caps", "caps"); t("smallCaps", "smallCaps"); t("strike", "strike"); t("dstrike", "dstrike"); t("outline", "outline"); t("shadow", "shadow"); t("emboss", "emboss"); t("imprint", "imprint"); t("vanish", "vanish");
      if (c.color) s += `<w:color w:val="${c.color}"/>`;
      if (c.spacing) s += `<w:spacing w:val="${c.spacing}"/>`;
      if (c.scale && c.scale !== 100) s += `<w:w w:val="${Math.max(1, Math.min(600, c.scale))}"/>`;
      if (c.kern) s += `<w:kern w:val="${c.kern}"/>`;
      if (c.pos) s += `<w:position w:val="${c.pos}"/>`;
      if (c.sz) s += `<w:sz w:val="${c.sz}"/>`;
      if (c.szCs || c.sz) s += `<w:szCs w:val="${c.szCs || c.sz}"/>`;
      if (c.hl) s += `<w:highlight w:val="${c.hl}"/>`;
      if (c.kul != null) s += `<w:u w:val="${KUL[c.kul] || "single"}"${c.kulColor && c.kulColor !== "auto" ? ` w:color="${c.kulColor}"` : ""}/>`;
      if (c.bdr) s += brcXml("bdr", c.bdr);
      if (c.shd) s += shdXml(c.shd);
      if (c.iss != null) s += `<w:vertAlign w:val="${["baseline", "superscript", "subscript"][c.iss] || "baseline"}"/>`;
      if (c.rtl) s += "<w:rtl/>";
      if (c.cs) s += "<w:cs/>";
      if (c.kcd && EM[c.kcd]) s += `<w:em w:val="${EM[c.kcd]}"/>`;
      const l0 = c.lid0 != null ? lidName(c.lid0) : null, l1 = c.lid1 != null ? lidName(c.lid1) : null, lb = c.lidBi != null ? lidName(c.lidBi) : null;
      if (l0 || l1 || lb) s += `<w:lang${l0 ? ` w:val="${l0}"` : ""}${l1 ? ` w:eastAsia="${l1}"` : ""}${lb ? ` w:bidi="${lb}"` : ""}/>`;
      if (c.specVanish) s += "<w:specVanish/>";
      return s;
    }
    const pStyleId = (istd) => { const st = sty(istd); return st && st.stk === 1 && istd !== 0 ? st.id : istd === 0 ? null : null; };

    // ═════════ 이야기(글 흐름) → 문단 ═════════
    const sedEnd = new Map(); sections.forEach((sc, i) => { if (i < sections.length - 1) sedEnd.set(sc.cp1 - 1, i); });
    function paragraphs(cp0, cp1) {
      const out = []; let s = cp0;
      for (let cp = cp0; cp < cp1; cp++) {
        const c = chars[cp];
        if (c === 13 || c === 7 || (c === 12 && sedEnd.has(cp) && cp < S.main[1])) {
          const pc = pieceAt(cp); const fi = findFk(papx, fcOf(cp)); const px = fi >= 0 ? papx[fi] : { istd: 0, gp: null };
          const allS = sprms(px.gp).concat(pc.prmS.filter((x) => x.sgc === 1 || x.sgc === 5));
          const pap = papFrom(allS); if (pap.istd == null) pap.istd = px.istd;
          const depth = pap.itap != null ? pap.itap : pap.inTable ? 1 : 0;
          out.push({ cp0: s, cp1: cp, mark: c, pap, allS, depth: Math.max(0, depth + (pap.dtap || 0)) });
          s = cp + 1;
        }
      }
      if (s < cp1) { out.push({ cp0: s, cp1, mark: 13, pap: { istd: 0 }, depth: 0, noMark: true }); }
      return out;
    }
    // 글자 서식 구간(cp 범위) → [{cp0, cp1, gp, prm}]
    function charSegs(cp0, cp1) {
      const out = []; let cp = cp0;
      while (cp < cp1) {
        const pc = pieceAt(cp); const pe = Math.min(cp1, pc.cp1); const step = pc.comp ? 1 : 2;
        let fc = pc.fc + (cp - pc.cp0) * step;
        while (cp < pe) {
          const i = findFk(chpx, fc); let n;
          if (i < 0) { let j = chpx.findIndex((x) => x.fc0 > fc); n = j < 0 ? pe - cp : Math.max(1, Math.min(pe - cp, Math.ceil((chpx[j].fc0 - fc) / step))); out.push({ cp0: cp, cp1: cp + n, gp: null, prm: pc.prmS }); }
          else { n = Math.max(1, Math.min(pe - cp, Math.ceil((chpx[i].fc1 - fc) / step))); out.push({ cp0: cp, cp1: cp + n, gp: chpx[i].gp, prm: pc.prmS }); }
          cp += n; fc += n * step;
        }
      }
      return out;
    }

    // ═════════ docx 부품 ═════════
    const parts = new Map(); // 이름 → 내용
    const media = []; let mediaN = 0, docPrId = 1;
    const mkPart = (name) => ({ name, rels: [], rid: 0 });
    const addRel = (part, type, target, external) => { const id = "rId" + (++part.rid + 100); part.rels.push({ id, type, target, external }); return id; };
    const relsXml = (part) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${part.rels.map((r) => `<Relationship Id="${r.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${r.type}" Target="${esc(r.target)}"${r.external ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`;
    const blipCache = new Map();
    function addImage(part, img) {
      let key = null; // 같은 바이트는 한 번만
      if (img.bytes.length < 4e6) { let h = 2166136261; for (let i = 0; i < img.bytes.length; i += 7) h = Math.imul(h ^ img.bytes[i], 16777619); key = img.bytes.length + ":" + (h >>> 0); }
      let file = key && blipCache.get(key);
      if (!file) { file = `media/image${++mediaN}.${img.ext === "jpeg" ? "jpeg" : img.ext === "tiff" ? "tif" : img.ext}`; media.push({ file, img }); if (key) blipCache.set(key, file); }
      return addRel(part, "image", file);
    }

    // 그림 XML(인라인 · 떠 있는)
    const EMU = 635;
    const picGraphic = (rid, id, cx, cy, name, descr, crop) => `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${esc(name)}"${descr ? ` descr="${esc(descr)}"` : ""}/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/>${crop ? `<a:srcRect${crop.l ? ` l="${crop.l}"` : ""}${crop.t ? ` t="${crop.t}"` : ""}${crop.r ? ` r="${crop.r}"` : ""}${crop.b ? ` b="${crop.b}"` : ""}/>` : ""}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
    const cropOf = (props) => { const g = (k) => { const p = props.get(k); return p ? Math.round(i32(new Uint8Array(new Uint32Array([p.v]).buffer), 0) / 65536 * 100000) : 0; }; const c = { t: g(256), b: g(257), l: g(258), r: g(259) }; return c.t || c.b || c.l || c.r ? c : null; };
    const propStr = (props, k) => { const p = props.get(k); return p && p.data ? utf16z(p.data, 0, p.data.length) : ""; };
    function blipFromStore(pib) { const e = blipStore[pib - 1]; if (!e) return null; return readBlip(e.buf, e.r, warn); }

    function inlinePicture(part, loc) {
      if (loc + 68 > data.length) { warn("그림 자료(Data)를 찾지 못한 그림이 있습니다."); return ""; }
      const lcb = u32(data, loc), cbH = u16(data, loc + 4), mm = i16(data, loc + 6);
      const dxaGoal = i16(data, loc + 28), dyaGoal = i16(data, loc + 30), mx = u16(data, loc + 32) || 1000, my = u16(data, loc + 34) || 1000;
      const cl = i16(data, loc + 36), ct = i16(data, loc + 38), cr = i16(data, loc + 40), cb = i16(data, loc + 42);
      let p = loc + cbH; const end = Math.min(data.length, loc + lcb);
      let img = null, props = new Map();
      if (mm === 0x66) p += 1 + data[p];
      if (mm === 0x64 || mm === 0x66) {
        const recs = oaRecs(data, p, end); const blips = [];
        for (const r of recs) {
          if (r.type === 0xF004) for (const x of oaRecs(data, r.start, r.end)) if (x.type === 0xF00B || x.type === 0xF122) for (const [k, v] of oaProps(data, x)) props.set(k, v);
          if (r.type === 0xF007) { const cbName = data[r.start + 33]; const br = oaRecs(data, r.start + 36 + cbName, r.end)[0]; blips.push(br ? readBlip(data, br, warn) : null); }
          if (r.type >= 0xF018 && r.type <= 0xF117) blips.push(readBlip(data, r, warn));
        }
        const pib = props.get(0x104); img = (pib && blips[pib.v - 1]) || blips.find(Boolean) || null;
      } else if (lcb > cbH) { img = { ext: "wmf", mime: "image/x-wmf", bytes: wmfPlaceable(data.subarray(p, end), new Uint8Array(40), 0) }; }
      if (!img) { warn("알 수 없는 형식의 인라인 그림이 있어 빠뜨렸습니다."); return ""; }
      let w = Math.round((dxaGoal - cl - cr) * mx / 1000), h = Math.round((dyaGoal - ct - cb) * my / 1000);
      if (w <= 0 || h <= 0) { w = Math.max(1, Math.round(dxaGoal * mx / 1000)); h = Math.max(1, Math.round(dyaGoal * my / 1000)); }
      const crop = dxaGoal > 0 && dyaGoal > 0 && (cl || ct || cr || cb) ? { l: Math.round(cl / dxaGoal * 1e5), t: Math.round(ct / dyaGoal * 1e5), r: Math.round(cr / dxaGoal * 1e5), b: Math.round(cb / dyaGoal * 1e5) } : cropOf(props);
      const rid = addImage(part, img); const id = docPrId++;
      const cx = Math.max(1, w * EMU), cy = Math.max(1, h * EMU); const name = propStr(props, 0x380) || `그림 ${id}`; const descr = propStr(props, 0x381);
      return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${esc(name)}"${descr ? ` descr="${esc(descr)}"` : ""}/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>${picGraphic(rid, id, cx, cy, name, descr, crop)}</wp:inline></w:drawing>`;
    }

    const SPT = { 1: "rect", 2: "roundRect", 3: "ellipse", 4: "diamond", 5: "triangle", 6: "rtTriangle", 7: "parallelogram", 8: "trapezoid", 9: "hexagon", 10: "octagon", 11: "plus", 12: "star5", 13: "rightArrow", 15: "homePlate", 16: "cube", 20: "line", 21: "plaque", 22: "can", 23: "donut", 32: "straightConnector1", 55: "chevron", 56: "pentagon", 61: "wedgeRectCallout", 66: "leftArrow", 67: "downArrow", 68: "upArrow", 69: "leftRightArrow", 70: "upDownArrow", 73: "lightningBolt", 74: "heart", 75: "rect", 96: "smileyFace", 183: "sun", 184: "moon", 187: "star4", 188: "wave", 202: "rect" };
    const ocolor = (v) => { const f = (v >>> 24) & 0xFF; if (f & 0x10 || f & 0x08 || f & 0x01) return null; return hex2(v & 255) + hex2((v >> 8) & 255) + hex2((v >> 16) & 255); };
    function floatingShape(part, a, ctxRender) {
      const sh = shapes.get(a.spid);
      if (!sh) { warn("떠 있는 개체 하나의 도형 정보를 찾지 못해 빠뜨렸습니다."); return ""; }
      if (sh.dropped) return "";
      const P = sh.props; const id = docPrId++;
      const cx = Math.max(1, (a.x1 - a.x0) * EMU), cy = Math.max(1, (a.y1 - a.y0) * EMU);
      const relH = ["margin", "page", "column"][a.bx] || "column", relV = ["margin", "page", "paragraph"][a.by] || "paragraph";
      const gbool = P.get(0x3BF); const behind = a.below || (gbool && (gbool.v & 0x200020) === 0x200020);
      const dist = (k, d) => { const p = P.get(k); return p ? p.v : d; };
      let wrap;
      switch (a.wr) { case 1: wrap = "<wp:wrapTopAndBottom/>"; break; case 3: wrap = "<wp:wrapNone/>"; break; case 4: wrap = `<wp:wrapTight wrapText="${["bothSides", "left", "right", "largest"][a.wrk] || "bothSides"}"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>`; break; case 5: wrap = `<wp:wrapThrough wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapThrough>`; break; default: wrap = `<wp:wrapSquare wrapText="${["bothSides", "left", "right", "largest"][a.wrk] || "bothSides"}"/>`; }
      const head = `<wp:anchor distT="${dist(0x385, 0)}" distB="${dist(0x387, 0)}" distL="${dist(0x384, 114300)}" distR="${dist(0x386, 114300)}" simplePos="0" relativeHeight="${251658240 + id}" behindDoc="${behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${relH}"><wp:posOffset>${a.x0 * EMU}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="${relV}"><wp:posOffset>${a.y0 * EMU}</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrap}`;
      const name = propStr(P, 0x380) || `도형 ${id}`, descr = propStr(P, 0x381);
      const docPr = `<wp:docPr id="${id}" name="${esc(name)}"${descr ? ` descr="${esc(descr)}"` : ""}/>`;
      if (sh.group) {
        // 묶은 도형: 안에 든 그림 하나라도 살린다
        const pics = sh.children.map((c) => shapes.get(c)).filter((c) => c && c.props.get(0x104));
        if (!pics.length) { warn("묶은 도형(그룹)은 옮기지 못했습니다."); return ""; }
        warn("묶은 도형(그룹)은 안의 그림만 옮겼습니다.");
        const img = blipFromStore(pics[0].props.get(0x104).v); if (!img) return "";
        const rid = addImage(part, img);
        return `<w:drawing>${head}${docPr}<wp:cNvGraphicFramePr/>${picGraphic(rid, id, cx, cy, name, descr, null)}</wp:anchor></w:drawing>`;
      }
      const pib = P.get(0x104);
      if (pib && sh.type !== 202) {
        const img = blipFromStore(pib.v); if (!img) { warn("떠 있는 그림 하나의 자료를 찾지 못했습니다."); return ""; }
        const rid = addImage(part, img);
        return `<w:drawing>${head}${docPr}<wp:cNvGraphicFramePr/>${picGraphic(rid, id, cx, cy, name, descr, cropOf(P))}</wp:anchor></w:drawing>`;
      }
      // 도형·글상자
      const prst = SPT[sh.type] || "rect"; if (!SPT[sh.type]) warn(`알 수 없는 도형 모양(${sh.type})은 사각형으로 옮겼습니다.`);
      const fb = P.get(0x1BF), lb = P.get(0x1FF);
      const filled = fb ? ((fb.v & 0x100000) ? !!(fb.v & 0x10) : true) : true;
      const lined = lb ? ((lb.v & 0x80000) ? !!(lb.v & 0x8) : true) : true;
      const fc = P.get(0x181) ? ocolor(P.get(0x181).v) : "FFFFFF", lc = P.get(0x1C0) ? ocolor(P.get(0x1C0).v) : "000000";
      const lw = P.get(0x1CB) ? P.get(0x1CB).v : 9525;
      const isLine = prst === "line" || prst === "straightConnector1";
      const spPr = `<wps:spPr><a:xfrm${sh.flipH ? ' flipH="1"' : ""}${sh.flipV ? ' flipV="1"' : ""}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${isLine ? "" : filled ? `<a:solidFill><a:srgbClr val="${fc || "FFFFFF"}"/></a:solidFill>` : "<a:noFill/>"}${lined ? `<a:ln w="${lw}"><a:solidFill><a:srgbClr val="${lc || "000000"}"/></a:solidFill></a:ln>` : "<a:ln><a:noFill/></a:ln>"}</wps:spPr>`;
      let txt = "";
      const story = txbxStory.get(sh.spid) || (P.get(0x80) ? [...txbxStory.values()][(P.get(0x80).v >>> 16) - 1] : null);
      if (story && ctxRender) txt = `<wps:txbx><w:txbxContent>${ctxRender(story[0], story[1])}</w:txbxContent></wps:txbx>`;
      const ins = (k, d) => (P.get(k) ? P.get(k).v : d);
      const anchorTxt = ["t", "ctr", "b", "t", "ctr", "b", "t", "ctr", "b", "t"][ins(0x87, 0)] || "t";
      const body = `<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="${ins(0x81, 91440)}" tIns="${ins(0x82, 45720)}" rIns="${ins(0x83, 91440)}" bIns="${ins(0x84, 45720)}" anchor="${anchorTxt}"><a:noAutofit/></wps:bodyPr>`;
      return `<w:drawing>${head}${docPr}<wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr${txt ? ' txBox="1"' : ""}/>${spPr}${txt}${body}</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>`;
    }

    // ═════════ 필드 짝 맞추기 ═════════
    function scanFields(cp0, cp1) {
      const m = new Map(); const st = [];
      for (let cp = cp0; cp < cp1; cp++) {
        const c = chars[cp];
        if (c === 0x13) st.push({ begin: cp, sep: -1, end: -1 });
        else if (c === 0x14 && st.length) st[st.length - 1].sep = cp;
        else if (c === 0x15 && st.length) { const f = st.pop(); f.end = cp; m.set(f.begin, f); }
      }
      for (const f of m.values()) {
        let s = ""; const e = f.sep >= 0 ? f.sep : f.end; let depth = 0;
        for (let cp = f.begin + 1; cp < e; cp++) { const c = chars[cp]; if (c === 0x13) depth++; else if (c === 0x15) depth--; else if (!depth && c >= 0x20) s += String.fromCharCode(c); }
        f.instr = s.trim();
        f.type = (/^\s*([A-Za-z]+)/.exec(f.instr) || [, ""])[1].toUpperCase();
      }
      return m;
    }
    const DROP = new Set(["EMBED", "SHAPE", "INCLUDEPICTURE", "FORMTEXT", "FORMCHECKBOX", "FORMDROPDOWN", "LINK", "IMPORT", "CONTROL", "ADDIN"]);

    // ═════════ 이야기 그리기 ═════════
    // ctx: { part, kind: "main"|"note"|"hdr"|"txbx"|"comment", spa: Map, fields }
    function renderStory(cp0, cp1, ctx) {
      if (cp1 <= cp0) return "";
      const paras = paragraphs(cp0, cp1);
      // 머리말·꼬리말 이야기 끝의 지킴(guard) 문단 표시는 뺀다
      if (ctx.kind === "hdr" && paras.length > 1) { const l = paras[paras.length - 1]; if (l.cp1 === l.cp0 && l.depth === 0) paras.pop(); }
      ctx.fields = scanFields(cp0, cp1);
      ctx.fstack = [];
      return blocks(paras, 0, paras.length, 0, ctx);
    }
    function blocks(paras, i, end, depth, ctx) {
      let x = "";
      while (i < end) {
        const p = paras[i];
        if (p.depth > depth) { let j = i; while (j < end && paras[j].depth > depth) j++; x += table(paras, i, j, depth + 1, ctx); i = j; }
        else { x += paraXml(p, ctx); i++; }
      }
      return x;
    }

    // 표 ───────────
    function tapOf(p) {
      const t = { centers: [], tcs: [], shd: [], bd: {}, cellBrc: [], vm: [], va: [], h: 0, header: false, cantSplit: false, jc: null, gap: 0, width: null, cellMar: null, cellW: [] };
      const list = p.tapS || [];
      for (const s of list) {
        const v = s.v;
        switch (s.op) {
          case 0xD608: case 0xD606: {
            const n = v[0]; t.centers = []; for (let k = 0; k <= n; k++) t.centers.push(i16(v, 1 + k * 2));
            let o = 1 + (n + 1) * 2; t.tcs = [];
            for (let k = 0; k < n; k++) {
              if (o + 20 <= v.length) { const g = u16(v, o); t.tcs.push({ firstMerged: !!(g & 1), merged: !!(g & 2), vertMerge: !!(g & 0x20), vertRestart: !!(g & 0x40), vAlign: (g >> 7) & 3, brc: [brc80(v, o + 4), brc80(v, o + 8), brc80(v, o + 12), brc80(v, o + 16)] }); o += 20; }
              else t.tcs.push({ brc: [] });
            }
            break;
          }
          case 0x9602: t.gap = si16(s); break;
          case 0x9407: t.h = si16(s); break;
          case 0x3404: t.header = !!sv8(s); break;
          case 0x3403: case 0x3466: t.cantSplit = !!sv8(s); break;
          case 0x5400: case 0x548A: t.jc = sv16(s); break;
          case 0xF614: t.width = { type: v[0], w: u16(v, 1) }; break;
          case 0xD605: for (let k = 0; k < 6; k++) t.bd[["top", "left", "bottom", "right", "insideH", "insideV"][k]] = brc80(v, k * 4); break;
          case 0xD613: for (let k = 0; k < 6; k++) t.bd[["top", "left", "bottom", "right", "insideH", "insideV"][k]] = brc(v, k * 8); break;
          case 0xD609: for (let k = 0; k * 2 + 1 < v.length; k++) t.shd[k] = shd80(u16(v, k * 2)); break;
          case 0xD612: for (let k = 0; k * 10 + 9 < v.length; k++) t.shd[k] = shd(v, k * 10); break;
          case 0xD616: for (let k = 0; k * 10 + 9 < v.length; k++) t.shd[22 + k] = shd(v, k * 10); break;
          case 0xD60C: for (let k = 0; k * 10 + 9 < v.length; k++) t.shd[44 + k] = shd(v, k * 10); break;
          case 0xD620: case 0xD62F: {
            const a = v[0], b = v[1], m = v[2]; const bb = s.op === 0xD620 ? brc80(v, 3) : brc(v, 3);
            for (let k = a; k < b; k++) { t.cellBrc[k] = t.cellBrc[k] || []; for (let q = 0; q < 4; q++) if (m & (1 << q)) t.cellBrc[k][q] = bb || { val: "nil" }; }
            break;
          }
          case 0xD62B: t.vm[v[0]] = v[1]; break;
          case 0xD62C: for (let k = v[0]; k < v[1]; k++) t.va[k] = v[2]; break;
          case 0xD634: case 0xD632: { const a = v[0], b = v[1], m = v[2], w = u16(v, 4); if (s.op === 0xD634 || (a === 0 && b >= t.tcs.length)) { t.cellMar = t.cellMar || {}; for (let q = 0; q < 4; q++) if (m & (1 << q)) t.cellMar[["top", "left", "bottom", "right"][q]] = w; } break; }
          case 0xD635: for (let k = v[0]; k < v[1]; k++) t.cellW[k] = { type: v[2], w: u16(v, 3) }; break;
          default: break;
        }
      }
      return t;
    }
    function table(paras, i, j, d, ctx) {
      const rows = []; let cells = [], start = i;
      const isCellEnd = (p) => (d === 1 ? p.depth === 1 && p.mark === 7 && !p.pap.ttp : p.depth === d && p.pap.innerCell && !p.pap.innerTtp);
      const isRowEnd = (p) => (d === 1 ? p.depth === 1 && p.pap.ttp : p.depth === d && p.pap.innerTtp);
      for (let k = i; k < j; k++) {
        const p = paras[k];
        if (isRowEnd(p)) { p.tapS = p.tapS || p.allS; rows.push({ cells, tap: tapOf(p) }); cells = []; start = k + 1; }
        else if (isCellEnd(p)) { cells.push([start, k + 1]); start = k + 1; }
      }
      if (cells.length || start < j) { if (start < j) cells.push([start, j]); rows.push({ cells, tap: tapOf({}) }); warn("끝 표시가 없는 표 줄이 있어 어림잡아 옮겼습니다."); }
      if (!rows.length) return "";
      // 칸 경계 → 격자
      const bset = new Set();
      for (const r of rows) { if (!r.tap.centers.length) { const n = r.cells.length || 1; r.tap.centers = Array.from({ length: n + 1 }, (_, k) => Math.round(k * 9000 / n)); } r.tap.centers.forEach((c) => bset.add(c)); }
      const grid = [...bset].sort((a, b) => a - b);
      const gi = (x) => grid.indexOf(x);
      const t0 = rows[0].tap;
      let x = "<w:tbl><w:tblPr>";
      if (t0.width && t0.width.type >= 2) x += `<w:tblW w:w="${t0.width.w}" w:type="${t0.width.type === 2 ? "pct" : "dxa"}"/>`; else x += '<w:tblW w:w="0" w:type="auto"/>';
      if (t0.jc != null) x += `<w:jc w:val="${["left", "center", "right"][t0.jc] || "left"}"/>`;
      else x += `<w:tblInd w:w="${grid[0] + t0.gap}" w:type="dxa"/>`;
      const bdKeys = ["top", "left", "bottom", "right", "insideH", "insideV"];
      if (bdKeys.some((k) => t0.bd[k])) x += `<w:tblBorders>${bdKeys.map((k) => brcXml(k, t0.bd[k])).join("")}</w:tblBorders>`;
      x += '<w:tblLayout w:type="fixed"/>';
      const cm = t0.cellMar || {};
      x += `<w:tblCellMar>${cm.top != null ? `<w:top w:w="${cm.top}" w:type="dxa"/>` : ""}<w:left w:w="${cm.left != null ? cm.left : t0.gap}" w:type="dxa"/>${cm.bottom != null ? `<w:bottom w:w="${cm.bottom}" w:type="dxa"/>` : ""}<w:right w:w="${cm.right != null ? cm.right : t0.gap}" w:type="dxa"/></w:tblCellMar>`;
      x += '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="0"/></w:tblPr>';
      x += `<w:tblGrid>${grid.slice(1).map((g, k) => `<w:gridCol w:w="${Math.max(1, g - grid[k])}"/>`).join("")}</w:tblGrid>`;
      for (const r of rows) {
        const t = r.tap; const cs = t.centers;
        let trPr = "";
        const before = gi(cs[0]), after = grid.length - 1 - gi(cs[cs.length - 1]);
        if (before > 0) trPr += `<w:gridBefore w:val="${before}"/><w:wBefore w:w="${cs[0] - grid[0]}" w:type="dxa"/>`;
        if (after > 0) trPr += `<w:gridAfter w:val="${after}"/><w:wAfter w:w="${grid[grid.length - 1] - cs[cs.length - 1]}" w:type="dxa"/>`;
        if (t.cantSplit) trPr += "<w:cantSplit/>";
        if (t.h) trPr += `<w:trHeight w:val="${Math.abs(t.h)}" w:hRule="${t.h < 0 ? "exact" : "atLeast"}"/>`;
        if (t.header) trPr += "<w:tblHeader/>";
        x += `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ""}`;
        // 칸 모으기(옛 가로 합치기 반영)
        const out = [];
        r.cells.forEach((c, k) => {
          const tc = t.tcs[k] || { brc: [] }; const a = cs[k] != null ? cs[k] : cs[cs.length - 1], b = cs[k + 1] != null ? cs[k + 1] : a;
          if (tc.merged && !tc.firstMerged && out.length) { const prev = out[out.length - 1]; prev.b = Math.max(prev.b, b); prev.extra.push(c); return; }
          out.push({ k, a, b, c, tc, extra: [] });
        });
        if (!out.length) out.push({ k: 0, a: cs[0], b: cs[cs.length - 1], c: null, tc: { brc: [] }, extra: [] });
        for (const o of out) {
          const span = Math.max(1, gi(o.b) - gi(o.a));
          let tcPr = `<w:tcW w:w="${Math.max(0, o.b - o.a)}" w:type="dxa"/>`;
          if (span > 1) tcPr += `<w:gridSpan w:val="${span}"/>`;
          const vmf = t.vm[o.k];
          if (vmf === 3 || (vmf == null && o.tc.vertRestart)) tcPr += '<w:vMerge w:val="restart"/>';
          else if (vmf === 1 || (vmf == null && o.tc.vertMerge)) tcPr += "<w:vMerge/>";
          const cb = []; for (let q = 0; q < 4; q++) cb[q] = (t.cellBrc[o.k] && t.cellBrc[o.k][q]) || o.tc.brc[q] || null;
          if (cb.some(Boolean)) tcPr += `<w:tcBorders>${brcXml("top", cb[0])}${brcXml("left", cb[1])}${brcXml("bottom", cb[2])}${brcXml("right", cb[3])}</w:tcBorders>`;
          if (t.shd[o.k] && !(t.shd[o.k].fill === "auto" && t.shd[o.k].val === "clear")) tcPr += shdXml(t.shd[o.k]);
          const va = t.va[o.k] != null ? t.va[o.k] : o.tc.vAlign;
          if (va) tcPr += `<w:vAlign w:val="${["top", "center", "bottom"][va] || "top"}"/>`;
          let inner = "";
          for (const rg of [o.c, ...o.extra]) if (rg) inner += blocks(paras, rg[0], rg[1], d, ctx);
          if (!/<w:p[ >]/.test(inner) || /<\/w:tbl>$/.test(inner)) inner += "<w:p/>";
          x += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inner}</w:tc>`;
        }
        x += "</w:tr>";
      }
      return x + "</w:tbl>";
    }

    // 문단 ───────────
    const chpCache = new Map();
    function chpFor(seg, istdP) {
      const key = istdP + "|" + (seg.gp ? Array.from(seg.gp).join(",") : "") + "|" + (seg.prm.length ? seg.prm.map((s) => s.op + ":" + Array.from(s.v).join(".")).join(",") : "");
      let r = chpCache.get(key); if (r) return r;
      const all = sprms(seg.gp).concat(seg.prm.filter((s) => s.sgc === 2));
      let cistd = 10; for (const s of all) if (s.op === 0x4A30) cistd = sv16(s);
      const tb = { ...styleToggles(istdP) }; if (cistd !== 10) Object.assign(tb, styleToggles(cistd));
      const c = chpFrom(all, {}, tb);
      const cst = cistd !== 10 && sty(cistd) && sty(cistd).stk === 2 ? sty(cistd).id : null;
      const { spec, picLoc, fData, ole2, obj, del, ins, sym } = c;
      const symFont = c.ftc0 != null && fonts[c.ftc0] && fonts[c.ftc0].chs === 2 ? fonts[c.ftc0].name : null;
      r = { xml: rPrXml(c, cst), spec, picLoc, fData, ole2, obj, del, ins, sym, symFont };
      chpCache.set(key, r); return r;
    }
    function paraXml(p, ctx) {
      if (p.pap.ttp || p.pap.innerTtp) return "";
      const pap = p.pap; const istd = pap.istd || 0; const st = sty(istd);
      // 목록
      let num = null, ilvl = 0;
      if (pap.ilfo != null) { const n = pap.ilfo; if (validIlfo(n)) { num = n; ilvl = pap.ilvl || 0; } else if ((n === 0 || n < 0) && styleNum(istd)) num = 0; }
      else if (pap.ilvl != null && validIlfo(styleNum(istd))) { num = styleNum(istd); ilvl = pap.ilvl; }
      // 구역
      let sectPr = "";
      if (ctx.kind === "main" && sedEnd.has(p.cp1) && !ctx.inTable) sectPr = sectXml(sedEnd.get(p.cp1), ctx);
      // 문단 표시 글자 서식
      let markRPr = "";
      if (!p.noMark && p.cp1 < cpMax) { const segs = charSegs(p.cp1, p.cp1 + 1); if (segs[0]) { const c = chpFor(segs[0], istd); if (c.xml) markRPr = `<w:rPr>${c.xml}</w:rPr>`; } }
      const pPr = pPrXml(pap, { style: st && st.stk === 1 && istd !== 0 ? st.id : null, num, ilvl, rPr: markRPr, sectPr });
      return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${runsXml(p, ctx, istd)}</w:p>`;
    }
    function runsXml(p, ctx, istd) {
      let x = ""; let buf = "", cur = null;
      const flush = () => { if (buf) { x += `<w:r>${cur && cur.xml ? `<w:rPr>${cur.xml}</w:rPr>` : ""}${buf}</w:r>`; buf = ""; } };
      const emit = (c, inner) => { if (!cur || cur.xml !== c.xml) { flush(); cur = c; } buf += inner; };
      const solo = (c, inner) => { flush(); cur = c; x += `<w:r>${c && c.xml ? `<w:rPr>${c.xml}</w:rPr>` : ""}${inner}</w:r>`; };
      let text = ""; let textC = null;
      const flushText = () => { if (text) { const t = clean(text); if (t) emit(textC, inInstr() ? `<w:instrText xml:space="preserve">${esc(t)}</w:instrText>` : `<w:t xml:space="preserve">${esc(t)}</w:t>`); text = ""; } };
      const marks = (cp) => {
        const bs = bkStarts.get(cp), be = bkEnds.get(cp), cs = cmStarts.get(cp), ce = cmEnds.get(cp);
        if (!(bs || be || cs || ce)) return;
        flushText(); flush();
        if (be) for (const id of be) if (ctx.bkOpen && ctx.bkOpen.has(id)) { x += `<w:bookmarkEnd w:id="${id}"/>`; ctx.bkOpen.delete(id); }
        if (ce) for (const id of ce) if (ctx.cmOpen && ctx.cmOpen.has(id)) { x += `<w:commentRangeEnd w:id="${id}"/>`; ctx.cmOpen.delete(id); }
        if (bs) for (const b of bs) { x += `<w:bookmarkStart w:id="${b.id}" w:name="${esc(b.name)}"/>`; (ctx.bkOpen = ctx.bkOpen || new Set()).add(b.id); }
        if (cs) for (const id of cs) { x += `<w:commentRangeStart w:id="${id}"/>`; (ctx.cmOpen = ctx.cmOpen || new Set()).add(id); }
      };
      const fs = ctx.fstack;
      const skipping = () => fs.some((f) => f.kind !== "complex" && f.phase === "code");
      const inInstr = () => fs.length && fs[fs.length - 1].kind === "complex" && fs[fs.length - 1].phase === "code";
      for (const seg of charSegs(p.cp0, p.cp1)) {
        const c = chpFor(seg, istd);
        if (c.del) { if (!ctx.warnedDel) { warn("변경 내용 추적의 지운 글은 빼고, 넣은 글은 받아들인 상태로 옮겼습니다."); ctx.warnedDel = true; } continue; }
        for (let cp = seg.cp0; cp < seg.cp1; cp++) {
          const ch = chars[cp];
          // 책갈피
          if (ctx.kind === "main") marks(cp);
          if (ch === 0x13) {
            flushText();
            const f = ctx.fields.get(cp);
            if (skipping() || !f) { fs.push({ kind: "drop", phase: "code", nested: true }); continue; }
            let kind = "complex";
            if (DROP.has(f.type)) kind = "drop";
            else if (f.type === "HYPERLINK" && f.sep >= 0 && f.end < p.cp1 && f.begin >= p.cp0 && ctx.kind !== "txbxNo") kind = "link";
            fs.push({ kind, phase: "code", f });
            if (kind === "complex") solo(c, '<w:fldChar w:fldCharType="begin"/>');
            if (f.type === "EMBED") warn("끼워 넣은 OLE 개체(차트·수식 등)는 미리보기 그림으로만 옮겼습니다.");
            continue;
          }
          if (ch === 0x14) {
            flushText(); const f = fs[fs.length - 1]; if (!f) continue;
            if (f.nested) continue;
            f.phase = "result";
            if (f.kind === "complex") solo(c, '<w:fldChar w:fldCharType="separate"/>');
            else if (f.kind === "link") {
              flush(); const m = /HYPERLINK\s+(?:"([^"]*)"|(\S+))?(.*)$/i.exec(f.f.instr) || [];
              const url = (m[1] || m[2] || "").trim(); const an = /\\l\s+"([^"]*)"/.exec(f.f.instr);
              if (url) x += `<w:hyperlink r:id="${addRel(ctx.part, "hyperlink", url, true)}"${an ? ` w:anchor="${esc(an[1])}"` : ""} w:history="1">`;
              else if (an) x += `<w:hyperlink w:anchor="${esc(an[1])}" w:history="1">`;
              else x += "<w:hyperlink>";
            }
            continue;
          }
          if (ch === 0x15) {
            flushText(); const f = fs.pop(); if (!f || f.nested) continue;
            if (f.kind === "complex") solo(c, '<w:fldChar w:fldCharType="end"/>');
            else if (f.kind === "link") { flush(); if (f.phase === "result") x += "</w:hyperlink>"; }
            continue;
          }
          if (skipping()) continue;
          if (inInstr()) { if (ch >= 0x20 || ch === 9) { if (!textC || textC.xml !== c.xml) { flushText(); textC = c; } text += String.fromCharCode(ch); } continue; }
          // 특수 글자
          if (ch < 0x20 || (c.spec && (ch === 0x28 || ch === 0x01 || ch === 0x08)) || (c.sym && ch === 0x28)) {
            flushText();
            switch (ch) {
              case 9: emit(c, "<w:tab/>"); break;
              case 11: emit(c, "<w:br/>"); break;
              case 12: if (!(ctx.kind === "main" && sedEnd.has(cp))) emit(c, '<w:br w:type="page"/>'); break;
              case 14: emit(c, '<w:br w:type="column"/>'); break;
              case 0x1E: emit(c, "<w:noBreakHyphen/>"); break;
              case 0x1F: emit(c, "<w:softHyphen/>"); break;
              case 0x01:
                if (c.spec && !c.fData && c.picLoc != null) { const d = inlinePicture(ctx.part, c.picLoc); if (d) solo(c, d); }
                break;
              case 0x08:
                if (c.spec) { const a = (ctx.kind === "hdr" || ctx.kind === "hdrTxbx" ? spaHdr : spaMain).get(cp); if (a) { const d = floatingShape(ctx.part, a, (s0, s1) => renderSub(s0, s1, ctx.part, ctx.kind === "hdr" ? "hdrTxbx" : "txbx")); if (d) solo(c, d); } }
                break;
              case 0x02: {
                if (ctx.kind === "note") { solo(c, ctx.noteKind === "footnote" ? "<w:footnoteRef/>" : "<w:endnoteRef/>"); break; }
                const n = noteRefs.get(cp); if (n) solo(c, `<w:${n.kind}Reference w:id="${n.id}"/>`);
                break;
              }
              case 0x05: {
                if (ctx.kind === "comment") { solo(c, "<w:annotationRef/>"); break; }
                const cm = atnRefs.get(cp); if (cm) { flush(); if (cm.rs == null) x += `<w:commentRangeStart w:id="${cm.id}"/><w:commentRangeEnd w:id="${cm.id}"/>`; else if (ctx.cmOpen && ctx.cmOpen.has(cm.id)) { x += `<w:commentRangeEnd w:id="${cm.id}"/>`; ctx.cmOpen.delete(cm.id); } solo(c, `<w:commentReference w:id="${cm.id}"/>`); }
                break;
              }
              case 0x28: if (c.sym) solo(c, `<w:sym w:font="${esc(fontName(c.sym[0]) || "Symbol")}" w:char="${c.sym[1].toString(16).toUpperCase().padStart(4, "0")}"/>`); else { textC = c; text += "("; } break;
              default: break;
            }
            continue;
          }
          // 각주 사용자 표시
          if (ctx.kind === "main" && noteRefs.has(cp) && !noteRefs.get(cp).auto) { flushText(); const n = noteRefs.get(cp); solo(c, `<w:${n.kind}Reference w:customMarkFollows="1" w:id="${n.id}"/>`); }
          // 기호 글꼴(Symbol·Wingdings 등)의 사용자 영역 글자 → w:sym
          if (c.symFont && ch >= 0xF020 && ch <= 0xF0FF) { flushText(); emit(c, `<w:sym w:font="${esc(c.symFont)}" w:char="${ch.toString(16).toUpperCase()}"/>`); continue; }
          if (!textC || textC.xml !== c.xml) { flushText(); textC = c; }
          text += String.fromCharCode(ch);
        }
      }
      flushText(); flush();
      if (ctx.kind === "main") marks(p.cp1);
      return x;
    }
    function renderSub(s0, s1, part, kind) { const ctx = { part, kind }; const r = renderStory(s0, s1, ctx); return r || "<w:p/>"; }

    // ═════════ 구역 → sectPr ═════════
    const hddPl = plc(F.PlcfHdd, 0);
    const hdrParts = new Map(); let hdrN = 0, ftrN = 0;
    const docPart = mkPart("word/document.xml");
    function storyHdd(i) { const a = hddPl.cps[i], b = hddPl.cps[i + 1]; if (a == null || b == null || b <= a) return null; return [S.hdd[0] + a, S.hdd[0] + b]; }
    function sectXml(i, ctx) {
      const sc = sections[i]; const v = { bkc: 2, xa: 12240, ya: 15840, l: 1800, r: 1800, t: 1440, b: 1440, ht: 720, hb: 720, gut: 0, cols: 1, colSp: 720, even: true, colW: [], colS: [] };
      for (const s of sc.ss) {
        switch (s.op) {
          case 0x3009: v.bkc = sv8(s); break;
          case 0x300A: v.title = !!sv8(s); break;
          case 0x500B: v.cols = sv16(s) + 1; break;
          case 0x900C: v.colSp = sv16(s); break;
          case 0x3005: v.even = !!sv8(s); break;
          case 0xF203: v.colW[s.v[0]] = u16(s.v, 1); break;
          case 0xF204: v.colS[s.v[0]] = u16(s.v, 1); break;
          case 0x300E: v.nfcPgn = sv8(s); break;
          case 0x3011: v.restart = !!sv8(s); break;
          case 0x501C: v.pgnStart = sv16(s); break;
          case 0x301D: v.orient = sv8(s); break;
          case 0xB01F: v.xa = sv16(s); break;
          case 0xB020: v.ya = sv16(s); break;
          case 0xB021: v.l = sv16(s); break;
          case 0xB022: v.r = sv16(s); break;
          case 0x9023: v.t = si16(s); break;
          case 0x9024: v.b = si16(s); break;
          case 0xB025: v.gut = sv16(s); break;
          case 0xB017: v.ht = sv16(s); break;
          case 0xB018: v.hb = sv16(s); break;
          case 0x301A: v.vjc = sv8(s); break;
          case 0x3019: v.lBetween = !!sv8(s); break;
          case 0x9031: v.pitch = si16(s); break;
          case 0x5032: v.clm = sv16(s); break;
          case 0x5033: v.textFlow = sv16(s); break;
          case 0x522F: case 0x702B: case 0x702C: case 0x702D: case 0x702E: case 0xD234: case 0xD235: case 0xD236: case 0xD237: if (!v.pgbWarn) { v.pgbWarn = 1; warn("쪽 테두리는 옮기지 못했습니다."); } break;
          case 0x5015: if (!v.lnWarn) { v.lnWarn = 1; warn("줄 번호는 옮기지 못했습니다."); } break;
          default: break;
        }
      }
      let x = "<w:sectPr>";
      // 이야기가 비면 앞 구역 것을 물려받는다. 쓰이는 종류(첫 쪽·짝수 쪽)만 적는다.
      const types = [["header", "even", 0], ["header", "default", 1], ["footer", "even", 2], ["footer", "default", 3], ["header", "first", 4], ["footer", "first", 5]];
      for (const [kind, type, k] of types) {
        if (type === "even" && !dop.facing) continue;
        if (type === "first" && !v.title) continue;
        let r = null; for (let q = i; q >= 0 && !r; q--) r = storyHdd(6 + q * 6 + k);
        if (!r) continue;
        const key = r.join(":"); let entry = hdrParts.get(key);
        if (!entry) {
          const nm = kind === "header" ? `header${++hdrN}.xml` : `footer${++ftrN}.xml`; const part = mkPart("word/" + nm);
          const body = renderSub(r[0], r[1], part, "hdr");
          entry = { nm, part, kind, body }; hdrParts.set(key, entry);
        }
        const rid = entry.rid || (entry.rid = addRel(docPart, kind, entry.nm));
        x += `<w:${kind}Reference w:type="${type}" r:id="${rid}"/>`;
      }
      x += `<w:type w:val="${["continuous", "nextColumn", "nextPage", "evenPage", "oddPage"][v.bkc] || "nextPage"}"/>`;
      const land = v.orient === 2;
      x += `<w:pgSz w:w="${v.xa}" w:h="${v.ya}"${land ? ' w:orient="landscape"' : ""}/>`;
      x += `<w:pgMar w:top="${v.t}" w:right="${v.r}" w:bottom="${v.b}" w:left="${v.l}" w:header="${v.ht}" w:footer="${v.hb}" w:gutter="${v.gut}"/>`;
      if (v.nfcPgn || v.restart) x += `<w:pgNumType${v.nfcPgn ? ` w:fmt="${nfcName(v.nfcPgn)}"` : ""}${v.restart ? ` w:start="${v.pgnStart || 1}"` : ""}/>`;
      if (v.cols > 1 && !v.even && v.colW.length) x += `<w:cols w:num="${v.cols}" w:space="${v.colSp}" w:equalWidth="0"${v.lBetween ? ' w:sep="1"' : ""}>${Array.from({ length: v.cols }, (_, k) => `<w:col w:w="${v.colW[k] || 1000}"${k < v.cols - 1 ? ` w:space="${v.colS[k] != null ? v.colS[k] : v.colSp}"` : ""}/>`).join("")}</w:cols>`;
      else x += `<w:cols${v.cols > 1 ? ` w:num="${v.cols}"` : ""} w:space="${v.colSp}"${v.lBetween ? ' w:sep="1"' : ""}/>`;
      if (v.vjc) x += `<w:vAlign w:val="${["top", "center", "both", "bottom"][v.vjc] || "top"}"/>`;
      if (v.title) x += "<w:titlePg/>";
      if (v.textFlow === 1 || v.textFlow === 3) x += '<w:textDirection w:val="tbRl"/>';
      x += `<w:docGrid${v.clm ? ` w:type="${["default", "lines", "linesAndChars", "snapToChars"][v.clm] || "default"}"` : ""}${v.pitch ? ` w:linePitch="${v.pitch}"` : ""}/>`;
      return x + "</w:sectPr>";
    }

    // ═════════ 본문 ═════════
    const mainCtx = { part: docPart, kind: "main" };
    let body = renderStory(S.main[0], S.main[1], mainCtx);
    if (mainCtx.cmOpen) for (const id of mainCtx.cmOpen) body = body.replace(/(<\/w:p>)(?![\s\S]*<\/w:p>)/, `<w:commentRangeEnd w:id="${id}"/>$1`);
    if (mainCtx.bkOpen) for (const id of mainCtx.bkOpen) body = body.replace(/(<\/w:p>)(?![\s\S]*<\/w:p>)/, `<w:bookmarkEnd w:id="${id}"/>$1`);
    const lastSect = sectXml(sections.length - 1, mainCtx);
    if (!body) body = "<w:p/>";

    // 각주·미주
    const noteParts = {};
    for (const kind of ["footnote", "endnote"]) {
      if (!notes[kind].length) continue;
      const part = mkPart(`word/${kind}s.xml`);
      let x = `<w:${kind} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;
      for (const n of notes[kind]) { const ctx = { part, kind: "note", noteKind: kind }; x += `<w:${kind} w:id="${n.id}">${renderStory(n.cp0, n.cp1, ctx) || "<w:p/>"}</w:${kind}>`; }
      noteParts[kind] = { part, xml: x };
    }
    // 메모
    let commentsXml = null, commentsPart = null;
    if (comments.length) {
      commentsPart = mkPart("word/comments.xml");
      commentsXml = comments.map((c) => `<w:comment w:id="${c.id}" w:author="${esc(c.author)}" w:initials="${esc(c.initials)}">${renderStory(c.cp0, c.cp1, { part: commentsPart, kind: "comment" }) || "<w:p/>"}</w:comment>`).join("");
    }
    // 머리말에 남은 글상자 이야기(0x08 이 없는 글상자) 경고
    if (ccp.txbx && !shapes.size) warn("글상자 글을 찾았지만 도형 정보가 없어 옮기지 못했습니다.");

    // ═════════ styles.xml ═════════
    const st0 = sty(0);
    const defFonts = { a: fontName(stshi.ftcAsci), e: fontName(stshi.ftcFE), o: fontName(stshi.ftcOther) };
    let stylesXml = `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts${defFonts.a ? ` w:ascii="${esc(defFonts.a)}"` : ""}${defFonts.o ? ` w:hAnsi="${esc(defFonts.o)}"` : ""}${defFonts.e ? ` w:eastAsia="${esc(defFonts.e)}"` : ""}${defFonts.a ? ` w:cs="${esc(defFonts.a)}"` : ""}/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-US" w:eastAsia="ko-KR" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`;
    void st0;
    const haveDefault = { paragraph: false, character: false, table: false, numbering: false };
    for (const st of styles) {
      if (!st) continue;
      const type = { 1: "paragraph", 2: "character", 3: "table", 4: "numbering" }[st.stk]; if (!type) continue;
      const isDef = (type === "paragraph" && st.istd === 0) || (type === "character" && st.sti === 65) || (type === "table" && st.sti === 105) || (type === "numbering" && st.sti === 107);
      let x = `<w:style w:type="${type}"${isDef && !haveDefault[type] ? ' w:default="1"' : ""} w:styleId="${esc(st.id)}"><w:name w:val="${esc(st.docxName)}"/>`;
      if (isDef) haveDefault[type] = true;
      const base = sty(st.istdBase); if (base && base.stk === st.stk) x += `<w:basedOn w:val="${esc(base.id)}"/>`;
      const next = sty(st.istdNext); if (type === "paragraph" && next && next.stk === 1 && next.istd !== st.istd) x += `<w:next w:val="${esc(next.id)}"/>`;
      if (st.hidden) x += "<w:semiHidden/>";
      if (st.sti === 0 || (st.sti >= 1 && st.sti <= 9)) x += "<w:qFormat/>";
      if (type === "paragraph" || type === "numbering") {
        const pap = papFrom(st.pS);
        let num = null, ilvl = 0; if (pap.ilfo != null && validIlfo(pap.ilfo)) { num = pap.ilfo; ilvl = pap.ilvl || 0; }
        const pp = pPrXml(pap, { num, ilvl }); if (pp) x += `<w:pPr>${pp}</w:pPr>`;
      }
      if (type === "paragraph" || type === "character") {
        const baseTog = st.istdBase >= 0 ? styleToggles(st.istdBase) : {};
        const c = chpFrom(st.cS, {}, baseTog); const rr = rPrXml(c); if (rr) x += `<w:rPr>${rr}</w:rPr>`;
      }
      if (type === "table") x += '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>';
      stylesXml += x + "</w:style>";
    }
    if (!haveDefault.paragraph) stylesXml += '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

    // ═════════ numbering.xml ═════════
    let numberingXml = null;
    if (lsts.length && lfos.length) {
      const lvlXml = (lv, i) => {
        if (!lv) return "";
        const nums = lv.nums.filter((n) => n > 0);
        let t = ""; for (let k = 0; k < lv.xst.length; k++) { const code = lv.xst.charCodeAt(k); if (code < 9 && nums.includes(k + 1)) t += "%" + (code + 1); else t += lv.xst[k]; }
        const pap = papFrom(lv.pS); const c = chpFrom(lv.cS, {}, {});
        const pp = pPrXml({ left: pap.left, first: pap.first, tabs: pap.tabs }); const rr = rPrXml(c);
        return `<w:lvl w:ilvl="${i}"><w:start w:val="${lv.start}"/><w:numFmt w:val="${nfcName(lv.nfc)}"/>${lv.restartLim && lv.restartLim < i + 1 && !lv.noRestart ? `<w:lvlRestart w:val="${lv.restartLim}"/>` : lv.noRestart ? '<w:lvlRestart w:val="0"/>' : ""}${lv.legal ? "<w:isLgl/>" : ""}<w:suff w:val="${["tab", "space", "nothing"][lv.follow] || "tab"}"/><w:lvlText w:val="${esc(clean(t))}"/><w:lvlJc w:val="${["left", "center", "right"][lv.jc] || "left"}"/>${pp ? `<w:pPr>${pp}</w:pPr>` : ""}${rr ? `<w:rPr>${rr}</w:rPr>` : ""}</w:lvl>`;
      };
      let x = "";
      lsts.forEach((l, k) => { x += `<w:abstractNum w:abstractNumId="${k}"><w:multiLevelType w:val="${l.simple ? "singleLevel" : l.hybrid ? "hybridMultilevel" : "multilevel"}"/>${l.lvls.map(lvlXml).join("")}</w:abstractNum>`; });
      lfos.forEach((lf, k) => {
        const a = lstIdx.get(lf.lsid); if (a == null) return;
        x += `<w:num w:numId="${k + 1}"><w:abstractNumId w:val="${a}"/>${lf.over.map((o) => `<w:lvlOverride w:ilvl="${o.ilvl}">${o.startAt != null ? `<w:startOverride w:val="${o.startAt}"/>` : ""}${o.lvl ? lvlXml(o.lvl, o.ilvl) : ""}</w:lvlOverride>`).join("")}</w:num>`;
      });
      numberingXml = x;
    }

    // ═════════ 묶기 ═════════
    const NS = 'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14 wp14"';
    const XH = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    const JSZ = G.JSZip; if (!JSZ) throw new Error("docx 묶기 도구(JSZip)가 없습니다.");
    const zip = new JSZ();
    const ct = [["/word/document.xml", "wordprocessingml.document.main+xml"], ["/word/styles.xml", "wordprocessingml.styles+xml"], ["/word/settings.xml", "wordprocessingml.settings+xml"], ["/word/fontTable.xml", "wordprocessingml.fontTable+xml"]];
    addRel(docPart, "styles", "styles.xml"); addRel(docPart, "settings", "settings.xml"); addRel(docPart, "fontTable", "fontTable.xml");
    if (numberingXml) { addRel(docPart, "numbering", "numbering.xml"); ct.push(["/word/numbering.xml", "wordprocessingml.numbering+xml"]); zip.file("word/numbering.xml", `${XH}<w:numbering ${NS}>${numberingXml}</w:numbering>`); }
    for (const kind of ["footnote", "endnote"]) {
      const np = noteParts[kind]; if (!np) continue;
      addRel(docPart, kind + "s", kind + "s.xml"); ct.push([`/word/${kind}s.xml`, `wordprocessingml.${kind}s+xml`]);
      zip.file(`word/${kind}s.xml`, `${XH}<w:${kind}s ${NS}>${np.xml}</w:${kind}s>`);
      if (np.part.rels.length) zip.file(`word/_rels/${kind}s.xml.rels`, relsXml(np.part));
    }
    if (commentsXml) { addRel(docPart, "comments", "comments.xml"); ct.push(["/word/comments.xml", "wordprocessingml.comments+xml"]); zip.file("word/comments.xml", `${XH}<w:comments ${NS}>${commentsXml}</w:comments>`); if (commentsPart.rels.length) zip.file("word/_rels/comments.xml.rels", relsXml(commentsPart)); }
    for (const e of hdrParts.values()) {
      const tag = e.kind === "header" ? "hdr" : "ftr";
      zip.file("word/" + e.nm, `${XH}<w:${tag} ${NS}>${e.body || "<w:p/>"}</w:${tag}>`);
      ct.push(["/word/" + e.nm, `wordprocessingml.${e.kind}+xml`]);
      if (e.part.rels.length) zip.file(`word/_rels/${e.nm}.rels`, relsXml(e.part));
    }
    zip.file("word/document.xml", `${XH}<w:document ${NS}><w:body>${body}${lastSect}</w:body></w:document>`);
    zip.file("word/styles.xml", `${XH}<w:styles ${NS}>${stylesXml}</w:styles>`);
    const notePos = { footnote: { 0: "sectEnd", 2: "beneathText" }[dop.fpc], endnote: { 0: "sectEnd" }[dop.epc] };
    const notePr = (k) => (noteParts[k] ? `<w:${k}Pr>${notePos[k] ? `<w:pos w:val="${notePos[k]}"/>` : ""}<w:${k} w:id="-1"/><w:${k} w:id="0"/></w:${k}Pr>` : "");
    zip.file("word/settings.xml", `${XH}<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:zoom w:percent="100"/><w:defaultTabStop w:val="${dop.dxaTab && dop.dxaTab < 10000 ? dop.dxaTab : 720}"/>${dop.facing ? "<w:evenAndOddHeaders/>" : ""}<w:characterSpacingControl w:val="doNotCompress"/>${notePr("footnote")}${notePr("endnote")}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
    zip.file("word/fontTable.xml", `${XH}<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${fonts.filter((f, k) => fonts.findIndex((g) => g.name === f.name) === k).map((f) => `<w:font w:name="${esc(f.name)}">${f.alt ? `<w:altName w:val="${esc(f.alt)}"/>` : ""}<w:charset w:val="${hex2(f.chs)}"/><w:family w:val="${["auto", "roman", "swiss", "modern", "script", "decorative", "auto", "auto"][f.ff]}"/><w:pitch w:val="${["default", "fixed", "variable", "default"][f.prq]}"/></w:font>`).join("")}</w:fonts>`);
    const exts = new Map();
    for (const m of media) { zip.file("word/" + m.file, m.img.bytes); exts.set(m.file.split(".").pop(), m.img.mime); }
    zip.file("word/_rels/document.xml.rels", relsXml(docPart));
    const info = summaryInfo(streamOf("\u0005SummaryInformation"));
    zip.file("docProps/core.xml", `${XH}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${info.title ? `<dc:title>${esc(clean(info.title))}</dc:title>` : ""}${info.subject ? `<dc:subject>${esc(clean(info.subject))}</dc:subject>` : ""}${info.author ? `<dc:creator>${esc(clean(info.author))}</dc:creator>` : ""}${info.keywords ? `<cp:keywords>${esc(clean(info.keywords))}</cp:keywords>` : ""}${info.lastAuthor ? `<cp:lastModifiedBy>${esc(clean(info.lastAuthor))}</cp:lastModifiedBy>` : ""}${info.created ? `<dcterms:created xsi:type="dcterms:W3CDTF">${info.created}</dcterms:created>` : ""}${info.modified ? `<dcterms:modified xsi:type="dcterms:W3CDTF">${info.modified}</dcterms:modified>` : ""}</cp:coreProperties>`);
    zip.file("_rels/.rels", `${XH}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
    zip.file("[Content_Types].xml", `${XH}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...exts].map(([e, m]) => `<Default Extension="${e}" ContentType="${m}"/>`).join("")}${ct.map(([p, t]) => `<Override PartName="${p}" ContentType="application/vnd.openxmlformats-officedocument.${t}"/>`).join("")}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);

    if (flags & 0x0004) warn("빠른 저장(fast save)된 문서입니다 — 조각 순서대로 읽었습니다.");
    if (cfb.FullPaths.some((p) => /^Root Entry\/ObjectPool\/[^/]+\//i.test(p))) warn("끼워 넣은 OLE 개체(차트·수식 등)는 미리보기 그림으로만 옮겼습니다.");
    if (/Macros\//i.test(cfb.FullPaths.join("\n"))) warn("매크로(VBA)는 옮기지 않았습니다.");
    const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
    return { bytes, warnings };
  }

  (G.FxConv || (G.FxConv = {})).doc2docx = doc2docx;
})();
