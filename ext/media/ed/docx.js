// docx — 워드처럼 쪽 위에서 바로 편집(@eigenpal/docx-editor, Apache-2.0, ProseMirror 기반).
// 글자·문단 서식, 스타일, 목록, 표, 그림, 도형, 머리말·꼬리말, 쪽 나누기, 찾아 바꾸기, 되돌리기, 확대/축소.
// 저장은 편집기의 save()(원래 OOXML 을 바탕으로 고친 부분만 반영) → 실패하면 원본 바이트를 돌려주지 않고 오류를 알린다.
(function () {
  const F = window.Fx;
  const css = (href) => new Promise((ok) => {
    if (document.querySelector(`link[data-fx="${href}"]`)) return ok();
    const l = document.createElement("link"); l.rel = "stylesheet"; l.href = href; l.dataset.fx = href; l.onload = ok; l.onerror = ok; document.head.append(l);
  });

  // ---------- 차트 ----------
  // 편집기(@eigenpal)는 차트를 몰라 저장 때 본문에서 지운다 → 열 때 차트를 그림(설명 descr="fxchart:번호")으로 바꿔 넣고,
  // 저장 때 그 그림 자리를 다시 진짜 차트(c:chart)로 되돌린다. 새 차트·데이터를 고친 차트는 차트 파트를 새로 쓴다.
  const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const relsOf = async (zip, part) => { const p = part.replace(/([^/]+)$/, "_rels/$1.rels"); const f = zip.file(p); return { path: p, xml: f ? await f.async("string") : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>` }; };
  const relTarget = (relsXml, id) => { const m = new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*>`).exec(relsXml); return m ? (/Target="([^"]+)"/.exec(m[0]) || [])[1] : null; };
  const addRel = (rels, type, target) => { let n = 1; while (rels.xml.includes(`Id="rIdFx${n}"`)) n++; const id = `rIdFx${n}`; rels.xml = rels.xml.replace("</Relationships>", `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`); return id; };
  const picGraphic = (rid, cx, cy) => `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="chart"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
  const chartGraphic = (rid) => `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${NS_REL}" r:id="${rid}"/></a:graphicData></a:graphic>`;
  const b64 = (dataUrl) => dataUrl.slice(dataUrl.indexOf(",") + 1);
  // 열 때: 차트 → 그림. charts: Map(key → { path, spec, descr, changed })
  async function chartsToPictures(bytes, charts) {
    await F.script("jszip.min.js"); await F.script("fxchart.js");
    const zip = await JSZip.loadAsync(bytes), part = "word/document.xml";
    let xml = await zip.file(part).async("string");
    if (!xml.includes("drawingml/2006/chart")) return bytes;
    const rels = await relsOf(zip, part); let n = 0;
    const out = [];
    for (const m of xml.matchAll(/<w:drawing>[\s\S]*?<\/w:drawing>/g)) {
      const d = m[0]; if (!d.includes("drawingml/2006/chart")) { out.push([m.index, d, d]); continue; }
      const rid = (/<c:chart\b[^>]*r:id="([^"]+)"/.exec(d) || [])[1], target = rid && relTarget(rels.xml, rid);
      const path = target && ("word/" + target).replace(/\/[^/]+\/\.\.\//g, "/");
      const f = path && zip.file(path); if (!f) { out.push([m.index, d, d]); continue; }
      try {
        const spec = FxChart.parse(await f.async("string"));
        const ext = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(d) || [0, 4572000, 2743200];
        const cx = +ext[1], cy = +ext[2], key = `fxchart:${++n}`;
        const png = await FxChart.toPng(spec, cx / 9525, cy / 9525);
        zip.file(`word/media/fxchart${n}.png`, b64(png), { base64: true });
        const pr = addRel(rels, NS_REL + "/image", `media/fxchart${n}.png`);
        const descr = (/<wp:docPr\b[^>]*\bdescr="([^"]*)"/.exec(d) || [])[1] || null;
        charts.set(key, { path, spec, descr, changed: false });
        let nd = d.replace(/<a:graphic\b[\s\S]*<\/a:graphic>/, picGraphic(pr, cx, cy));
        nd = nd.replace(/<wp:docPr\b([^>]*?)(\s*\/?>)/, (mm, a, end) => `<wp:docPr${a.replace(/\s*descr="[^"]*"/, "")} descr="${key}"${end}`);
        out.push([m.index, d, nd]);
      } catch (e) { F.L(`docx 차트 읽기 실패 ${path} ${e.message}`); out.push([m.index, d, d]); }
    }
    if (!n) return bytes;
    let res = "", last = 0; for (const [i, a, b] of out) { res += xml.slice(last, i) + b; last = i + a.length; } res += xml.slice(last);
    zip.file(part, res); zip.file(rels.path, rels.xml);
    let ct = await zip.file("[Content_Types].xml").async("string");
    if (!/Extension="png"/i.test(ct)) zip.file("[Content_Types].xml", ct.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>'));
    F.L(`docx 차트 ${n}개를 그림으로 바꿔 엶`);
    return await zip.generateAsync({ type: "uint8array" });
  }
  // 저장 때: 그림(descr=fxchart:…) → 차트
  async function picturesToCharts(zip, charts) {
    const part = "word/document.xml"; let xml = await zip.file(part).async("string");
    if (!xml.includes('descr="fxchart:')) return false;
    const rels = await relsOf(zip, part);
    let ct = await zip.file("[Content_Types].xml").async("string"), made = 0;
    const dropPics = new Set();
    xml = xml.replace(/<w:drawing>[\s\S]*?<\/w:drawing>/g, (d) => {
      const key = (/<wp:docPr\b[^>]*\bdescr="(fxchart:[^"]+)"/.exec(d) || [])[1], info = key && charts.get(key);
      if (!info) return d;
      const emb = (/r:embed="([^"]+)"/.exec(d) || [])[1]; if (emb) dropPics.add(emb);
      if (!info.path || info.changed) {
        if (!info.path) { let k = 1; while (zip.file(`word/charts/chart${k}.xml`)) k++; info.path = `word/charts/chart${k}.xml`; }
        zip.file(info.path, FxChart.toXml(info.spec)); info.changed = false;
        const pn = "/" + info.path;
        if (!ct.includes(`PartName="${pn}"`)) ct = ct.replace("</Types>", `<Override PartName="${pn}" ContentType="${FxChart.CONTENT_TYPE}"/></Types>`);
      }
      const target = info.path.replace(/^word\//, "");
      const found = new RegExp(`<Relationship\\b[^>]*Target="${target.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*>`).exec(rels.xml);
      const rid = found ? /Id="([^"]+)"/.exec(found[0])[1] : addRel(rels, FxChart.REL_TYPE, target);
      made++;
      return d.replace(/<a:graphic\b[\s\S]*<\/a:graphic>/, chartGraphic(rid))
        .replace(/<wp:cNvGraphicFramePr>[\s\S]*?<\/wp:cNvGraphicFramePr>/, "<wp:cNvGraphicFramePr/>")
        .replace(/(<wp:docPr\b[^>]*?)\s*descr="fxchart:[^"]*"/, (mm, a) => a + (info.descr ? ` descr="${info.descr}"` : ""));
    });
    // 대신 넣었던 차트 그림은 지운다
    for (const id of dropPics) {
      if (new RegExp(`r:(embed|link|id)="${id}"`).test(xml)) continue;
      const t = relTarget(rels.xml, id); if (t) zip.remove(("word/" + t).replace(/\/[^/]+\/\.\.\//g, "/"));
      rels.xml = rels.xml.replace(new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*/>`), "");
    }
    // 열 때 만든 차트 그림(media/fxchartN.png)은 쓰이지 않으면 관계·파일 모두 지운다
    for (const m of [...rels.xml.matchAll(/<Relationship\b[^>]*\bId="([^"]+)"[^>]*Target="(media\/fxchart\d+\.png)"[^>]*\/>/g)]) {
      if (new RegExp(`r:(embed|link|id)="${m[1]}"`).test(xml)) continue;
      rels.xml = rels.xml.replace(m[0], ""); zip.remove("word/" + m[2]);
    }
    zip.file(part, xml); zip.file(rels.path, rels.xml); zip.file("[Content_Types].xml", ct);
    return made > 0;
  }

  // 쪽 설정 반영: sectPr 의 pgSz·pgMar·cols 를 고친다(요소 차례는 ECMA-376 CT_SectPr 를 따른다)
  const SECT_ORDER = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];
  function putSectChild(sect, name, xml) {
    const re = new RegExp(`<w:${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</w:${name}>)`);
    if (re.test(sect)) return sect.replace(re, xml);
    const after = SECT_ORDER.slice(SECT_ORDER.indexOf(name) + 1);
    let at = -1;
    for (const n of after) { const m = new RegExp(`<w:${n}\\b`).exec(sect); if (m && (at < 0 || m.index < at)) at = m.index; }
    if (at < 0) at = sect.lastIndexOf("</w:sectPr>");
    if (at < 0) return sect.replace(/\/>$/, `>${xml}</w:sectPr>`);
    return sect.slice(0, at) + xml + sect.slice(at);
  }
  function applySect(sect, p) {
    if (/^<w:sectPr\b[^>]*\/>$/.test(sect)) sect = sect.replace(/\/>$/, "></w:sectPr>");
    const old = (n) => (new RegExp(`<w:${n}\\b[^>]*>`).exec(sect) || [""])[0];
    const keep = (tag, a) => (new RegExp(`\\bw:${a}="([^"]*)"`).exec(old(tag)) || [])[1];
    if (p.marginsOnly) {   // 눈금자로 위·아래 여백만 끌었을 때: 용지·단은 그대로 두고 pgMar 의 그 값만
      const m = old("pgMar"); if (!m) return sect;
      let t = m; for (const [k, a] of [["marginTop", "top"], ["marginBottom", "bottom"]]) if (p[k] != null) t = new RegExp(`\\bw:${a}="`).test(t) ? t.replace(new RegExp(`\\bw:${a}="[^"]*"`), `w:${a}="${p[k]}"`) : t.replace(/\/?>$/, ` w:${a}="${p[k]}"$&`);
      return sect.replace(m, t);
    }
    sect = putSectChild(sect, "pgSz", `<w:pgSz w:w="${p.pageWidth}" w:h="${p.pageHeight}"${p.orientation === "landscape" ? ' w:orient="landscape"' : ""}${keep("pgSz", "code") ? ` w:code="${keep("pgSz", "code")}"` : ""}/>`);
    sect = putSectChild(sect, "pgMar", `<w:pgMar w:top="${p.marginTop}" w:right="${p.marginRight}" w:bottom="${p.marginBottom}" w:left="${p.marginLeft}" w:header="${p.headerDistance}" w:footer="${p.footerDistance}" w:gutter="${p.gutter || 0}"/>`);
    sect = putSectChild(sect, "cols", p.columnCount > 1 ? `<w:cols w:num="${p.columnCount}" w:space="${p.columnSpace}"${p.separator ? ' w:sep="1"' : ""}/>` : `<w:cols w:space="${p.columnSpace || 720}"/>`);
    return sect;
  }
  function applySectEdit(xml, edit) {
    const all = [...xml.matchAll(/<w:sectPr\b[^>]*?(?:\/>|>[\s\S]*?<\/w:sectPr>)/g)];
    if (!all.length) return xml.replace("</w:body>", applySect("<w:sectPr></w:sectPr>", edit.props) + "</w:body>");
    const pick = edit.scope === "all" ? all : [all[all.length - 1]];
    let out = "", last = 0;
    for (const m of all) { out += xml.slice(last, m.index) + (pick.includes(m) && !/<w:sectPrChange/.test(m[0]) ? applySect(m[0], edit.props) : m[0]); last = m.index + m[0].length; }
    return out + xml.slice(last);
  }

  // 라이브러리 저장 결함 보정(호환성 검사기 test/ooxml-check.mjs 로 찾음)
  //  · w:rFonts 의 w:csTheme → 표준 이름 w:cstheme(소문자 t). Word XSD 에 없는 속성이라 "읽을 수 없는 내용" 원인
  //  · <w:r> 안에서 w:lastRenderedPageBreak 가 w:rPr 앞에 오던 것 → w:rPr 를 맨 앞으로
  //  · 머리말·꼬리말이 w14:paraId 등을 쓰면서 mc:Ignorable 을 빠뜨린 것 → 루트에 선언된 Word 확장 접두사를 Ignorable 로
  const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
  function fixRunsAndNs(xml) {
    let out = xml.replace(/(<w:rFonts\b[^>]*?)\bw:csTheme=/g, "$1w:cstheme=");
    out = out.replace(/(<w:r(?:\s[^>]*)?>)((?:<w:lastRenderedPageBreak\/>|<w:proofErr\b[^>]*\/>)+)(<w:rPr>[\s\S]*?<\/w:rPr>)/g, "$1$3$2");
    const root = /<(w:(?:document|hdr|ftr|footnotes|endnotes|comments))\b[^>]*>/.exec(out);
    if (root && !/\bmc:Ignorable=/.test(root[0])) {
      const ext = ["w14", "w15", "w16se", "w16cid", "w16", "w16cex", "w16sdtdh", "wp14"].filter((p) => new RegExp(`\\bxmlns:${p}=`).test(root[0]) && out.includes(`${p}:`));
      if (ext.length) {
        let tag = root[0].replace(/\s*\/?>$/, "");
        if (!/\bxmlns:mc=/.test(tag)) tag += ` xmlns:mc="${MC}"`;
        tag += ` mc:Ignorable="${ext.join(" ")}">`;
        out = out.replace(root[0], tag);
      }
    }
    return out;
  }

  // 각주·미주: 라이브러리는 footnotes.xml/endnotes.xml 만 쓰고 관계·콘텐츠 형식·구분선은 안 넣는다(원래 각주가 없던 문서에 새로 넣은 경우)
  //  · 본문 참조 run 에 위 첨자 서식이 없으면 넣는다(Word 의 각주 번호 모양)
  const NOTE_CT = { footnotes: "footnotes", endnotes: "endnotes" };
  async function fixNotes(zip) {
    let changed = false;
    const relsPath = "word/_rels/document.xml.rels";
    for (const k of Object.keys(NOTE_CT)) {
      const f = zip.file(`word/${k}.xml`); if (!f) continue;
      const one = k.slice(0, -1);       // footnote · endnote
      let xml = await f.async("string"), out = xml;
      if (!new RegExp(`<w:${one}\\b[^>]*w:type="separator"`).test(out)) {
        const sep = `<w:${one} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:${one}>` +
          `<w:${one} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:${one}>`;
        out = out.replace(new RegExp(`(<w:${k}\\b[^>]*>)`), `$1${sep}`);
      }
      if (out !== xml) { zip.file(`word/${k}.xml`, out); changed = true; }
      let rels = await zip.file(relsPath).async("string");
      if (!rels.includes(`/relationships/${k}"`)) {
        let n = 1; while (rels.includes(`Id="rIdFx${k}${n}"`)) n++;
        rels = rels.replace("</Relationships>", `<Relationship Id="rIdFx${k}${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${k}" Target="${k}.xml"/></Relationships>`);
        zip.file(relsPath, rels); changed = true;
      }
      let ct = await zip.file("[Content_Types].xml").async("string");
      if (!ct.includes(`PartName="/word/${k}.xml"`)) {
        ct = ct.replace("</Types>", `<Override PartName="/word/${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/></Types>`);
        zip.file("[Content_Types].xml", ct); changed = true;
      }
    }
    // 각주·미주 문단이 쓰는 스타일(FootnoteText·EndnoteText)이 styles.xml 에 없으면 Word 기본 모양으로 넣는다
    const sf = zip.file("word/styles.xml");
    if (sf) {
      let st = await sf.async("string"), add = "";
      for (const [k, name] of [["FootnoteText", "footnote text"], ["EndnoteText", "endnote text"]]) {
        const part = k === "FootnoteText" ? "word/footnotes.xml" : "word/endnotes.xml", f = zip.file(part);
        if (!f || st.includes(`w:styleId="${k}"`)) continue;
        if (!(await f.async("string")).includes(`w:val="${k}"`)) continue;
        add += `<w:style w:type="paragraph" w:styleId="${k}"><w:name w:val="${name}"/><w:basedOn w:val="${/w:styleId="a"\s*\/?>|w:default="1" w:styleId="a"/.test(st) ? "a" : "Normal"}"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:snapToGrid w:val="0"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>`;
      }
      if (add) {
        // basedOn 은 문서의 기본 문단 스타일 ID 로
        const def = /<w:style w:type="paragraph" w:default="1" w:styleId="([^"]+)"/.exec(st);
        if (def) add = add.replace(/<w:basedOn w:val="[^"]*"\/>/g, `<w:basedOn w:val="${def[1]}"/>`); else add = add.replace(/<w:basedOn w:val="[^"]*"\/>/g, "");
        zip.file("word/styles.xml", st.replace("</w:styles>", add + "</w:styles>")); changed = true;
      }
    }
    const d = zip.file("word/document.xml");
    if (d) {
      const xml = await d.async("string");
      const out = xml.replace(/<w:r>(<w:(?:footnote|endnote)Reference\b)/g, '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>$1');
      if (out !== xml) { zip.file("word/document.xml", out); changed = true; }
    }
    return changed;
  }

  // 저장 보정 — Word 가 "복구" 를 묻지 않게:
  //  · 새로 넣은 도형(wps:wsp)에 필수 요소 wps:bodyPr 를 채운다
  //  · 도형·그림의 wp:docPr id 가 겹치면 새 번호를 준다
  async function fixOoxml(bytes, charts) {
    await F.script("jszip.min.js");
    const zip = await JSZip.loadAsync(bytes);
    let chartsDone = charts && charts.size ? await picturesToCharts(zip, charts) : false;
    const parts = Object.keys(zip.files).filter((n) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n));
    const used = new Set(); let next = 1, changed = false;
    for (const name of parts) {
      let xml = await zip.file(name).async("string"), out = xml;
      if (name === "word/document.xml" && globalThis.__fxSectEdit) out = applySectEdit(out, globalThis.__fxSectEdit);
      out = fixRunsAndNs(out);
      out = out.replace(/<wps:wsp>([\s\S]*?)<\/wps:wsp>/g, (m, body) => body.includes("<wps:bodyPr") ? m : `<wps:wsp>${body}<wps:bodyPr/></wps:wsp>`);
      out = out.replace(/<wp:docPr\b([^>]*?)\bid="(\d+)"/g, (m, pre, id) => {
        if (!used.has(id)) { used.add(id); return m; }
        while (used.has(String(next))) next++;
        used.add(String(next)); return `<wp:docPr${pre}id="${next}"`;
      });
      if (out !== xml) { zip.file(name, out); changed = true; }
    }
    if (await fixNotes(zip)) changed = true;
    { // 목차: 라이브러리는 제목 링크 문단만 넣는다 → 그 묶음을 TOC 필드로 감싸 Word 에서 「필드 업데이트」가 되게
      const d = zip.file("word/document.xml"), xml = d && await d.async("string");
      if (xml && !/<w:instrText[^>]*>\s*TOC\b/.test(xml)) {
        const paras = [...xml.matchAll(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*?<\/w:p>/g)];
        const isToc = (m) => /<w:pStyle w:val="TOC[1-9]"\/>/.test(m[0]) && /w:anchor="_Toc\d+"/.test(m[0]);
        let i = paras.findIndex(isToc);
        if (i >= 0) {
          let j = i; while (j + 1 < paras.length && isToc(paras[j + 1])) j++;
          const first = paras[i], last = paras[j];
          const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-9" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>';
          const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
          const addBegin = (p) => /<\/w:pPr>/.test(p) ? p.replace(/<\/w:pPr>/, "</w:pPr>" + begin) : p.replace(/^(<w:p\b[^>]*>)/, "$1" + begin);
          const addEnd = (p) => p.replace(/<\/w:p>$/, end + "</w:p>");
          let out = xml.slice(0, first.index);
          if (i === j) out += addEnd(addBegin(first[0]));
          else out += addBegin(first[0]) + xml.slice(first.index + first[0].length, last.index) + addEnd(last[0]);
          out += xml.slice(last.index + last[0].length);
          zip.file("word/document.xml", out); changed = true;
        }
      }
    }
    return changed || chartsDone ? await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }) : bytes;
  }

  // ---------- 인쇄 · PDF 내보내기 ----------
  // 화면의 쪽(.layout-page)을 쪽마다 SVG(foreignObject) 로 옮겨 Fx.exportPdf 에 넘긴다. 글꼴(한글)은 Fx 가 넣는다.
  let cssText = null;
  async function pageCss() {
    if (cssText != null) return cssText;
    const parts = [];
    for (const l of document.querySelectorAll('link[rel="stylesheet"]')) { try { parts.push(await (await fetch(l.href)).text()); } catch {} }
    for (const st of document.querySelectorAll("style")) parts.push(st.textContent || "");
    // @font-face 의 바깥 주소는 SVG 그림 안에서 못 읽는다 → 지운다(한글 글꼴은 Fx.exportPdf 가 넣는다)
    cssText = parts.join("\n").replace(/@font-face\s*{[^}]*}/g, "").replace(/@import[^;]*;/g, "");
    return cssText;
  }
  const toDataUrl = (src) => fetch(src).then((r) => r.blob()).then((b) => new Promise((ok) => { const fr = new FileReader(); fr.onload = () => ok(fr.result); fr.onerror = () => ok(src); fr.readAsDataURL(b); })).catch(() => src);
  async function pageSvg(page, wpx, hpx) {
    const css = await pageCss();
    const W = page.offsetWidth, H = page.offsetHeight;
    const c = page.cloneNode(true);
    c.querySelectorAll('[class*="resize-handle"],[class*="edge-handle"],.fxd-rot,.fxd-rotstem,.fxsp-layer').forEach((e) => e.remove());
    c.style.margin = "0"; c.style.boxShadow = "none"; c.style.filter = "none"; c.style.transform = "none"; c.style.position = "relative"; c.style.left = c.style.top = "0";
    for (const e of [c, ...c.querySelectorAll("[style]")]) {
      const f = e.style.fontFamily; if (f && !f.includes("__fx")) e.style.fontFamily = f + (SERIF.test(f) ? ', "__fxserif"' : "") + ', "__fxsans"';
    }
    if (!c.style.fontFamily) c.style.fontFamily = '"Malgun Gothic", "맑은 고딕", "__fxsans", sans-serif';
    for (const img of c.querySelectorAll("img")) if (img.src && !img.src.startsWith("data:")) img.setAttribute("src", await toDataUrl(img.src));
    // 조상 클래스(편집기 CSS 가 조상 선택자를 쓴다)를 그대로 감싼다
    let wrap = c;
    for (let e = page.parentElement; e && e !== document.documentElement; e = e.parentElement) {
      const d = document.createElement(e === document.body ? "div" : e.tagName.toLowerCase() === "body" ? "div" : "div");
      // 어두운 화면 표시(dark·fx-dark…)는 빼서 PDF·인쇄는 늘 흰 종이로
      if (e.className && typeof e.className === "string") d.className = e.className.split(/\s+/).filter((k) => k && k !== "dark" && !/^fx-(vs)?dark/.test(k)).join(" ");
      d.setAttribute("style", "margin:0;padding:0;transform:none;width:" + W + "px;height:" + H + "px;overflow:hidden;position:relative;background:#fff");
      d.append(wrap); wrap = d;
    }
    const html = new XMLSerializer().serializeToString(wrap);
    const esc = css.replace(/]]>/g, "]] >");
    // 그림 밝기·대비 필터(url(#fxlum_…))는 SVG 그림 안에 같이 넣어야 그려진다
    const ids = new Set(); for (const e of c.querySelectorAll('[style*="fxlum_"]')) for (const m of e.getAttribute("style").matchAll(/url\(["']?#(fxlum_[\w]+)/g)) ids.add(m[1]);
    const defs = [...ids].map((id) => { const f = document.getElementById(id); return f ? new XMLSerializer().serializeToString(f) : ""; }).join("");
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${wpx}" height="${hpx}" viewBox="0 0 ${W} ${H}"><style><![CDATA[${esc}]]></style>${defs ? `<defs>${defs}</defs>` : ""}<foreignObject x="0" y="0" width="${W}" height="${H}">${html}</foreignObject></svg>`;
  }
  // 한글 글꼴(확장에 든 Noto CJK)을 SVG 안에 넣는다 — app.js 의 svgToCanvas 와 같은 방식
  // 한글 글꼴(확장에 든 Noto CJK, OFL)을 SVG 안에 한 번만 넣고, 쪽 안 글꼴 이름 뒤에 대체 글꼴로 붙인다.
  // PC 에 문서 글꼴이 있으면 그 글꼴로, 없으면 이 대체 글꼴로 그려진다.
  const fontData = {};
  async function fontFace(k) {
    if (fontData[k] != null) return fontData[k];
    try {
      const enc = async (f) => { const b = new Uint8Array(await (await fetch(F.media + "/fonts/" + f)).arrayBuffer()); let s = ""; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000)); return btoa(s); };
      const [r, b] = await Promise.all([enc(`fx${k}-regular.woff2`), enc(`fx${k}-bold.woff2`)]);
      fontData[k] = `@font-face{font-family:"__fx${k}";font-weight:400;src:url(data:font/woff2;base64,${r})}@font-face{font-family:"__fx${k}";font-weight:700;src:url(data:font/woff2;base64,${b})}`;
    } catch (e) { F.L("PDF 글꼴 못 읽음 " + e.message); fontData[k] = ""; }
    return fontData[k];
  }
  const SERIF = /바탕|명조|궁서|Batang|Myeongjo|Gungsuh|Serif|Times|Georgia|Cambria/i;
  // SVG(foreignObject) → 캔버스. blob: 주소로 그리면 크롬이 캔버스를 '오염'으로 보아 내보내지 못하므로 data: 주소로 그린다
  async function svgCanvas(svg, wpx, hpx) {
    if (/[가-힣]/.test(svg)) {
      let fc = await fontFace("sans"); if (SERIF.test(svg)) fc += await fontFace("serif");
      svg = svg.replace("<style><![CDATA[", `<style><![CDATA[${fc}\n`);
    }
    const img = new Image();
    await new Promise((ok, no) => { img.onload = ok; img.onerror = () => no(new Error("쪽 그림을 만들지 못했습니다")); img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg); });
    try { await img.decode(); } catch {}
    await new Promise((r) => setTimeout(r, 60));   // SVG 안 글꼴 풀기
    const c = document.createElement("canvas"); c.width = wpx; c.height = hpx;
    const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, wpx, hpx); g.drawImage(img, 0, 0, wpx, hpx);
    return c;
  }
  async function exportPdf(host, name) {
    const pages = [...host.querySelectorAll(".layout-page")];
    if (!pages.length) { F.status("내보낼 쪽이 없습니다"); return null; }
    const list = pages.map((pg) => ({ w: pg.offsetWidth * 0.75, h: pg.offsetHeight * 0.75, draw: async ({ wpx, hpx }) => svgCanvas(await pageSvg(pg, wpx, hpx), wpx, hpx) }));
    if (typeof F.exportPdf !== "function") { F.status("이 버전에서는 PDF 내보내기를 쓸 수 없습니다"); return null; }
    return await F.exportPdf(list, { name: String(name || "문서").replace(/\.docx$/i, ""), dpi: 150 });
  }

  // ---- 한장 뷰어(보기 전용): 라이브러리 읽기 전용(도구 줄·눈금자 없음) + 위 줄에 확대·PDF ----
  function docxViewer(host, handle, name, bytes) {
    window.__fxDocx = handle;   // 시험·진단용
    let z = 1;
    const zoom = (k) => { z = k === "fit" ? 1 : Math.min(3, Math.max(0.5, Math.round(z * k * 100) / 100)); const pages = host.querySelector(".paged-editor__pages") || host.querySelector(".layout-page")?.parentElement; if (pages) { pages.style.zoom = z === 1 ? "" : z; } lab.textContent = Math.round(z * 100) + "%"; };
    F.button("−", () => zoom(1 / 1.2), "축소");
    const lab = F.el("span", "px-zoom", "100%"); F.bar.append(lab);
    F.button("+", () => zoom(1.2), "확대");
    F.button("100%", () => zoom("fit"), "원래 크기");
    const pdf = () => exportPdf(host, name);
    F.button("PDF · 인쇄", pdf, "쪽 모양 그대로 PDF 로 내보내기(그 PDF 를 열어 인쇄)");
    F.status("보기 전용");
    const onKey = (e) => { if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && (e.key === "p" || e.key === "P")) { e.preventDefault(); e.stopPropagation(); pdf(); } };
    window.addEventListener("keydown", onKey, true);
    // 읽기 전용이어도 붙여넣기·끌어 놓기가 들어오지 않게 한 번 더 막는다
    const stop = (e) => { e.preventDefault(); e.stopPropagation(); };
    for (const t of ["paste", "drop", "cut"]) host.addEventListener(t, stop, true);
    // 라이브러리 우클릭 메뉴는 읽기 전용이어도 잘라내기·붙여넣기·삭제를 보여 준다 → 복사·모두 선택만 남긴다
    const trimMenu = () => { for (const m of document.querySelectorAll('.docx-text-context-menu, .ep-root [role="menu"]')) for (const it of m.querySelectorAll('[role="menuitem"], .docx-text-context-menu-item, hr, [role="separator"]')) { const k = (it.textContent || "").trim(); if (!/^(복사|모두 선택|Copy|Select all)/i.test(k)) it.style.display = "none"; } };
    const onCtx = () => { setTimeout(trimMenu, 0); setTimeout(trimMenu, 60); setTimeout(trimMenu, 200); };
    host.addEventListener("contextmenu", onCtx);
    window.__fxCleanup = () => { window.removeEventListener("keydown", onKey, true); for (const t of ["paste", "drop", "cut"]) host.removeEventListener(t, stop, true); try { handle.destroy(); } catch {} };
    F.L(`docx 보기 전용 열림 ${name}`);
    return { getBytes: async () => bytes };
  }
  window.FxEd.docx = async ({ bytes, name, viewOnly }) => {
    await Promise.all([css(F.media + "/lib/docx-editor.css"), css(F.media + "/ed/docx.css"), css(F.media + "/lib/temml/Temml-Local.css")]);
    await F.script("docx-editor.js");
    document.body.classList.add("fx-docx");
    F.view.innerHTML = "";
    const host = F.el("div", "docxhost"); F.view.append(host);
    // 편집기 자체 도구 줄을 쓴다. 한장 뷰어(보기 전용)는 라이브러리 도구 줄이 숨으므로 우리 위 줄(PDF·확대)을 쓴다
    F.bar.closest("#top").style.display = viewOnly ? "" : "none";
    let ready = false, changes = 0, spell = null;
    globalThis.__fxSectEdit = null; globalThis.__fxFullSave = false; globalThis.__fxNotes = null;
    // 머리말·꼬리말만 고쳐도 고침 표시 + 전체 저장(본문 onChange 는 안 온다)
    globalThis.__fxLog = (m) => F.L(m);
    globalThis.__fxNoToc = () => F.status("목차에 넣을 제목이 없습니다 — 제목 1~9 스타일(개요 수준)을 쓴 문단이 있어야 합니다");
    globalThis.__fxHfChanged = () => { if (!ready) return; changes++; globalThis.__fxFullSave = true; F.dirty(); };
    const charts = new Map();
    const opened = await chartsToPictures(bytes, charts).catch((e) => { F.L(`docx 차트 처리 실패 ${e.message}`); return bytes; });
    F.L("docx 편집기 만드는 중");
    const handle = await window.FraxDocx.create(host, opened, {
      onChange: () => { spell && spell.changed(); if (!ready) return; changes++; F.dirty(); },

      onSave: () => F.vscode.postMessage({ type: "save" }),   // 편집기 메뉴·Ctrl+S → VS Code 저장
      onError: (e) => F.L(`docx 편집기 오류 ${e && (e.stack || e.message) || e}`),
      readOnly: !!viewOnly,
      colorMode: F.theme && F.theme.dark ? "dark" : "light",
    });
    // 어두운 화면: 라이브러리 colorMode(dark → .ep-root.dark: 화면 색 어둡게 + 쪽 반전). 종이 밝게는 docx.css 가 쪽 반전만 끈다.
    // VS Code 테마가 바뀌면(fx-theme) 바로 따라간다
    const onTheme = (e) => { const d = e && e.detail ? e.detail.dark : F.theme && F.theme.dark; try { handle.setColorMode && handle.setColorMode(d ? "dark" : "light"); } catch (er) { F.L("docx 테마 바꾸기 실패 " + er.message); } };
    window.addEventListener("fx-theme", onTheme);
    if (viewOnly) { const r = docxViewer(host, handle, name, bytes); const c0 = window.__fxCleanup; window.__fxCleanup = () => { window.removeEventListener("fx-theme", onTheme); c0 && c0(); }; return r; }
    // 맞춤법 검사(영어 사전 + 한국어 흔한 오류 목록, 웹 워커) — 빨간 물결 밑줄, 우클릭으로 고치기
    try { spell = window.FraxDocx.startSpell({ getView: () => handle.view, host, media: F.media, log: F.L }); globalThis.__fxSpell = spell; } catch (e) { F.L("맞춤법 검사 시작 실패 " + e.message); }
    // 처음 그리면서 부르는 onChange 는 고친 것이 아니다
    setTimeout(() => { ready = true; }, 1200);
    // 세로 눈금자: 공용(lib/fxruler.js — 한글 편집기와 같은 모양). 라이브러리 것은 첫 쪽에만 붙어 굴리면 같이 올라가서 숨긴다(docx.css)
    let vruler = null;
    const pageEls = () => [...host.querySelectorAll(".layout-page")];
    const caretPage = (pages) => {   // 커서(선택 머리)가 든 쪽: 쪽마다 첫 글자의 문서 위치로 찾는다
      const v = handle.view; if (!v) return -1; const head = v.state.selection.head; let at = -1;
      pages.forEach((pg, i) => { const r = pg.querySelector("[data-pm-start]"); if (r && +r.dataset.pmStart <= head) at = i; });
      return at;
    };
    if (window.FxRuler) vruler = FxRuler.vertical({
      pages: pageEls,
      k: (i, el) => el.getBoundingClientRect().width / (el.offsetWidth || 1),
      margins: (i, el) => { const c = el.querySelector(".layout-page-content"); if (!c) return { top: 0, bottom: 0 }; const a = el.getBoundingClientRect(), b = c.getBoundingClientRect(); return { top: b.top - a.top, bottom: a.bottom - b.bottom }; },
      current: () => caretPage(pageEls()),
      top: () => { const hr = host.querySelector(".docx-horizontal-ruler"), sc = host.querySelector(".docx-editor__scroll-container"); return Math.max(sc ? sc.getBoundingClientRect().top : 0, hr && hr.offsetParent ? hr.getBoundingClientRect().bottom + 1 : 0); },   // 가로 눈금자 바로 아래부터
      onMargin: (which, i, dpx) => {
        const v = globalThis.__fxSetPageMargin && globalThis.__fxSetPageMargin(which, dpx); if (v == null) return;
        changes++; F.dirty(); F.status(`${which === "top" ? "위쪽" : "아래쪽"} 여백 ${(v / 567).toFixed(2)}cm`);
        setTimeout(() => vruler && vruler.sync(), 250); setTimeout(() => vruler && vruler.sync(), 900);
      },
      onDblClick: () => globalThis.__fxOpenPageSetup && globalThis.__fxOpenPageSetup(),
    });
    // 가로 눈금자를 두 번 누르면 쪽 설정(여백) 창 — 들여쓰기 표시 위는 빼고
    const rulerDbl = (e) => { const r = e.target.closest && e.target.closest(".docx-horizontal-ruler"); if (!r || e.target.closest(".docx-ruler-indent, .docx-ruler-marker")) return; e.preventDefault(); globalThis.__fxOpenPageSetup && globalThis.__fxOpenPageSetup(); };
    host.addEventListener("dblclick", rulerDbl, true);
    const vrSel = () => vruler && vruler.sync(); document.addEventListener("selectionchange", vrSel); host.addEventListener("keyup", vrSel); host.addEventListener("mouseup", vrSel);
    window.__fxCleanup = () => { try { vruler && vruler.destroy(); document.removeEventListener("selectionchange", vrSel); } catch {} try { spell && spell.destroy(); globalThis.__fxSpell = null; } catch {} try { globalThis.__fxPainter && globalThis.__fxPainter.stop(); globalThis.__fxPainter = null; handle.destroy(); } catch {} document.body.classList.remove("fx-docx"); F.bar.closest("#top").style.display = ""; };
    window.__fxDocx = handle;   // 시험·진단용
    // 차트 넣기(도구 줄 「차트」) · 두 번 눌러 데이터 고치기
    let newNo = 0;
    const view = () => handle.view;
    const insertChart = async () => {
      await F.script("fxchart.js");
      // 표 안에서 누르면 그 표(칸 범위를 골랐으면 그 범위) 값을 미리 채우고, 차트는 표 바로 뒤에 넣는다
      const tb = view() && window.FraxDocx.tableAt && window.FraxDocx.tableAt(view().state);
      const fromTbl = tb && tb.rows.length >= 2 && Math.max(...tb.rows.map((r) => r.length)) >= 2;
      const spec = await FxChart.editDialog(fromTbl ? FxChart.fromTable(tb.rows) : null, { title: "차트 넣기" }); if (!spec) return;
      const key = `fxchart:new-${++newNo}`, w = 480, h = 288;
      charts.set(key, { path: null, spec, descr: null, changed: true });
      const v = view(), src = await FxChart.toPng(spec, w, h), sc = v.state.schema;
      const img = sc.nodes.image.create({ src, width: w, height: h, alt: key });
      const tb2 = tb && window.FraxDocx.tableAt(v.state);   // 창이 떠 있는 동안 문서가 바뀌었을 수 있어 다시 찾는다
      if (tb2) {
        let tr = v.state.tr.insert(tb2.end, sc.nodes.paragraph.create(null, img));
        tr = tr.setSelection(v.state.selection.constructor.near(tr.doc.resolve(tb2.end + 1)));
        v.dispatch(tr.scrollIntoView());
      } else v.dispatch(v.state.tr.replaceSelectionWith(img).scrollIntoView());
      v.focus();
    };
    const editChartAt = async (pos) => {
      const v = view(), node = v.state.doc.nodeAt(pos);
      const info = node && node.attrs.alt && charts.get(node.attrs.alt); if (!info) return false;
      const spec = await FxChart.editDialog(info.spec, { title: "차트 데이터 고치기" }); if (!spec) return true;
      info.spec = spec; info.changed = true;
      const src = await FxChart.toPng(spec, node.attrs.width || 480, node.attrs.height || 288);
      const v2 = view(), n2 = v2.state.doc.nodeAt(pos);
      if (n2) v2.dispatch(v2.state.tr.setNodeMarkup(pos, undefined, { ...n2.attrs, src }));
      return true;
    };
    // ---- 「AI로 만들기…」(공용 lib/fxai.js): 우클릭 메뉴 맨 아래 + Ctrl+Shift+A ----
    const ai = window.FraxDocx.aiAdapter(() => handle.view);
    const openAi = () => { if (window.FxAI) window.FxAI.open(ai); else F.status("AI 기능을 읽지 못했습니다"); };
    const addAiItem = () => {
      if (!window.FxAI) return;
      for (const m of document.querySelectorAll('.docx-text-context-menu, .ep-root [role="menu"]')) {
        if (m.querySelector(".fxai-item") || !m.getBoundingClientRect().width) continue;
        const sep = document.createElement("div"); sep.className = "fxai-sep";
        const b = document.createElement("button"); b.type = "button"; b.setAttribute("role", "menuitem");
        b.className = "docx-text-context-menu-item fxai-item"; b.textContent = window.FxAI.menuLabel;
        b.onmousedown = (e) => { e.preventDefault(); e.stopPropagation(); };
        b.onclick = (e) => { e.preventDefault(); e.stopPropagation(); document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true })); m.style.display = "none"; setTimeout(openAi, 0); };
        m.append(sep, b);
      }
    };
    const onCtxAi = (e) => { if (e.defaultPrevented && !host.contains(e.target)) return; setTimeout(addAiItem, 0); setTimeout(addAiItem, 60); setTimeout(addAiItem, 200); };
    host.addEventListener("contextmenu", onCtxAi);
    // Ctrl+Shift+A · 명령 팔레트는 확장 → {type:"aiOpen"} → app.js 가 FxAI.open(Fx.aiAdapter()) (웹뷰 안에서 따로 붙이지 않음: 두 번 열림 방지)
    if (window.Fx) window.Fx.aiAdapter = () => ai;
    // 각주·미주 번호를 두 번 누르면 그 내용을 고친다(커서가 번호 옆에 가 있을 때)
    const onDblNote = () => setTimeout(() => { const v = handle.view, T = window.FraxDocx.tools; if (!v) return;
      const n = v.state.selection.node;
      if (n && n.type.name === "shape") { globalThis.__fxShapeAddText(v); return; }   // 도형 두 번 누르기 = 글 넣기
      if (T.noteAt(v)) T.editNote(v); }, 60);
    host.addEventListener("dblclick", onDblNote);
    // 각주(쪽 아래 각주 칸)·미주(문서 끝 미주 칸)를 누르면 그 자리에서 바로 고친다
    const notesEd = window.FraxDocx.tools.notesInline(host, () => handle.view, F.L);
    globalThis.__fxNotesInline = notesEd;
    // 목차: 넣은 직후·「목차 업데이트」·F9 → 쪽 배치대로 쪽 번호
    globalThis.__fxLayPending = () => !!globalThis.__fxLayP;
    globalThis.__fxTocInserted = () => handle.view && window.FraxDocx.tools.updateToc(handle.view, host, { quiet: true });
    const onF9 = (e) => { if (e.key === "F9" && !e.ctrlKey && !e.altKey) { e.preventDefault(); handle.view && window.FraxDocx.tools.updateToc(handle.view, host); } };
    window.addEventListener("keydown", onF9, true);
    const pdf = () => exportPdf(host, name);
    // Ctrl+P = PDF로 내보내기·인쇄(웹뷰는 인쇄 창을 못 띄운다)
    const onKey = (e) => { if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && (e.key === "p" || e.key === "P")) { e.preventDefault(); e.stopPropagation(); pdf(); } };
    window.addEventListener("keydown", onKey, true);
    globalThis.__fxDocxActions = { insertChart, exportPdf: pdf };

    // ---- 자유 회전 손잡이: 도형·그림을 고르면 위쪽에 둥근 손잡이, 끌면 돌아간다(Shift: 15° 단위) ----
    const rot = F.el("div", "fxd-rot"); rot.title = "끌어서 회전 (Shift: 15°씩)"; document.body.append(rot);
    const stem = F.el("div", "fxd-rotstem"); document.body.append(stem);
    const angleOf = (tf) => { const m = /rotate\(([-\d.]+)deg\)/.exec(tf || ""); return m ? parseFloat(m[1]) : 0; };
    const flipsOf = (tf) => (/scaleX\(-1\)/.test(tf || "") ? " scaleX(-1)" : "") + (/scaleY\(-1\)/.test(tf || "") ? " scaleY(-1)" : "");
    const picked = () => {
      const v = view(); if (!v) return null;
      const sel = v.state.selection, node = sel.node;
      if (!node || !(node.type.name === "shape" || node.type.name === "image")) return null;
      // 회전한 도형은 감싼 span 에도 같은 data-pm-start 가 있다 → 실제 그림(img)을 쓴다
      const at = host.querySelector(`[data-pm-start="${sel.from}"]`); if (!at || !at.isConnected) return null;
      const elx = at.tagName === "IMG" ? at : at.querySelector("img") || at;
      return { v, pos: sel.from, node, elx };
    };
    let drag = null;
    const place = () => {
      const p = drag || picked();
      if (!p) { rot.style.display = stem.style.display = "none"; return; }
      // 손잡이는 선택 상자(도형을 감싼 상자) 바깥 22px — 편집기 자체 크기 손잡이와 겹치지 않게
      const r = p.elx.getBoundingClientRect(), cx = r.left + r.width / 2, cy = r.top + r.height / 2;
      const a = (drag ? drag.a : angleOf(p.node.attrs.transform)) * Math.PI / 180, sx = Math.sin(a), sy = Math.cos(a);
      const edge = Math.min(Math.abs(sx) > 1e-6 ? r.width / 2 / Math.abs(sx) : Infinity, Math.abs(sy) > 1e-6 ? r.height / 2 / Math.abs(sy) : Infinity) + 6, d = edge + 20;
      const hx = cx + sx * d, hy = cy - sy * d;
      Object.assign(rot.style, { display: "block", left: hx - 6 + "px", top: hy - 6 + "px" });
      Object.assign(stem.style, { display: "block", left: cx + sx * edge + "px", top: cy - sy * edge + "px", height: "20px", transform: `rotate(${a * 180 / Math.PI + 180}deg)` });
      if (p === drag) { drag.cx = cx; drag.cy = cy; }
    };
    const tick = setInterval(place, 120);
    host.addEventListener("scroll", place, true);
    rot.addEventListener("pointerdown", (e) => {
      const p = picked(); if (!p) return;
      e.preventDefault(); e.stopPropagation(); rot.setPointerCapture(e.pointerId);
      const r = p.elx.getBoundingClientRect();
      drag = { ...p, a: angleOf(p.node.attrs.transform), flips: flipsOf(p.node.attrs.transform), cx: r.left + r.width / 2, cy: r.top + r.height / 2, keep: p.elx.style.transform };
      document.body.classList.add("fxd-rotating");
    });
    rot.addEventListener("pointermove", (e) => {
      if (!drag) return;
      let a = Math.atan2(e.clientX - drag.cx, drag.cy - e.clientY) * 180 / Math.PI;
      if (e.shiftKey) a = Math.round(a / 15) * 15;
      drag.a = ((Math.round(a) % 360) + 360) % 360;
      drag.elx.style.transform = `rotate(${drag.a}deg)${drag.flips}`;   // 끄는 동안 미리 보기
      rot.title = drag.a + "°"; place();
    });
    const endDrag = () => {
      if (!drag) return;
      const { v, pos, a, flips } = drag; drag = null; document.body.classList.remove("fxd-rotating"); rot.title = "끌어서 회전 (Shift: 15°씩)";
      const n = v.state.doc.nodeAt(pos); if (!n) return;
      const tf = ((a ? `rotate(${a}deg)` : "") + flips).trim() || null;
      const tr = v.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, transform: tf });
      try { tr.setSelection(v.state.selection.constructor.create(tr.doc, pos)); } catch {}
      v.dispatch(tr); v.focus();
    };
    rot.addEventListener("pointerup", endDrag); rot.addEventListener("pointercancel", endDrag);
    const cleanup0 = window.__fxCleanup;
    window.__fxCleanup = () => { window.removeEventListener("fx-theme", onTheme); try { notesEd.stop(); window.removeEventListener("keydown", onF9, true); } catch {} clearInterval(tick); rot.remove(); stem.remove(); window.removeEventListener("keydown", onKey, true); cleanup0 && cleanup0(); };
    host.addEventListener("dblclick", (e) => {
      const mr = e.target.closest && e.target.closest(".fx-mathrun");
      if (mr && globalThis.__fxMath) { const pos = +mr.dataset.pmStart; if (!isNaN(pos)) { e.preventDefault(); e.stopPropagation(); globalThis.__fxMath.edit(view(), pos); return; } }
      const run = e.target.closest && e.target.closest(".layout-run-image, [data-pm-start]");
      const img = e.target.tagName === "IMG" ? e.target : run && run.querySelector("img");
      if (!img || !String(img.alt || "").startsWith("fxchart:")) return;
      const at = run || img.closest("[data-pm-start]"); const pos = at ? +at.dataset.pmStart : NaN;
      let p = pos;
      if (isNaN(p)) view().state.doc.descendants((n, q) => { if (n.attrs && n.attrs.alt === img.alt) p = q; });
      if (!isNaN(p)) { e.preventDefault(); e.stopPropagation(); editChartAt(p); }
    }, true);
    F.L(`docx 편집기 열림 ${name}`);
    return {
      getBytes: async () => {
        if (!changes) return bytes;   // 안 고쳤으면 원본 그대로
        const buf = await handle.save();
        if (!buf) throw new Error("docx 를 만들지 못했습니다");
        return await fixOoxml(new Uint8Array(buf), charts);
      },
    };
  };
})();
