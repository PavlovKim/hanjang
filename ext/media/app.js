// 한장 에디터 — docx·pptx·ppt·hwp·hwpx·xlsx·xls·csv·zip·md (pdf·html 은 따로)
// 형식별 편집기는 media/ed/<종류>.js 가 window.FxEd[종류] = async (ctx) => ({ getBytes }) 로 등록한다(docx · pptx · hwp · sheet).
// 공용 도구는 window.Fx 에 있다.
// 확장 → {type:'load', ext, name, src, bytes, media} — 파일은 src(웹뷰 주소)로 직접 읽고, 안 되면 bytes  /  확장 ← ready · dirty · bytes · error
(function () {
  const vscode = acquireVsCodeApi();
  const L = (msg) => { try { vscode.postMessage({ type: "log", msg }); } catch {} };
  window.addEventListener("error", (e) => L(`window.error ${e.message} @${e.filename}:${e.lineno}`));
  window.addEventListener("unhandledrejection", (e) => L(`unhandled ${e.reason && (e.reason.stack || e.reason.message) || e.reason}`));
  document.addEventListener("securitypolicyviolation", (e) => L(`CSP 막힘 ${e.violatedDirective} ${e.blockedURI}`));
  L("app 시작");
  const $ = (s) => document.querySelector(s);
  const view = $("#view"), bar = $("#tools"), statusEl = $("#status"), banner = $("#banner");
  let S = null;              // 지금 문서 상태
  window.__fraxgenState = () => S;   // 시험·진단용
  let MEDIA = "";

  const status = (t) => { statusEl.textContent = t || ""; };
  let VIEWONLY = false;   // 한장 뷰어: 보기 전용(고치기·저장 없음)
  const dirty = () => { if (!VIEWONLY) vscode.postMessage({ type: "dirty" }); };
  const fail = (e) => { console.error(e); view.innerHTML = ""; const d = el("div", "msg error"); d.textContent = "열지 못했습니다: " + (e && e.message || e); view.append(d); };
  function el(tag, cls, text) { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
  function button(label, fn, title) { const b = el("button", null, label); if (title) b.title = title; b.onclick = fn; bar.append(b); return b; }
  function showBanner(t) { banner.textContent = t; banner.hidden = !t; }

  // ---------- 밝게·어둡게 ----------
  // 확장이 {dark, vsDark, paper} 를 load·theme 메시지로 준다. body.fx-dark = 도구 줄·메뉴·대화 상자 어둡게,
  // body.fx-vsdark = VS Code 테마 색을 그대로 빌려 씀, body.fx-dark-paper = 종이도 어둡게(.fx-paper 에 반전 필터, 그림은 원래 색).
  // 편집기는 Fx.theme 으로 읽고, 바뀌면 window 의 "fx-theme" 이벤트를 받는다(캔버스 다시 그리기 등).
  let THEME = { dark: false, vsDark: false, paper: true };
  const top = $("#top"), paperBtn = el("button", "fx-paperbtn");
  const paperToggle = () => { THEME = { ...THEME, paper: !THEME.paper }; applyTheme(THEME); vscode.postMessage({ type: "darkPaper", on: THEME.paper }); };
  paperBtn.onclick = paperToggle;
  if (top) top.insertBefore(paperBtn, statusEl);
  function applyTheme(t) {
    THEME = { ...THEME, ...(t || {}) };
    const dark = !!THEME.dark, paper = dark && THEME.paper !== false, b = document.body.classList;
    b.toggle("fx-dark", dark); b.toggle("fx-vsdark", dark && !!THEME.vsDark); b.toggle("fx-dark-paper", paper);
    document.documentElement.style.colorScheme = dark ? "dark" : "light";
    paperBtn.hidden = !dark; paperBtn.dataset.paper = paper ? "1" : "0"; paperBtn.textContent = paper ? "☀ 화이트 테마" : "☾ 다크 테마";
    paperBtn.title = paper ? "화이트 테마 — 문서를 흰 바탕으로 봅니다(저장·인쇄는 늘 흰 바탕)" : "다크 테마 — 문서도 어둡게 봅니다(그림은 원래 색, 저장·인쇄는 늘 흰 바탕)";
    window.dispatchEvent(new CustomEvent("fx-theme", { detail: { dark, paper } }));
  }
  applyTheme(THEME);

  const loaded = {};
  function script(src) {
    return loaded[src] || (loaded[src] = new Promise((ok, no) => {
      const s = document.createElement("script"); s.src = MEDIA + "/lib/" + src; s.onload = ok; s.onerror = () => no(new Error(src + " 못 읽음")); document.head.append(s);
    }));
  }

  // ---------- 찾아 바꾸기 (docx·pptx·hwp·hwpx) ----------
  function findReplaceBar(run) {
    const f = el("input"); f.placeholder = "찾을 글자"; f.size = 14;
    const r = el("input"); r.placeholder = "바꿀 글자"; r.size = 14;
    const go = el("button", null, "모두 바꾸기");
    go.onclick = async () => {
      if (!f.value) return;
      go.disabled = true;
      try { const n = await run(f.value, r.value); status(n ? `${n}곳 바꿈 — Ctrl+S 로 저장` : "찾지 못함 (글자 서식이 중간에 바뀌는 곳은 못 찾을 수 있음)"); if (n) dirty(); }
      catch (e) { status("바꾸기 실패: " + e.message); }
      go.disabled = false;
    };
    r.addEventListener("keydown", (e) => { if (e.key === "Enter") go.click(); });
    bar.append(f, r, go);
  }
  // docx·pptx·hwp·hwpx·xlsx·xls·csv 는 편집기 모듈(media/ed/*.js)이 연다

  function toU8(b) {
    if (b instanceof Uint8Array) return b;
    if (b instanceof ArrayBuffer) return new Uint8Array(b);
    if (ArrayBuffer.isView(b)) return new Uint8Array(b.buffer, b.byteOffset, b.byteLength);
    return Uint8Array.from(Array.isArray(b) ? b : Object.values(b || {}));
  }

  // ---------- 마크다운 — 미리보기 모양 그대로 고친다(Milkdown). 앞머리(--- yaml ---)·줄바꿈 방식·BOM 은 그대로 둔다 ----------
  let mdEditor = null, LOADMSG = null;
  // 마크다운 표 열 너비 — 마크다운에는 너비 문법이 없어 파일엔 안 들어가고, 파일별로 VS Code 에 기억한다.
  // 편집기(ProseMirror) DOM 은 건드리지 않고: 손잡이는 바깥 겹침층, 너비는 <style> 규칙(표 순번 → 지금 몇 번째 블록인지로 변환).
  function mdTableWidths(root, saved) {
    const widths = saved || {};           // { 표순번: [열너비 px …] }
    const sheet = document.createElement("style"); document.head.append(sheet);
    const layer = el("div", "mdcolhandles"); root.append(layer);
    const pm = () => root.querySelector(".ProseMirror");
    const tables = () => [...root.querySelectorAll(".milkdown-table-block")].map((b) => ({ block: b, table: [...b.querySelectorAll("table")].find((t) => t.querySelector("tr")) })).filter((x) => x.table);
    const topBlock = (b) => { let n = b; while (n && n.parentElement !== pm()) n = n.parentElement; return n; };
    const restyle = () => {
      const P = pm(); if (!P) return;
      const kids = [...P.children]; let css = "";
      tables().forEach(({ block }, ord) => {
        const w = widths[ord]; if (!w || !w.length) return;
        const k = kids.indexOf(topBlock(block)) + 1; if (k < 1) return;
        const sel = `.mdroot .ProseMirror > :nth-child(${k})`;
        css += `${sel} table { table-layout: fixed !important; width: ${w.reduce((a, b) => a + (b || 0), 0)}px !important; }\n`;
        w.forEach((px, j) => { if (px) css += `${sel} tr > :nth-child(${j + 1}) { width: ${px}px !important; min-width: ${px}px !important; max-width: ${px}px !important; }\n`; });
      });
      if (sheet.textContent !== css) sheet.textContent = css;
    };
    const place = () => {
      restyle();
      layer.innerHTML = "";
      const base = root.getBoundingClientRect();
      tables().forEach(({ table }, ord) => {
        const row = table.querySelector("tr"); if (!row) return;
        const cells = [...row.children], tr = table.getBoundingClientRect();
        cells.forEach((c, j) => {
          const r = c.getBoundingClientRect();
          const h = el("div", "mdcolhandle"); h.title = "끌어서 열 너비 조절 · 두 번 누르면 원래대로";
          Object.assign(h.style, { left: r.right - base.left - 4 + "px", top: tr.top - base.top + "px", height: tr.height + "px" });
          h.onmousedown = (e) => {
            e.preventDefault(); e.stopPropagation();
            const now = cells.map((x) => Math.round(x.getBoundingClientRect().width));
            widths[ord] = (widths[ord] && widths[ord].length === cells.length) ? widths[ord] : now;
            const start = e.clientX, w0 = now[j];
            h.classList.add("drag");
            const mv = (ev) => { widths[ord][j] = Math.max(36, Math.round(w0 + ev.clientX - start)); place(); };
            const up = () => { window.removeEventListener("mousemove", mv); window.removeEventListener("mouseup", up); save(); place(); };
            window.addEventListener("mousemove", mv); window.addEventListener("mouseup", up);
          };
          h.ondblclick = (e) => { e.preventDefault(); delete widths[ord]; save(); place(); };
          layer.append(h);
        });
      });
    };
    const save = () => vscode.postMessage({ type: "mdWidths", data: widths });
    let raf = 0; const later = () => { cancelAnimationFrame(raf); raf = requestAnimationFrame(place); };
    new MutationObserver(later).observe(root, { childList: true, subtree: true, characterData: true });
    window.addEventListener("resize", later);
    later();
  }
  // 머메이드(```mermaid 코드 블록) — 그 블록이 있을 때만 lib/mermaid.min.js 를 읽어 그린다(오프라인, MIT).
  // 미리보기는 편집기가 한 번 정화(sanitize)하므로 라벨을 SVG 글자로(htmlLabels:false) 그린다. 어두운 화면 + 다크 테마면 dark 테마
  let mmLoad = null, mmSeq = 0;
  const mmReady = () => (mmLoad ||= script("mermaid.min.js").then(() => window.mermaid));
  const mmTheme = () => (document.body.classList.contains("fx-dark") && document.body.classList.contains("fx-dark-paper") ? "dark" : "default");
  window.FxMd = {
    preview(lang, code, apply) {
      if (!/^mermaid$/i.test(String(lang || "").trim())) return null;
      if (!String(code || "").trim()) return null;
      const th = mmTheme();
      mmReady().then(async (mm) => {
        mm.initialize({ startOnLoad: false, securityLevel: "strict", theme: th, htmlLabels: false, flowchart: { htmlLabels: false }, fontFamily: "'Noto Sans KR','Malgun Gothic',sans-serif" });
        const { svg } = await mm.render("fxmm" + (++mmSeq), code);
        apply(svg);
      }).catch((e) => { document.querySelectorAll("[id^='dfxmm']").forEach((x) => x.remove()); const d = document.createElement("div"); d.className = "md-mmerr"; d.textContent = "머메이드 그림 오류: " + String((e && e.message) || e).split("\n")[0]; apply(d.outerHTML); });
      return undefined;   // 그리는 중 표시 → 다 그리면 apply
    },
  };
  async function openMd(bytes) {
    if (!window.FraxMd) {
      const css = document.createElement("link"); css.rel = "stylesheet"; css.href = MEDIA + "/lib/md-editor.css"; document.head.append(css);
      await script("md-editor.js");
    }
    const bom = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
    let text = new TextDecoder("utf-8").decode(bom ? bytes.subarray(3) : bytes);
    const crlf = text.includes("\r\n"); if (crlf) text = text.replace(/\r\n/g, "\n");
    const fm = /^---\n[\s\S]*?\n---\n/.exec(text); const front = fm ? fm[0] : "";
    const body = text.slice(front.length);
    const endNL = /\n$/.test(body);
    if (mdEditor) { try { mdEditor.destroy(); } catch {} mdEditor = null; }
    view.innerHTML = ""; const root = el("div", "mdroot"); view.append(root);
    if (front) { const f = el("details", "mdfront"); f.append(el("summary", null, "문서 앞머리(front matter) — 그대로 저장됩니다"), el("pre", null, front.trim())); root.before(f); }
    let changed = false;
    mdEditor = await FraxMd.create(root, body, () => { if (!changed) { changed = true; } dirty(); });
    if (VIEWONLY) {   // 한장 뷰어: 읽기 전용(블록 메뉴·열 너비 손잡이·AI 없음)
      const c = mdEditor.crepe;
      if (c && c.setReadonly) c.setReadonly(true); else c.editor.action((x) => x.get("editorView").setProps({ editable: () => false }));
      root.classList.add("md-readonly"); S = { getBytes: () => bytes };
      status("보기 전용"); return;
    }
    mdTableWidths(root, LOADMSG && LOADMSG.mdWidths);
    S = {
      getBytes: () => {
        if (!changed) return bytes;   // 안 고쳤으면 원본 그대로
        let out = mdEditor.get();
        out = out.replace(/\n+$/, "") + (endNL ? "\n" : "");
        out = front + out;
        if (crlf) out = out.replace(/\n/g, "\r\n");
        const b = new TextEncoder().encode(out);
        if (!bom) return b;
        const o = new Uint8Array(b.length + 3); o.set([0xef, 0xbb, 0xbf]); o.set(b, 3); return o;
      },
    };
    // 「AI로 만들기」: 선택 글 → 대상, 결과 마크다운은 Milkdown 파서로 노드로 바꿔 넣는다(실행 취소 한 번)
    // 커서·선택이 표 안이면 표 칸 모드: 고른 칸(아니면 커서 칸)을 탭 구분으로 보내고, 결과를 그 칸부터 채운다(행 모자라면 늘림). 표 노드를 통째로 바꿔 실행 취소 한 번
    const mdTableAt = (v) => {
      const cellAt = (pos) => { const $p = v.state.doc.resolve(pos); let t = -1; for (let d = $p.depth; d > 0; d--) if ($p.node(d).type.name === "table") { t = d; break; } if (t < 0 || $p.depth < t + 2) return null; return { tpos: $p.before(t), table: $p.node(t), r: $p.index(t), c: $p.index(t + 1) }; };
      const { from, to } = v.state.selection, a = cellAt(from), b = cellAt(Math.max(from, to - 1));
      if (!a) return null; const same = b && b.tpos === a.tpos;
      return { ...a, r1: a.r, c1: a.c, r2: same ? Math.max(a.r, b.r) : a.r, c2: same ? Math.max(a.c, b.c) : a.c };
    };
    const mdTableAi = (run, T0) => {
      const rowsOf = (T) => { const out = []; T.table.forEach((row, _, ri) => { const r = []; row.forEach((cell) => r.push(cell.textContent)); out.push(r); }); return out; };
      const all = rowsOf(T0), part = all.slice(T0.r1, T0.r2 + 1).map((r) => r.slice(T0.c1, T0.c2 + 1));
      const selText = part.length === 1 && part[0].length === 1 ? part[0][0] : FxAI.tsv(part);
      return {
        kind: "cells", selection: () => selText, context: () => mdEditor.get(), canReplace: !!selText.trim(),
        insert: (text) => run((v) => {
          const T = mdTableAt(v) && mdTableAt(v).tpos === T0.tpos ? mdTableAt(v) : T0, cells = FxAI.cellsOf(text); if (!cells.length) return;
          const j = T.table.toJSON(), rows = j.content, ncol = Math.max(...rows.map((r) => (r.content || []).length));
          const para = (t) => ({ type: "paragraph", content: t ? [{ type: "text", text: t }] : undefined });
          while (rows.length < T0.r1 + cells.length) { const last = rows[rows.length - 1]; rows.push({ ...last, type: last.type === "table_header_row" ? "table_row" : last.type, content: (last.content || []).map((c) => ({ ...c, type: c.type === "table_header" ? "table_cell" : c.type, content: [para("")] })) }); }
          let clipped = false;
          cells.forEach((row, i) => row.forEach((val, k) => { const c = T0.c1 + k; if (c >= ncol) { clipped = true; return; } rows[T0.r1 + i].content[c].content = [para(String(val).trim())]; }));
          const node = v.state.schema.nodeFromJSON(j);
          v.dispatch(v.state.tr.replaceWith(T.tpos, T.tpos + T.table.nodeSize, node).scrollIntoView()); v.focus();
          status(`AI 결과를 표 칸에 넣었습니다` + (clipped ? " — 표보다 넓은 열은 뺐습니다" : ""));
        }),
      };
    };
    const mdAi = () => {
      const run = (fn) => mdEditor.crepe.editor.action((c) => fn(c.get("editorView"), c));
      { const T = window.FxAI && FxAI.cellsOf && run((v) => mdTableAt(v)); if (T) return mdTableAi(run, T); }
      return {
        kind: "markdown",
        selection: () => run((v) => { const { from, to } = v.state.selection; return v.state.doc.textBetween(from, to, "\n\n"); }),
        context: () => mdEditor.get(),
        insert: (text, { replace }) => run((v, c) => {
          const d = c.get("parser")(text); if (!d) throw new Error("마크다운을 읽지 못했습니다");
          const slice = d.slice(0, d.content.size), { from, to } = v.state.selection;
          v.dispatch((replace ? v.state.tr.replaceRange(from, to, slice) : v.state.tr.replaceRange(to, to, slice)).scrollIntoView());
          v.focus();
        }),
      };
    };
    Fx.aiAdapter = mdAi;
    root.dataset.vscodeContext = JSON.stringify({ webviewSection: "fxAi", preventDefaultContextMenuItems: false });
    if (window.FxAI) { const b = button("✦ AI", () => FxAI.open(mdAi())); b.title = "AI로 만들기 (Ctrl+Shift+A · 우클릭)"; bar.append(b); }
    status("미리보기에서 바로 고침 · / 블록 메뉴 · ✦ AI · Ctrl+S 저장");
  }

  // ---------- zip — 안의 파일 목록(읽기 전용). 글·그림 파일은 눌러서 미리 보기 ----------
  async function openZip(bytes, NAME) {
    await script("jszip.min.js");
    // 윈도에서 만든 zip 은 한글 이름이 CP949 인 경우가 많다 → UTF-8 로 안 맞으면 CP949 로 읽는다
    const decodeFileName = (b) => { try { return new TextDecoder("utf-8", { fatal: true }).decode(b); } catch { return new TextDecoder("euc-kr").decode(b); } };
    S = null;
    const size = (n) => n == null ? "" : n < 1024 ? n + " B" : n < 1048576 ? (n / 1024).toFixed(1) + " KB" : (n / 1048576).toFixed(1) + " MB";
    const raw = (f) => f._data && f._data.uncompressedSize, comp = (f) => f._data && f._data.compressedSize;
    const pad = (n) => String(n).padStart(2, "0");
    const when = (d) => d ? `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}` : "";
    const IMG = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", svg: "image/svg+xml", bmp: "image/bmp" };
    const TXT = /\.(txt|md|json|csv|tsv|xml|html?|css|js|mjs|ts|tsx|py|java|kt|c|h|cpp|sh|ya?ml|toml|ini|log|sql|srt|lrc)$/i;
    const ZIP = /\.zip$/i;
    const q = el("input"); q.placeholder = "이름 거르기"; q.size = 18; bar.append(q);
    const wrap = el("div", "zip"), crumb = el("div", "zipcrumb"), tbl = el("table", "grid ziplist"), pre = el("div", "zippre");
    const head = el("thead"), hr = el("tr");
    for (const h of ["이름", "크기", "압축", "고친 날"]) hr.append(el("th", null, h));
    head.append(hr); tbl.append(head);
    const body = el("tbody"); tbl.append(body);
    // zip 안의 zip: 누르면 그 안으로 들어간다. 위 경로 줄(바깥.zip › 안.zip)을 눌러 되돌아온다
    const stack = [];   // { name, files, bytesLen }
    const show = (lvl) => {
      stack.length = lvl + 1; const cur = stack[lvl];
      crumb.innerHTML = ""; crumb.hidden = stack.length < 2;
      stack.forEach((s2, i) => {
        if (i) crumb.append(el("span", "sep", " › "));
        const c = el(i === lvl ? "b" : "a", null, s2.name); if (i !== lvl) { c.href = "#"; c.onclick = (e) => { e.preventDefault(); show(i); }; } crumb.append(c);
      });
      const total = cur.files.reduce((a, f) => a + (raw(f) || 0), 0);
      status(`${stack.length > 1 ? cur.name + " · " : ""}파일 ${cur.files.length}개 · 풀면 ${size(total)} · 압축 ${size(cur.bytesLen)}`);
      pre.innerHTML = ""; q.value = ""; draw();
    };
    const enter = async (u8, name) => {
      const zip = await JSZip.loadAsync(u8, { decodeFileName });
      const files = Object.values(zip.files).filter((f) => !f.dir).sort((a, b) => a.name.localeCompare(b.name, "ko"));
      stack.push({ name, files, bytesLen: u8.length }); show(stack.length - 1);
    };
    const draw = () => {
      body.innerHTML = "";
      const k = q.value.trim().toLowerCase();
      for (const f of stack[stack.length - 1].files) {
        if (k && !f.name.toLowerCase().includes(k)) continue;
        const tr = el("tr"), depth = f.name.split("/").length - 1, base = f.name.split("/").pop();
        const td = el("td", "zname"); td.style.paddingLeft = 6 + depth * 14 + "px";
        td.textContent = (depth ? f.name.slice(0, f.name.length - base.length) : "") ; td.append(el("b", null, base)); td.title = f.name;
        if (ZIP.test(base)) { td.append(el("span", "zipin", " ▸ 열기")); td.title = f.name + " — 눌러서 안의 파일 보기"; }
        tr.append(td, el("td", "num", size(raw(f))), el("td", "num", size(comp(f))), el("td", null, when(f.date)));
        tr.onclick = async () => {
          body.querySelectorAll("tr.on").forEach((x) => x.classList.remove("on")); tr.classList.add("on");
          pre.innerHTML = ""; const ext = base.split(".").pop().toLowerCase();
          try {
            if (ZIP.test(base)) { await enter(await f.async("uint8array"), base); return; }
            if (IMG[ext]) { const b = await f.async("uint8array"); const img = el("img"); img.src = URL.createObjectURL(new Blob([b], { type: IMG[ext] })); pre.append(el("div", "zipname", f.name), img); }
            else if (TXT.test(base)) {
              const b = await f.async("uint8array"); let t;
              try { t = new TextDecoder("utf-8", { fatal: true }).decode(b); } catch { t = new TextDecoder("euc-kr").decode(b); }
              pre.append(el("div", "zipname", f.name), el("pre", null, t.length > 300000 ? t.slice(0, 300000) + "\n… (앞 30만 자만)" : t));
            } else pre.append(el("div", "zipname", f.name), el("div", "msg", "미리 보기 없는 형식입니다. 압축을 풀어서 여세요."));
          } catch (e) { pre.append(el("div", "msg error", "못 읽음: " + e.message)); }
        };
        body.append(tr);
      }
    };
    q.oninput = draw;
    const left = el("div", "zipleft"); left.append(crumb, tbl);
    wrap.append(left, pre); view.append(wrap);
    await enter(bytes, (typeof NAME === "string" && NAME) || "zip");
  }

  // ---------- 다른 형식을 기존 편집기로 열기 ----------
  // SAME: 구조가 같아 그대로(한글 서식 hwt = hwp, tsv = 탭 구분 csv)
  // VARIANT: 오피스 변형(매크로·서식 파일·쇼) — 열 때 기본형 표시로 바꿔 넣고, 저장할 때 원래 표시·매크로(vbaProject)를 되돌린다
  // CONV: 옛·개방형 형식 — 변환기(lib/conv-*.js)로 docx·pptx 를 만들어 연다. 저장은 확장이 옆에 새 형식 파일로(원본 그대로)
  // ods: 시트 라이브러리로 xlsx 로 바꿔 열고, 저장할 때 다시 ods 로(그 자리에)
  const SAME = { hwt: "hwp", tsv: "csv" };
  const VARIANT = { docm: "docx", dotx: "docx", dotm: "docx", xltx: "xlsx", xltm: "xlsm", pptm: "pptx", potx: "pptx", potm: "pptx", ppsx: "pptx", ppsm: "pptx" };
  const CV_DOC = ["docx", "doc2docx", "conv-doc.js"], CV_ODT = ["docx", "odt2docx", "conv-odt.js"], CV_PPT = ["pptx", "ppt2pptx", "conv-ppt.js"], CV_ODP = ["pptx", "odp2pptx", "conv-odp.js"];
  const CONV = { doc: CV_DOC, dot: CV_DOC, odt: CV_ODT, ott: CV_ODT, fodt: CV_ODT, ppt: CV_PPT, pot: CV_PPT, pps: CV_PPT, odp: CV_ODP, otp: CV_ODP, fodp: CV_ODP };
  const ODS = { ods: "ods", ots: "ods", fods: "fods" };   // 오픈오피스 시트 → 저장할 형식
  const OXM = "application/vnd.openxmlformats-officedocument.", MSM = "application/vnd.ms-";
  const MAIN_CT = {
    docx: OXM + "wordprocessingml.document.main+xml", docm: MSM + "word.document.macroEnabled.main+xml",
    dotx: OXM + "wordprocessingml.template.main+xml", dotm: MSM + "word.template.macroEnabledTemplate.main+xml",
    xlsx: OXM + "spreadsheetml.sheet.main+xml", xlsm: MSM + "excel.sheet.macroEnabled.main+xml",
    xltx: OXM + "spreadsheetml.template.main+xml", xltm: MSM + "excel.template.macroEnabled.main+xml",
    pptx: OXM + "presentationml.presentation.main+xml", pptm: MSM + "powerpoint.presentation.macroEnabled.main+xml",
    potx: OXM + "presentationml.template.main+xml", potm: MSM + "powerpoint.template.macroEnabled.main+xml",
    ppsx: OXM + "presentationml.slideshow.main+xml", ppsm: MSM + "powerpoint.slideshow.macroEnabled.main+xml",
  };
  const baseExt = (e) => SAME[e] || VARIANT[e] || (CONV[e] && CONV[e][0]) || (ODS[e] ? "xlsx" : e);
  // 이미 OOXML(zip, mimetype 없음)인지 — 변환해 연 문서의 백업(이미 docx·pptx)을 다시 열 때
  const isOoxml = (b) => b[0] === 0x50 && b[1] === 0x4b && !String.fromCharCode(...b.subarray(30, 90)).includes("mimetype");
  const zipOut = (z) => z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  async function prepare(ext, bytes) {
    if (SAME[ext]) return { ext: SAME[ext], bytes };
    if (VARIANT[ext]) {
      await script("jszip.min.js");
      const base = VARIANT[ext], z = await JSZip.loadAsync(bytes), f = z.file("[Content_Types].xml");
      if (f) z.file("[Content_Types].xml", (await f.async("string")).split(MAIN_CT[ext]).join(MAIN_CT[base]));
      return { ext: base, bytes: await zipOut(z), finish: (out) => restoreVariant(out, bytes, ext, base) };
    }
    if (CONV[ext]) {
      const [base, fn, file] = CONV[ext];
      if (isOoxml(bytes)) return { ext: base, bytes };
      await Promise.all([script("jszip.min.js"), script("xlsx.full.min.js"), script("pako_inflate.min.js")]); await script(file);
      const t0 = performance.now(), r = await window.FxConv[fn](bytes), warn = (r.warnings || []).filter(Boolean);
      L(`변환 ${ext}→${base} ${bytes.length}B → ${r.bytes.length}B ${Math.round(performance.now() - t0)}ms 경고 ${warn.length}: ${warn.join(" / ").slice(0, 400)}`);
      showBanner(`.${ext} 를 .${base} 로 바꿔서 열었습니다.` + (VIEWONLY ? "" : ` 저장하면 원본은 그대로 두고 .${base} 로 따로 저장합니다.`) + (warn.length ? ` 옮기지 못한 것: ${warn.slice(0, 3).join(", ")}${warn.length > 3 ? ` 외 ${warn.length - 3}가지` : ""}` : ""));
      return { ext: base, bytes: r.bytes };
    }
    if (ODS[ext]) {
      await script("xlsx.full.min.js");
      const opt = { type: "array", cellFormula: true, cellStyles: true, cellDates: true };
      const toX = isOoxml(bytes) ? bytes : new Uint8Array(XLSX.write(XLSX.read(bytes, opt), { bookType: "xlsx", type: "array" }));
      showBanner(`OpenDocument 시트(.${ext}): 값·수식·병합·열 너비는 그대로 저장되고, 글꼴·색 같은 서식은 저장되지 않습니다.`);
      return { ext: "xlsx", bytes: toX, finish: async (out) => new Uint8Array(XLSX.write(XLSX.read(out, opt), { bookType: ODS[ext], type: "array" })) };
    }
    return { ext, bytes };
  }
  // 변형 형식 저장: 기본형 표시를 원래 표시로, 결과에서 빠진 매크로 부품(vbaProject·vbaData)·관계·형식 표시를 원본에서 되살린다
  async function restoreVariant(out, orig, ext, base) {
    const z = await JSZip.loadAsync(out), o = await JSZip.loadAsync(orig);
    let ct = (await z.file("[Content_Types].xml").async("string")).split(MAIN_CT[base]).join(MAIN_CT[ext]);
    if (/m$/.test(ext)) {
      const top = (await o.file("_rels/.rels").async("string")).match(/Target="\/?([^"]+)"[^>]*Type="[^"]*officeDocument"|Type="[^"]*officeDocument"[^>]*Target="\/?([^"]+)"/);
      const main = top && (top[1] || top[2]), dir = main ? main.replace(/[^/]+$/, "") : "", relsPath = main ? dir + "_rels/" + main.slice(dir.length) + ".rels" : null;
      for (const name of Object.keys(o.files)) if (/vba/i.test(name) && !o.files[name].dir && !z.file(name)) z.file(name, await o.file(name).async("uint8array"));
      if (relsPath && o.file(relsPath) && z.file(relsPath)) {
        let zr = await z.file(relsPath).async("string"); const or = await o.file(relsPath).async("string");
        let n = 0;
        for (const rel of or.match(/<Relationship\b[^>]*\/>/g) || []) {
          const tgt = (rel.match(/Target="([^"]+)"/) || [])[1]; if (!tgt || !/vba/i.test(tgt) || zr.includes(`Target="${tgt}"`)) continue;
          let id = (rel.match(/Id="([^"]+)"/) || [])[1]; if (!id || zr.includes(`Id="${id}"`)) id = "rIdFxVba" + (++n);
          zr = zr.replace("</Relationships>", rel.replace(/Id="[^"]*"/, `Id="${id}"`) + "</Relationships>");
        }
        z.file(relsPath, zr);
      }
      const oct = await o.file("[Content_Types].xml").async("string");
      for (const tag of oct.match(/<(Override|Default)\b[^>]*\/>/g) || []) {
        if (!/vba|Extension="bin"/i.test(tag)) continue;
        const key = (tag.match(/(PartName|Extension)="([^"]+)"/) || [])[0]; if (key && !ct.includes(key)) ct = ct.replace("</Types>", tag + "</Types>");
      }
    }
    z.file("[Content_Types].xml", ct);
    return zipOut(z);
  }

  // ---------- 형식별 편집기 모듈 (media/ed/*.js) ----------
  window.FxEd = window.FxEd || {};
  const edLoaded = {};
  function edModule(kind) {
    return edLoaded[kind] || (edLoaded[kind] = new Promise(async (ok) => {
      // 모든 편집기가 같이 쓰는 도형·색 견본(lib/fxshape.js)을 먼저 읽는다
      try { await script("fxshape.js"); } catch (e) { L("fxshape.js 못 읽음 " + e); }
      const s = document.createElement("script"); s.src = MEDIA + "/ed/" + kind + ".js";
      s.onload = () => ok(window.FxEd[kind] || null); s.onerror = () => { L(`ed/${kind}.js 없음 → 기본 방식`); ok(null); };
      document.head.append(s);
    }));
  }
  // ---------- 인쇄 · PDF 내보내기 (모든 편집기 공용) ----------
  // pages: [{ w, h, draw }] — w·h 는 쪽 크기(pt), draw() 는 async 로 HTMLCanvasElement 또는 SVG 문자열.
  // 쪽마다 그림(JPEG, 150dpi)을 만들어 PDF 로 묶고, 확장이 문서 옆에 저장한다. 웹뷰는 인쇄 창을 띄울 수 없어 PDF 로 인쇄한다.
  let fontCss = null;   // SVG 그림 안에서도 확장 글꼴을 쓰도록 data: 로 넣을 @font-face
  // PDF 용 그림에 한글 글꼴을 한 번만 넣는다(글꼴 이름마다 1MB 넘는 글꼴을 되풀이해 넣으면 수십 초 걸림):
  // 글꼴 파일은 FxEmbSans/FxEmbSerif 이름으로 하나씩만 넣고, 그림 안 font-family 값 앞에 그 이름을 붙인다.
  const SERIFISH = /바탕|명조|궁서|Batang|Myeongjo|Serif|Gungsuh|함초롬바탕|HCR ?Batang/i;
  async function embeddedFonts(svg) {
    if (!/[가-힣]/.test(svg)) return { css: "", svg };
    const want = ["sans"]; if (SERIFISH.test(svg)) want.unshift("serif");
    fontCss = fontCss || {};
    let css = "";
    for (const k of want) {
      if (!fontCss[k]) {
        const enc = async (f) => { const b = new Uint8Array(await (await fetch(MEDIA + "/fonts/" + f)).arrayBuffer()); let s = ""; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000)); return btoa(s); };
        const [r, b] = await Promise.all([enc(`fx${k}-regular.woff2`), enc(`fx${k}-bold.woff2`)]);
        const n = k === "serif" ? "FxEmbSerif" : "FxEmbSans";
        fontCss[k] = `@font-face{font-family:${n};font-weight:400;src:url(data:font/woff2;base64,${r})}@font-face{font-family:${n};font-weight:700;src:url(data:font/woff2;base64,${b})}`;
      }
      css += fontCss[k];
    }
    const lead = (v) => (SERIFISH.test(v) && want.includes("serif") ? "FxEmbSerif, " : "FxEmbSans, ");
    svg = svg
      .replace(/font-family="([^"]*)"/g, (m, v) => `font-family="${lead(v)}${v}"`)
      .replace(/font-family='([^']*)'/g, (m, v) => `font-family='${lead(v)}${v}'`)
      .replace(/font-family\s*:\s*([^;"}<>]+)/g, (m, v) => `font-family: ${lead(v)}${v}`);
    // 글꼴 지정이 없는 글은 기본 글꼴로
    css += `:root{font-family:FxEmbSans, sans-serif}`;
    return { css, svg };
  }
  async function svgToCanvas(svg, wpx, hpx) {
    const ef = await embeddedFonts(svg).catch(() => ({ css: "", svg }));
    svg = ef.svg; const css = ef.css;
    if (css) svg = svg.replace(/(<svg\b[^>]*>)/, `$1<style>${css}</style>`);
    if (!/xmlns=/.test(svg.slice(0, 300))) svg = svg.replace(/<svg\b/, '<svg xmlns="http://www.w3.org/2000/svg"');
    // blob: 주소로 그리면 foreignObject 가 든 SVG 를 그린 캔버스가 오염돼(toBlob 불가) data: 주소를 쓴다
    const b = new TextEncoder().encode(svg); let bin = ""; for (let i = 0; i < b.length; i += 0x8000) bin += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
    const url = "data:image/svg+xml;base64," + btoa(bin);
    try {
      const img = new Image(); img.decoding = "sync";
      await new Promise((ok, no) => { img.onload = ok; img.onerror = () => no(new Error("쪽 그림을 만들지 못했습니다")); img.src = url; });
      const c = document.createElement("canvas"); c.width = wpx; c.height = hpx;
      const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, wpx, hpx); g.drawImage(img, 0, 0, wpx, hpx);
      return c;
    } finally { /* data: 주소라 풀 것 없음 */ }
  }
  function pdfFromJpegs(list) {   // list: [{ w, h, jpg: Uint8Array, iw, ih }]
    const enc = new TextEncoder(), parts = [], offs = [];
    let len = 0; const put = (x) => { const b = typeof x === "string" ? enc.encode(x) : x; parts.push(b); len += b.length; };
    const n = list.length, obj = (i, body) => { offs[i] = len; put(`${i} 0 obj\n`); body(); put("\nendobj\n"); };
    put("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
    obj(1, () => put("<< /Type /Catalog /Pages 2 0 R >>"));
    obj(2, () => put(`<< /Type /Pages /Count ${n} /Kids [${list.map((_, i) => `${3 + i * 3} 0 R`).join(" ")}] >>`));
    list.forEach((p, i) => {
      const pg = 3 + i * 3, ct = pg + 1, im = pg + 2, w = +p.w.toFixed(2), h = +p.h.toFixed(2);
      obj(pg, () => put(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${w} ${h}] /Resources << /XObject << /I${i} ${im} 0 R >> >> /Contents ${ct} 0 R >>`));
      const cs = `q ${w} 0 0 ${h} 0 0 cm /I${i} Do Q`;
      obj(ct, () => put(`<< /Length ${cs.length} >>\nstream\n${cs}\nendstream`));
      obj(im, () => { put(`<< /Type /XObject /Subtype /Image /Width ${p.iw} /Height ${p.ih} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${p.jpg.length} >>\nstream\n`); put(p.jpg); put("\nendstream"); });
    });
    const xref = len, total = 3 + n * 3;
    put(`xref\n0 ${total}\n0000000000 65535 f \n`);
    for (let i = 1; i < total; i++) put(String(offs[i]).padStart(10, "0") + " 00000 n \n");
    put(`trailer\n<< /Size ${total} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
    const out = new Uint8Array(len); let o = 0; for (const b of parts) { out.set(b, o); o += b.length; }
    return out;
  }
  let pdfQueue = Promise.resolve(), pdfBusy = false;
  // 앞 PDF 가 아직 만들어지는 중이면 버리지 않고 차례를 기다린다
  function exportPdf(pages, opt) {
    if (pdfBusy) status("앞의 PDF 를 저장하는 중입니다 — 끝나면 이어서 만듭니다");
    const run = pdfQueue.then(() => exportPdfNow(pages, opt));
    pdfQueue = run.catch(() => {});
    return run;
  }
  async function exportPdfNow(pages, { name = "", dpi = 150, onProgress } = {}) {
    pdfBusy = true;
    try {
      if (!pages || !pages.length) throw new Error("내보낼 쪽이 없습니다");
      const list = [];
      for (let i = 0; i < pages.length; i++) {
        const p = pages[i], k = dpi / 72, wpx = Math.max(1, Math.round(p.w * k)), hpx = Math.max(1, Math.round(p.h * k));
        status(`PDF 만드는 중… ${i + 1} / ${pages.length}쪽`); onProgress && onProgress(i, pages.length);
        let c = await p.draw({ wpx, hpx, dpi });
        if (typeof c === "string") c = await svgToCanvas(c, wpx, hpx);
        if (!c || !c.getContext) throw new Error(`${i + 1}쪽을 그리지 못했습니다`);
        { const d = document.createElement("canvas"); d.width = wpx; d.height = hpx; const g = d.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, wpx, hpx); g.drawImage(c, 0, 0, wpx, hpx); c = d; }   // 투명한 곳은 흰 종이로(JPEG 는 투명이 없다)
        const blob = await new Promise((ok) => c.toBlob(ok, "image/jpeg", 0.92));
        list.push({ w: p.w, h: p.h, iw: c.width, ih: c.height, jpg: new Uint8Array(await blob.arrayBuffer()) });
        await new Promise((r) => setTimeout(r, 0));
      }
      const bytes = pdfFromJpegs(list);
      L(`PDF ${pages.length}쪽 ${bytes.length}B`);
      const done = new Promise((ok) => { const f = (e) => { if (e.data && e.data.type === "exportPdfDone") { window.removeEventListener("message", f); ok(e.data); } }; window.addEventListener("message", f); });
      vscode.postMessage({ type: "exportPdf", name, bytes });
      const r = await done;
      status(r.ok ? `PDF 저장: ${r.path}` : r.error ? `PDF 저장 실패: ${r.error}` : "PDF 저장 취소");
      return { bytes, ...r };
    } catch (e) { L(`PDF 실패 ${e.stack || e}`); status("PDF 만들기 실패: " + e.message); throw e; }
    finally { pdfBusy = false; }
  }

  const KIND = { docx: "docx", pptx: "pptx", hwp: "hwp", hwpx: "hwp", xlsx: "sheet", xlsm: "sheet", xls: "sheet", csv: "sheet" };
  // 모듈이 쓰는 공용 도구
  window.Fx = {
    vscode, L, el, button, status, dirty, showBanner, script, findReplaceBar, toU8, exportPdf, svgToCanvas, pdfFromJpegs,
    view, bar, banner, statusEl,
    get media() { return MEDIA; },
    get loadMsg() { return LOADMSG; },
    get viewOnly() { return VIEWONLY; },
    paperToggle: () => paperToggle(),   // 편집기가 자기 도구 줄에 「종이 밝게/어둡게」 단추를 둘 때(워드 등 #top 을 안 쓰는 화면)
    get theme() { return { dark: document.body.classList.contains("fx-dark"), paper: document.body.classList.contains("fx-dark-paper") }; },
    // 문서 안의 파일을 따로 저장(확장이 저장 창을 띄움) → Promise<{ok, path}>
    saveAs(bytes, name) {
      const id = "sa" + Date.now() + Math.random().toString(36).slice(2, 6);
      return new Promise((ok) => { const f = (e) => { if (e.data && e.data.type === "saveAsDone" && e.data.id === id) { window.removeEventListener("message", f); ok(e.data); } }; window.addEventListener("message", f); vscode.postMessage({ type: "saveAs", id, name, bytes }); });
    },
    // 확장 쪽에 파일 고르기(그림 넣기 등)를 맡기지 않고 웹뷰 안 <input type=file> 로 고른다
    pickFile(accept) {
      return new Promise((ok) => { const i = document.createElement("input"); i.type = "file"; if (accept) i.accept = accept; i.onchange = async () => { const f = i.files && i.files[0]; ok(f ? { name: f.name, type: f.type, bytes: new Uint8Array(await f.arrayBuffer()) } : null); }; i.click(); });
    },
  };

  // ---------- 확장과 주고받기 ----------
  window.addEventListener("message", async (e) => {
    const m = e.data || {};
    if (m.type === "load") {
      LOADMSG = m; window.__fxCleanup && window.__fxCleanup(); window.__fxCleanup = null; if (window.Fx) Fx.aiAdapter = null;
      if (m.theme) applyTheme(m.theme);
      MEDIA = m.media; VIEWONLY = !!m.viewOnly; document.body.classList.toggle("fx-viewonly", VIEWONLY); bar.innerHTML = ""; showBanner(""); status("여는 중…"); view.innerHTML = "";
      // 위 도구 줄 높이(줄바꿈으로 바뀜)를 --fx-top 으로 알려 아래 sticky(눈금자 등)가 그 밑에 붙게 한다
      if (!window.__fxTopRO) { const top = document.getElementById("top"); if (top && window.ResizeObserver) { window.__fxTopRO = new ResizeObserver(() => document.documentElement.style.setProperty("--fx-top", top.offsetHeight + "px")); window.__fxTopRO.observe(top); } }
      if (!document.getElementById("fxfonts")) { const l = document.createElement("link"); l.id = "fxfonts"; l.rel = "stylesheet"; l.href = MEDIA + "/lib/fxfonts.css"; document.head.append(l); }
      // 「AI로 만들기」 창(lib/fxai.js, 모든 형식 공용) — 요청은 확장이 보낸다
      try { await script("fxruler.js"); if (!VIEWONLY) await script("fxai.js"); } catch (e) { L("fxai.js 못 읽음 " + e); }
      document.body.classList.add("fx-app"); const bx = baseExt(m.ext); document.body.dataset.kind = KIND[bx] === "sheet" ? (bx === "csv" ? "csv" : "sheet") : (KIND[bx] || (m.ext === "markdown" ? "md" : m.ext));
      const label = el("span", "kind", m.ext.toUpperCase()); bar.append(label);
      let bytes = null;
      if (m.src) {
        try { const r = await fetch(m.src); if (!r.ok) throw new Error("HTTP " + r.status); bytes = new Uint8Array(await r.arrayBuffer()); L(`주소로 읽음 ${bytes.length}B`); }
        catch (err) { L(`주소로 못 읽음 ${m.src} ${err && err.message || err}`); }
      }
      if (!bytes) bytes = toU8(m.bytes), L(`전달 바이트 사용 형=${Object.prototype.toString.call(m.bytes)} ${bytes.length}B`);
      try {
        const P = await prepare(m.ext, bytes), kind = KIND[P.ext];
        const mod = kind ? await edModule(kind) : null;
        if (kind && !mod) throw new Error(`편집기 모듈(ed/${kind}.js)을 읽지 못했습니다`);
        if (mod) {
          S = null; S = (await mod({ bytes: P.bytes, ext: P.ext, origExt: m.ext, name: m.name, msg: m, viewOnly: VIEWONLY })) || null;
          if (S && P.finish && S.getBytes) { const get = S.getBytes.bind(S); S.getBytes = async () => P.finish(await get()); }
        }
        else if (m.ext === "zip") await openZip(bytes, m.name);
        else if (m.ext === "md" || m.ext === "markdown") await openMd(bytes);
        if (statusEl.textContent === "여는 중…") status("");
        L(`열기 끝 view=${view.innerText.length}자`);
      } catch (err) { L(`열기 실패 ${err && (err.stack || err.message) || err}`); fail(err); }
    } else if (m.type === "aiOpen") {
      // 편집기가 지금 그 키를 다른 데 쓰면(hwp 칸 블록의 「블록 평균」 등) 어댑터가 null 을 돌려줘 건너뛴다
      if (window.FxAI && Fx.aiAdapter) { const ad = Fx.aiAdapter(); if (ad) FxAI.open(ad); } else status("이 문서에서는 아직 AI로 만들기를 쓸 수 없습니다");
    } else if (m.type === "getBytes") {
      try {
        if (!S || VIEWONLY) throw new Error(VIEWONLY ? "보기 전용입니다" : "저장할 수 없는 형식");
        const b = await S.getBytes();
        vscode.postMessage({ type: "bytes", id: m.id, bytes: b });
      } catch (err) { vscode.postMessage({ type: "bytes", id: m.id, error: String(err.message || err) }); }
    } else if (m.type === "theme") {
      applyTheme(m.theme);
    } else if (m.type === "saved") {
      status("저장됨");
    }
  });
  vscode.postMessage({ type: "ready" });
})();
