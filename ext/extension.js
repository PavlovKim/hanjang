// 한장 에디터 — 파일을 열면 코드 대신 렌더링된 화면. 편집한 것은 Ctrl+S 로 원래 형식에 저장.
//   html·htm : 렌더링(같은 폴더의 css·그림·오디오 상대 경로 그대로), 파일이 바뀌면 다시 그림. 편집은 "코드로 열기".
//   pdf      : pdf.js 전체 뷰어(글상자·펜·강조·그림·서명 주석) → 주석을 넣어 저장
//   docx·pptx: 보기 + 글자 찾아 바꾸기(서식 유지) / ppt: 미지원 안내
//   hwp·hwpx : rhwp(WASM) 보기 + 찾아 바꾸기, 원래 형식으로 저장
//   xlsx·xls·csv : 표 편집(csv 는 인코딩·구분자 유지, xlsx·xls 는 서식 일부가 사라질 수 있음)
const vscode = require("vscode");
const path = require("path");
const fs = require("fs"), os = require("os");
// 진단 기록: 웹뷰(특히 PDF) 단계 · 오류를 서버 쪽 파일에 남긴다(웹뷰 콘솔은 원격 클라이언트에만 있어서).
const LOG = path.join(os.homedir(), ".cache", "hanjang.log");
function log(s) { try { fs.mkdirSync(path.dirname(LOG), { recursive: true }); fs.appendFileSync(LOG, `${new Date().toISOString()} ${s}\n`); } catch {} }

// 한장 에디터 / 한장 뷰어 — 같은 코드에서 package.json 이름으로 가른다(뷰어: 보기 전용, 명령·보기 이름 앞머리 hanjangViewer)
let VIEWER = false, NS = "hanjang", VIEW = "hanjang.editor";

class Provider {
  constructor(ctx) {
    this.ctx = ctx;
    this.media = vscode.Uri.joinPath(ctx.extensionUri, "media");
    this._changed = new vscode.EventEmitter();
    this.onDidChangeCustomDocument = this._changed.event;
    this.panels = new Map();   // uri → webview panel
    this.waits = new Map();    // 요청 id → resolve/reject
    this.seq = 0;
  }

  openCustomDocument(uri, openContext) {
    return { uri, backupId: openContext.backupId, dispose() {} };
  }

  async resolveCustomEditor(doc, panel) {
    log(`열기 ${doc.uri.toString()} backup=${doc.backupId || ""} remote=${vscode.env.remoteName || ""} ui=${vscode.env.uiKind}`);
    const uri = doc.uri, ext = path.extname(uri.path).slice(1).toLowerCase();
    const dir = vscode.Uri.joinPath(uri, "..");
    panel.webview.options = { enableScripts: true, localResourceRoots: [this.media, dir, vscode.Uri.file("/")] };
    this.panels.set(uri.toString(), panel);
    noteRecent(this.ctx, uri);
    panel.onDidDispose(() => this.panels.delete(uri.toString()));

    if (ext === "html" || ext === "htm") return this.html(panel, uri);

    const w = panel.webview, M = (p) => w.asWebviewUri(vscode.Uri.joinPath(this.media, p)).toString();
    if (ext === "pdf") {
      const base = M("pdfjs/web/");
      let html = Buffer.from(await vscode.workspace.fs.readFile(vscode.Uri.joinPath(this.media, "pdfjs/web/viewer.html"))).toString("utf8");
      // pdf.js 뷰어의 CSP 는 'self' 만 허용하고 base-uri 'none' 이다. 웹뷰에서는 확장 파일이 다른 출처(cspSource)라
      // viewer.css · viewer.mjs 가 전부 막혀 스타일 없는 화면이 된다 → 웹뷰 출처를 허용하는 CSP 로 바꿔 끼운다.
      const raw = html;
      w.html = pdfHtml(raw, w.cspSource, base, M("pdf-bridge.js"), VIEWER, themeCfg());
      // pdf.js 는 종이 색을 처음 열 때만 정한다 → 종이 밝기가 바뀌면(고친 게 없을 때) 화면을 다시 만들어 다시 연다
      let shown = themeCfg();
      panel._retheme = (t) => {
        const paperNow = t.dark && t.paper, paperWas = shown.dark && shown.paper;
        if (paperNow !== paperWas && !doc._dirty) { shown = t; w.html = pdfHtml(raw, w.cspSource, base, M("pdf-bridge.js"), VIEWER, t); }
        else { shown = t; w.postMessage({ type: "theme", theme: t }); }
      };
    } else {
      const baseDir = w.asWebviewUri(dir).toString().replace(/\/?$/, "/");
      w.html = `<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><base href="${baseDir}"><link rel="stylesheet" href="${M("app.css")}"></head>
<body><div id="top"><div id="tools"></div><span id="status"></span></div><div id="banner" hidden></div><div id="view"></div>
<script src="${M("app.js")}"></script></body></html>`;
    }

    const load = async (fromBackup) => {
      const src = fromBackup && doc.backupId ? vscode.Uri.parse(doc.backupId) : uri;
      const bytes = await vscode.workspace.fs.readFile(src);
      log(`load ${uri.fsPath} ${bytes.byteLength}B ${bytes.constructor.name} off=${bytes.byteOffset} buf=${bytes.buffer.byteLength} v${this.ctx.extension.packageJSON.version} ${vscode.env.appHost}/${vscode.version}`);
      const sent = await w.postMessage({ type: "load", viewOnly: VIEWER, theme: themeCfg(), mdWidths: this.ctx.globalState.get("mdw:" + uri.toString()) || null, ext, name: path.basename(uri.path), bytes, src: w.asWebviewUri(src).toString(), media: M("").replace(/\/$/, "") });
      log(`load 보냄 결과=${sent}`);
    };
    doc._reload = () => { doc._dirty = false; return load(false); };
    // 바깥에서 파일이 바뀌면(git·다른 편집기·Claude) 고치던 게 없을 때만 다시 읽는다
    if (ext === "md" || ext === "markdown" || ext === "csv" || ext === "tsv") {
      const watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(dir, path.basename(uri.path)));
      let t = 0; const again = () => { clearTimeout(t); t = setTimeout(() => { if (!doc._dirty && !doc._saving) load(false).catch(() => {}); }, 300); };
      watcher.onDidChange(again); watcher.onDidCreate(again);
      panel.onDidDispose(() => watcher.dispose());
    }
    w.onDidReceiveMessage(async (m) => {
      if (m.type === "log") { log(`[${ext}] ${m.msg}`); return; }
      if (m.type === "openLink") {   // 문서 안 바깥 링크: 사용자가 누른 것만, http(s)·mailto 만 연다
        if (/^(https?:|mailto:)/i.test(String(m.url || ""))) vscode.env.openExternal(vscode.Uri.parse(m.url));
        return;
      }
      if (m.type === "ai") { if (aiSvc) aiSvc.onMessage(m, w); return; }   // AI 요청은 확장 호스트가 보낸다(웹뷰는 인터넷 안 씀)
      if (m.type === "darkPaper") { vscode.workspace.getConfiguration(NS).update("darkPaper", !!m.on, vscode.ConfigurationTarget.Global); return; }   // 도구 줄 「종이 밝게/어둡게」
      if (m.type === "mdWidths") { this.ctx.globalState.update("mdw:" + uri.toString(), m.data && Object.keys(m.data).length ? m.data : undefined); return; }
      if (m.type !== "bytes") log(`[${ext}] 받음 ${m.type}${m.error ? " " + m.error : ""}`);
      if (m.type === "ready") {
        try { await load(true); if (doc.backupId) this._changed.fire({ document: doc }); }
        catch (e) { log(`load 실패 ${e.stack || e}`); vscode.window.showErrorMessage(`열기 실패: ${e.message}`); }
      } else if (m.type === "dirty") {
        if (VIEWER) return;   // 보기 전용: 고친 표시를 하지 않는다
        doc._dirty = true;
        this._changed.fire({ document: doc });
      } else if (m.type === "bytes") {
        const p = this.waits.get(m.id); if (!p) return;
        this.waits.delete(m.id);
        m.error ? p.no(new Error(m.error)) : p.ok(toBytes(m.bytes));
      } else if (m.type === "save") {
        // 웹뷰 안 편집기가 Ctrl+S 를 먼저 받은 경우
        if (panel.active) vscode.commands.executeCommand("workbench.action.files.save");
      } else if (m.type === "error") {
        vscode.window.showErrorMessage(m.error);
      } else if (m.type === "saveAs") {
        // 문서 안의 파일(포함된 개체·그림 등)을 따로 저장: 웹뷰는 내려받기가 막힐 수 있어 확장이 저장 창을 띄운다
        try {
          const name = path.basename(String(m.name || "파일")).replace(/[\\/:*?"<>|]/g, "_");
          const to = await vscode.window.showSaveDialog({ defaultUri: vscode.Uri.joinPath(uri, "..", name), saveLabel: "저장" });
          if (!to) { w.postMessage({ type: "saveAsDone", id: m.id, ok: false }); return; }
          await vscode.workspace.fs.writeFile(to, toBytes(m.bytes));
          log(`따로 저장 ${to.fsPath}`);
          w.postMessage({ type: "saveAsDone", id: m.id, ok: true, path: to.fsPath });
          vscode.window.showInformationMessage(`저장했습니다: ${path.basename(to.path)}`);
        } catch (e) { vscode.window.showErrorMessage(`저장 실패: ${e.message}`); w.postMessage({ type: "saveAsDone", id: m.id, ok: false, error: e.message }); }
      } else if (m.type === "exportPdf") {
        // 인쇄·PDF 내보내기: 웹뷰가 만든 PDF 를 문서 옆(이름.pdf)에 저장하고 PDF 화면으로 연다
        try {
          const def = vscode.Uri.joinPath(uri, "..", path.basename(uri.path).replace(/\.[^.]+$/, "") + ".pdf");
          const to = await vscode.window.showSaveDialog({ defaultUri: def, filters: { PDF: ["pdf"] }, saveLabel: "PDF 저장" });
          if (!to) { w.postMessage({ type: "exportPdfDone", ok: false }); return; }
          await vscode.workspace.fs.writeFile(to, toBytes(m.bytes));
          log(`PDF 저장 ${to.fsPath} ${toBytes(m.bytes).length}B`);
          w.postMessage({ type: "exportPdfDone", ok: true, path: to.fsPath });
          const pick = await vscode.window.showInformationMessage(`PDF 로 저장했습니다: ${path.basename(to.path)} — 인쇄는 PDF 를 연 뒤 인쇄 단추(또는 내려받아 PC 에서 인쇄)`, "PDF 열기", "내려받기");
          if (pick === "PDF 열기") vscode.commands.executeCommand("vscode.openWith", to, VIEW);
          else if (pick === "내려받기") vscode.commands.executeCommand("explorer.download", to).then(undefined, () => vscode.commands.executeCommand("revealInExplorer", to));
        } catch (e) { log(`PDF 저장 실패 ${e.stack || e}`); vscode.window.showErrorMessage(`PDF 저장 실패: ${e.message}`); w.postMessage({ type: "exportPdfDone", ok: false, error: e.message }); }
      }
    });
  }

  html(panel, uri) {
    const draw = async () => {
      const base = panel.webview.asWebviewUri(vscode.Uri.joinPath(uri, "..")).toString() + "/";
      let html = Buffer.from(await vscode.workspace.fs.readFile(uri)).toString("utf8");
      const tag = `<base href="${base}">`;
      panel.webview.html = /<head[^>]*>/i.test(html) ? html.replace(/<head[^>]*>/i, (m) => m + tag) : tag + html;
    };
    draw();
    const watch = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(vscode.Uri.joinPath(uri, ".."), path.basename(uri.path)));
    watch.onDidChange(draw);
    panel.onDidDispose(() => watch.dispose());
  }

  bytesFrom(doc) {
    const panel = this.panels.get(doc.uri.toString());
    if (!panel) return Promise.reject(new Error("편집 창이 닫혀 있습니다"));
    const id = ++this.seq;
    return new Promise((ok, no) => {
      this.waits.set(id, { ok, no });
      panel.webview.postMessage({ type: "getBytes", id });
      setTimeout(() => { if (this.waits.delete(id)) no(new Error("저장할 내용을 받지 못했습니다(120초)")); }, 120000);
    });
  }

  async saveCustomDocument(doc) { await this.saveCustomDocumentAs(doc, doc.uri); }
  async saveCustomDocumentAs(doc, dest) {
    // 변환해서 연 형식(.doc·.odt·.ppt·.odp·.ods)은 같은 이름으로 쓸 수 없다(편집기가 만드는 건 docx·pptx·xlsx)
    // → 원본은 그대로 두고 옆에 새 형식 파일로 저장한다. 처음 한 번 저장 창, 그 뒤로는 같은 파일에.
    const ext = path.extname(dest.path).slice(1).toLowerCase(), to = CONVERT_TO[ext];
    if (to) {
      if (dest.toString() === doc.uri.toString() && doc._convTarget) dest = doc._convTarget;
      else {
        const def = vscode.Uri.joinPath(dest, "..", path.basename(dest.path).replace(/\.[^.]+$/, "") + "." + to);
        const pick = await vscode.window.showSaveDialog({ defaultUri: def, filters: { [to.toUpperCase()]: [to] }, saveLabel: "저장",
          title: `.${ext} 는 옛 형식이라 원본은 그대로 두고 .${to} 로 저장합니다` });
        if (!pick) throw new Error("저장을 취소했습니다");
        dest = path.extname(pick.path).toLowerCase() === "." + to ? pick : pick.with({ path: pick.path + "." + to });
        doc._convTarget = dest;
      }
    }
    const bytes = await this.bytesFrom(doc);
    doc._saving = true;
    try { await vscode.workspace.fs.writeFile(dest, bytes); } finally { setTimeout(() => { doc._saving = false; }, 800); }
    doc._dirty = false;
    this.panels.get(doc.uri.toString())?.webview.postMessage({ type: "saved" });
    if (to) {
      log(`변환 저장 ${doc.uri.fsPath} → ${dest.fsPath}`);
      vscode.window.showInformationMessage(`${path.basename(dest.path)} 로 저장했습니다(원본 ${path.basename(doc.uri.path)} 는 그대로).`, "새 파일 열기")
        .then((a) => { if (a) vscode.commands.executeCommand("vscode.openWith", dest, VIEW); });
    }
  }
  async revertCustomDocument(doc) { await doc._reload?.(); }
  async backupCustomDocument(doc, ctx) {
    const bytes = await this.bytesFrom(doc);
    await vscode.workspace.fs.writeFile(ctx.destination, bytes);
    return { id: ctx.destination.toString(), delete: () => vscode.workspace.fs.delete(ctx.destination).then(() => {}, () => {}) };
  }
}

// pdf.js 뷰어 페이지를 웹뷰용으로 고친다(시험에서도 같은 함수를 쓴다)
function pdfHtml(html, cs, base, bridge, viewOnly, theme) {
      html = html.replace(/<meta\s+http-equiv="Content-Security-Policy"[\s\S]*?>/i,
    `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src ${cs} 'wasm-unsafe-eval' blob:; ` +
    `worker-src ${cs} blob:; style-src ${cs} 'unsafe-inline'; img-src ${cs} blob: data:; media-src ${cs} blob:; ` +
    `font-src ${cs} data:; connect-src ${cs} blob: data:; base-uri ${cs}; form-action 'none';">`);
  html = html.replace(/<head>/i, `<head><base href="${base}">${viewOnly ? '<meta name="fx-view" content="1">' : ""}` +
    `<meta name="fx-theme" content="${JSON.stringify(theme || {}).replace(/"/g, "&quot;")}"><script src="${bridge}"></script>` +
    // 한장 뷰어: 주석·펜·서명 도구를 숨긴다(보기 전용)
    (viewOnly ? `<style>#editorModeButtons,#editorModeSeparator{display:none!important}</style>` : "") +
    `<style>#openFile,#secondaryOpenFile,#downloadButton,#secondaryDownload,#viewBookmark,#secondaryViewBookmark{display:none!important}` +
    // VS Code 가 웹뷰마다 넣는 기본 body 여백(좌우 20px) 때문에 폭 100% 인 뷰어가 늘 가로로 넘쳤다
    `html,body{padding:0!important;margin:0!important;overflow:hidden!important}` +
    // 공통 디자인: 밝을 땐 다른 형식과 같은 오피스풍 도구 줄, 어두울 땐(html.fx-dark) pdf.js 어두운 색 + VS Code 색 + PDF 강조색 줄
    `html.fx-dark{color-scheme:dark!important}html.fx-vsdark{--body-bg-color:var(--vscode-editor-background)!important;--toolbar-bg-color:var(--vscode-editorWidget-background)!important;` +
    `--sidebar-toolbar-bg-color:var(--vscode-sideBar-background)!important;--main-color:var(--vscode-foreground)!important;--field-bg-color:var(--vscode-input-background)!important;--doorhanger-bg-color:var(--vscode-menu-background)!important}` +
    `html.fx-dark .pdfViewer .page{box-shadow:0 0 0 1px rgba(255,255,255,.08)}` +
    `html:not(.fx-dark){color-scheme:light!important;--body-bg-color:#e8eaed!important;--toolbar-bg-color:#f8f9fa!important;--toolbar-border-color:#dadce0!important;` +
    `--sidebar-toolbar-bg-color:#f1f3f4!important;--main-color:#202124!important;--field-bg-color:#fff!important;--doorhanger-bg-color:#fff!important}` +
    `#toolbarContainer{border-top:3px solid #c5221f}body{font-family:"Segoe UI","Malgun Gothic","맑은 고딕","Noto Sans KR",sans-serif!important}` +
    // 다른 형식(hwp·docx…)의 도구 줄과 같은 모양: 종류 표시 · 둥근 4px 단추 · 흰 입력 칸
    `#toolbarContainer,#toolbarViewer{height:44px!important}#toolbarViewer{align-items:center!important}#toolbarContainer{border-bottom:1px solid var(--toolbar-border-color)!important;box-shadow:none!important}` +
    `#toolbarViewerLeft,#toolbarViewerRight,#toolbarViewerMiddle{align-items:center!important}` +
    `#fxKind{display:inline-flex;align-items:center;height:22px;padding:0 8px;margin:0 8px 0 4px;border-radius:4px;background:#c5221f;color:#fff;font:700 11px/1 "Segoe UI","Malgun Gothic",sans-serif;letter-spacing:.5px;flex:none}` +
    `html.fx-dark #fxKind{background:#e3534f}` +
    `.toolbarButton,.dropdownToolbarButton{border-radius:4px!important}.toolbarButton:hover,.toolbarButton:focus-visible{background-color:var(--fx-hover)!important}` +
    `.toolbarField,#pageNumber,.dropdownToolbarButton>select,#scaleSelect{height:28px!important;border:1px solid var(--fx-field-line)!important;border-radius:4px!important;background-color:var(--fx-field)!important;color:var(--main-color)!important;font:13px "Segoe UI","Malgun Gothic",sans-serif!important;box-shadow:none!important;box-sizing:border-box!important;padding-block:0!important;margin-block:0!important}` +
    `.dropdownToolbarButton{background:none!important;height:28px!important;border:0!important}.dropdownToolbarButton>select{padding-inline:8px 22px!important}` +
    // 「종이 밝게/어둡게」: 도구 줄 맨 오른쪽 알약 단추 — 다른 형식(app.css)과 같은 색
    `.fxPaperBtn{height:24px;padding:0 12px;margin:0 4px 0 8px;border:0;border-radius:12px;font:600 12px/24px "Segoe UI","Malgun Gothic",sans-serif;cursor:pointer;white-space:nowrap;flex:none;box-shadow:0 1px 3px rgba(0,0,0,.45);align-self:center}.fxPaperBtn[hidden]{display:none}` +
    `.fxPaperBtn[data-paper="1"]{background:#f2c14e;color:#1f1f1f}.fxPaperBtn[data-paper="1"]:hover{background:#f7d272}.fxPaperBtn[data-paper="0"]{background:#5b6ee1;color:#fff}.fxPaperBtn[data-paper="0"]:hover{background:#7082ea}` +
    `html:not(.fx-dark){--fx-hover:#e8eaed;--fx-field:#fff;--fx-field-line:#dadce0}` +
    `html.fx-dark{--fx-hover:#37373d;--fx-field:#313131;--fx-field-line:#3c3c3c}` +
    `html.fx-dark:not(.fx-vsdark){--body-bg-color:#1f1f1f!important;--toolbar-bg-color:#252526!important;--toolbar-border-color:#3c3c3c!important;--main-color:#cccccc!important;--field-bg-color:#313131!important;--sidebar-toolbar-bg-color:#252526!important;--doorhanger-bg-color:#252526!important}` +
    `html.fx-vsdark{--fx-hover:var(--vscode-toolbar-hoverBackground);--fx-field:var(--vscode-input-background);--fx-field-line:var(--vscode-input-border,var(--vscode-widget-border,#3c3c3c));--toolbar-border-color:var(--vscode-widget-border,#2b2b2b)!important}` +
    `html.fx-dark #toolbarContainer{border-top-color:#e3534f}</style>`);
  return html;
}

function toBytes(b) {
  if (b instanceof Uint8Array) return b;
  if (b instanceof ArrayBuffer) return new Uint8Array(b);
  if (b && b.buffer instanceof ArrayBuffer) return new Uint8Array(b.buffer, b.byteOffset, b.byteLength);
  return Uint8Array.from(Object.values(b || {}));
}

let aiSvc = null, provider = null;
// 열 때 웹뷰가 새 형식으로 바꿔 여는 옛·개방형 형식 → 저장할 형식
const CONVERT_TO = { doc: "docx", dot: "docx", odt: "docx", ott: "docx", fodt: "docx", ppt: "pptx", pot: "pptx", pps: "pptx", odp: "pptx", otp: "pptx", fodp: "pptx" };   // ods 는 그 자리에 ods 로 저장(app.js)
// 화면 밝기 설정: mode = auto(VS Code 테마 따라감) | light | dark, paper = 어두울 때 종이도 어둡게
// dark = 지금 어둡게 그릴지, vsDark = VS Code 테마가 어두운지(그러면 VS Code 색을 그대로 빌려 쓴다)
function themeCfg() {
  const c = vscode.workspace.getConfiguration(NS), mode = c.get("theme", "auto"), k = vscode.window.activeColorTheme.kind;
  const vsDark = k === vscode.ColorThemeKind.Dark || k === vscode.ColorThemeKind.HighContrast;
  return { mode, dark: mode === "dark" || (mode === "auto" && vsDark), vsDark, paper: c.get("darkPaper", true) };
}
function activate(ctx) {
  VIEWER = ctx.extension.packageJSON.name === "hanjang-viewer"; NS = VIEWER ? "hanjangViewer" : "hanjang"; VIEW = NS + (VIEWER ? ".viewer" : ".editor");
  const ICONS = VIEWER ? "hanjang-viewer-icons" : "hanjang-icons";
  // 문서 형식 아이콘을 통일한 「한장 아이콘」 테마를 처음 한 번만 켠다(사용자가 다른 테마로 바꾸면 다시 건드리지 않음)
  if (!ctx.globalState.get("editorIconThemeApplied")) {
    const cfg = vscode.workspace.getConfiguration("workbench");
    const cur = cfg.get("iconTheme");
    if (!cur || cur === "vs-seti" || cur === "fraxgen-icons" || cur === "fraxgen-editor-icons") cfg.update("iconTheme", ICONS, vscode.ConfigurationTarget.Global).then(() => log("아이콘 테마 " + ICONS + " 켬"), (e) => log("아이콘 테마 실패 " + e));
    ctx.globalState.update("editorIconThemeApplied", true);
  }
  provider = new Provider(ctx);
  ctx.subscriptions.push(vscode.window.registerCustomEditorProvider(VIEW, provider, {
    webviewOptions: { retainContextWhenHidden: true },
    supportsMultipleEditorsPerDocument: false,
  }));
  // 밝게·어둡게 설정이 바뀌면 열린 문서 모두에 바로 알린다(VS Code 테마 바뀜은 웹뷰가 스스로 안다)
  const retheme = () => { const t = themeCfg(); for (const p of provider.panels.values()) p._retheme ? p._retheme(t) : p.webview.postMessage({ type: "theme", theme: t }); };
  ctx.subscriptions.push(vscode.workspace.onDidChangeConfiguration((e) => { if (e.affectsConfiguration(NS + ".theme") || e.affectsConfiguration(NS + ".darkPaper")) retheme(); }));
  ctx.subscriptions.push(vscode.window.onDidChangeActiveColorTheme(retheme));
  if (!VIEWER) registerEditOnly(ctx);
  registerSideBar(ctx);
  ctx.subscriptions.push(vscode.commands.registerCommand(NS + ".openAsText", (u) => {
    const tab = vscode.window.tabGroups.activeTabGroup.activeTab;
    const uri = (u && u.scheme ? u : null) || (tab && tab.input && tab.input.uri);
    if (uri) vscode.commands.executeCommand("vscode.openWith", uri, "default");
  }));
}

// 에디터에만: 새 문서 만들기 · AI 연결
function registerEditOnly(ctx) {
  // 새 문서 만들기 — 탐색기 폴더 우클릭 또는 명령 팔레트. 빈 틀(media/templates)을 복사해 바로 편집기로 연다.
  ctx.subscriptions.push(vscode.commands.registerCommand(NS + ".newDocument", async (u, kind) => {
    const KINDS = [
      { label: "$(file) 워드 문서", description: ".docx", ext: "docx", tpl: "blank.docx" },
      { label: "$(table) 엑셀 통합 문서", description: ".xlsx", ext: "xlsx", tpl: "blank.xlsx" },
      { label: "$(preview) 파워포인트 프레젠테이션", description: ".pptx", ext: "pptx", tpl: "blank.pptx" },
      { label: "$(file-text) 한글 문서", description: ".hwpx", ext: "hwpx", tpl: "blank.hwpx" },
      { label: "$(file-text) 한글 문서 (옛 형식)", description: ".hwp", ext: "hwp", tpl: "blank.hwp" },
      { label: "$(markdown) 마크다운", description: ".md", ext: "md", text: "# 제목\n\n" },
      { label: "$(list-flat) CSV", description: ".csv", ext: "csv", text: "" },
    ];
    const k = (typeof kind === "string" && KINDS.find((x) => x.ext === kind)) || await vscode.window.showQuickPick(KINDS, { placeHolder: "만들 문서 종류" });
    if (!k) return;
    let dir = u && u.scheme ? u : null;
    if (dir) { try { if ((await vscode.workspace.fs.stat(dir)).type !== vscode.FileType.Directory) dir = vscode.Uri.joinPath(dir, ".."); } catch { dir = null; } }
    if (!dir) dir = vscode.workspace.workspaceFolders && vscode.workspace.workspaceFolders[0] && vscode.workspace.workspaceFolders[0].uri;
    if (!dir) { vscode.window.showErrorMessage("폴더를 연 뒤에 만들 수 있습니다."); return; }
    let name = `새 문서.${k.ext}`, n = 1;
    const exists = async (nm) => { try { await vscode.workspace.fs.stat(vscode.Uri.joinPath(dir, nm)); return true; } catch { return false; } };
    while (await exists(name)) name = `새 문서 (${++n}).${k.ext}`;
    const typed = await vscode.window.showInputBox({ prompt: "파일 이름", value: name, valueSelection: [0, name.length - k.ext.length - 1] });
    if (!typed) return;
    const fname = typed.toLowerCase().endsWith("." + k.ext) ? typed : typed + "." + k.ext;
    const dest = vscode.Uri.joinPath(dir, fname);
    if (await exists(fname)) { vscode.window.showErrorMessage(`이미 있는 이름입니다: ${fname}`); return; }
    const bytes = k.tpl ? await vscode.workspace.fs.readFile(vscode.Uri.joinPath(ctx.extensionUri, "media", "templates", k.tpl)) : Buffer.from(k.text, "utf8");
    await vscode.workspace.fs.writeFile(dest, bytes);
    log(`새 문서 ${dest.toString()}`);
    await vscode.commands.executeCommand("vscode.openWith", dest, VIEW);
  }));
  aiSvc = require("./ai").registerAI(ctx, log);
  // 우클릭(웹뷰 기본 메뉴) · 명령 팔레트 「AI로 만들기…」 → 지금 보고 있는 문서 창에 열라고 알린다
  ctx.subscriptions.push(vscode.commands.registerCommand(NS + ".aiMake", () => {
    const p = provider && [...provider.panels.values()].find((x) => x.active);
    if (p) p.webview.postMessage({ type: "aiOpen" });
    else vscode.window.showInformationMessage("한장 에디터로 연 문서에서 쓰세요.");
  }));
}

// ── 왼쪽 바(활동 막대) 「한장」: 새 문서 · 최근 문서 · 이 폴더의 문서 ──
const DOC_EXTS = ["docx", "xlsx", "xlsm", "xls", "pptx", "hwp", "hwpx", "pdf", "csv", "md", "hwt", "doc", "docm", "dotx", "dotm", "odt", "ppt", "pptm", "potx", "ppsx", "odp", "xltx", "xltm", "ods", "tsv", "dot", "ott", "fodt", "pot", "pps", "otp", "fodp", "ots", "fods"];
const NEW_KINDS = [["docx", "워드 문서"], ["xlsx", "엑셀 통합 문서"], ["pptx", "파워포인트 프레젠테이션"], ["hwpx", "한글 문서"], ["hwp", "한글 문서 (옛 형식)"], ["md", "마크다운"], ["csv", "CSV"]];
const RECENT_KEY = "recentDocs", RECENT_MAX = 20;
let sideRefresh = { recent: () => {}, files: () => {} };
function noteRecent(ctx, uri) {
  if (uri.scheme === "untitled") return;
  const k = uri.toString(), list = (ctx.globalState.get(RECENT_KEY) || []).filter((x) => x !== k);
  list.unshift(k); ctx.globalState.update(RECENT_KEY, list.slice(0, RECENT_MAX)).then(() => sideRefresh.recent());
}
function docItem(uri, ctxValue) {
  const it = new vscode.TreeItem(uri, vscode.TreeItemCollapsibleState.None);   // resourceUri → 파일 아이콘 테마의 형식 아이콘
  const rel = vscode.workspace.asRelativePath(uri, true), dir = path.posix.dirname(rel);
  it.description = dir === "." ? "" : dir; it.tooltip = uri.scheme === "file" ? uri.fsPath : uri.toString();
  it.contextValue = ctxValue;
  it.command = { command: NS + ".openItem", title: "열기", arguments: [uri] };
  return it;
}
function registerSideBar(ctx) {
  const tree = (get) => { const ev = new vscode.EventEmitter(); return { p: { onDidChangeTreeData: ev.event, getTreeItem: (x) => x, getChildren: (x) => (x ? [] : get()) }, fire: () => ev.fire() }; };
  const nw = tree(() => NEW_KINDS.map(([ext, name]) => {
    const it = new vscode.TreeItem(name); it.description = "." + ext;
    it.resourceUri = vscode.Uri.file("/새 문서." + ext); it.iconPath = vscode.ThemeIcon.File;
    it.command = { command: NS + ".newDocument", title: "새 문서", arguments: [undefined, ext] };
    return it;
  }));
  const recent = tree(() => (ctx.globalState.get(RECENT_KEY) || []).map((s) => docItem(vscode.Uri.parse(s), "recent")));
  const files = tree(async () => {
    if (!vscode.workspace.workspaceFolders) return [];
    const found = await vscode.workspace.findFiles(`**/*.{${DOC_EXTS.join(",")}}`, "**/{node_modules,.git,.venv,venv,dist,build,out}/**", 500);
    return found.sort((a, b) => vscode.workspace.asRelativePath(a).localeCompare(vscode.workspace.asRelativePath(b), "ko")).map((u) => docItem(u, "file"));
  });
  sideRefresh = { recent: recent.fire, files: files.fire };
  ctx.subscriptions.push(
    ...(VIEWER ? [] : [vscode.window.registerTreeDataProvider(NS + ".new", nw.p)]),
    vscode.window.registerTreeDataProvider(NS + ".recent", recent.p),
    vscode.window.registerTreeDataProvider(NS + ".files", files.p),
    vscode.commands.registerCommand(NS + ".openItem", async (uri) => {
      try { await vscode.workspace.fs.stat(uri); }
      catch { vscode.window.showWarningMessage("파일이 없습니다(옮겨졌거나 지워짐). 최근 목록에서 뺍니다."); await ctx.globalState.update(RECENT_KEY, (ctx.globalState.get(RECENT_KEY) || []).filter((x) => x !== uri.toString())); recent.fire(); return; }
      vscode.commands.executeCommand("vscode.openWith", uri, VIEW);
    }),
    vscode.commands.registerCommand(NS + ".openFile", async () => {
      const r = await vscode.window.showOpenDialog({ canSelectMany: true, openLabel: "열기", filters: { "문서": DOC_EXTS, "모든 파일": ["*"] } });
      for (const u of r || []) await vscode.commands.executeCommand("vscode.openWith", u, VIEW);
    }),
    vscode.commands.registerCommand(NS + ".clearRecent", () => ctx.globalState.update(RECENT_KEY, []).then(recent.fire)),
    vscode.commands.registerCommand(NS + ".removeRecent", (it) => {
      const k = it && it.resourceUri && it.resourceUri.toString();
      ctx.globalState.update(RECENT_KEY, (ctx.globalState.get(RECENT_KEY) || []).filter((x) => x !== k)).then(recent.fire);
    }),
    vscode.commands.registerCommand(NS + ".refreshFiles", files.fire),
  );
  // 문서가 생기거나 지워지면 목록을 다시 그린다(한꺼번에 여러 개면 한 번만)
  let t = 0; const later = () => { clearTimeout(t); t = setTimeout(files.fire, 800); };
  const w = vscode.workspace.createFileSystemWatcher(`**/*.{${DOC_EXTS.join(",")}}`, false, true, false);
  ctx.subscriptions.push(w, w.onDidCreate(later), w.onDidDelete(later), vscode.workspace.onDidChangeWorkspaceFolders(later));
}

module.exports = { activate, deactivate() {}, pdfHtml };
