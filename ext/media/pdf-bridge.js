// pdf.js 전체 뷰어 ↔ VS Code 연결: 파일 받기, 주석·펜·서명 편집 표시(dirty), 저장할 바이트 돌려주기.
(function () {
  const vscode = acquireVsCodeApi();
  const T0 = Date.now();
  const L = (msg) => { try { vscode.postMessage({ type: "log", msg: `+${Date.now() - T0}ms ${msg}` }); } catch {} };
  window.addEventListener("error", (e) => L(`window.error ${e.message} @${e.filename}:${e.lineno}`));
  window.addEventListener("unhandledrejection", (e) => L(`unhandled ${e.reason && (e.reason.stack || e.reason.message) || e.reason}`));
  for (const k of ["error", "warn"]) { const f = console[k].bind(console); console[k] = (...a) => { L(`console.${k} ${a.map((x) => x && x.stack || x && x.message || String(x)).join(" ").slice(0, 600)}`); f(...a); }; }
  document.addEventListener("securitypolicyviolation", (e) => L(`CSP 막힘 ${e.violatedDirective} ${e.blockedURI}`));
  L(`bridge 시작 base=${document.baseURI}`);
  // 화면에도 실패 이유를 보여 준다
  function showFail(text) {
    const d = document.createElement("pre");
    d.style.cssText = "position:fixed;left:16px;right:16px;bottom:16px;z-index:99999;max-height:40vh;overflow:auto;background:#2a1f1f;color:#f0d0c0;border:1px solid #a86;padding:12px;font:12px/1.5 monospace;white-space:pre-wrap";
    d.textContent = text; document.body.append(d);
  }
  // 밝게·어둡게: 확장이 <meta name="fx-theme"> 로 처음 값을, 바뀌면 {type:"theme"} 을 보낸다.
  // 어두운 종이는 pdf.js 의 pageColors(글·선만 바꾸고 그림은 원래 색)로 그린다 — 처음 열 때만 정해지므로 바뀌면 확장이 화면을 다시 만든다.
  let TH = {}; try { TH = JSON.parse(document.querySelector('meta[name="fx-theme"]').content || "{}"); } catch {}
  const applyTheme = (t) => {
    TH = t || TH; const r = document.documentElement.classList; r.toggle("fx-dark", !!TH.dark); r.toggle("fx-vsdark", !!(TH.dark && TH.vsDark));
    const b = document.getElementById("fxPaperBtn");
    if (b) { b.hidden = !TH.dark; b.dataset.paper = TH.paper ? "1" : "0"; b.textContent = TH.paper ? "☀ 화이트 테마" : "☾ 다크 테마"; b.title = TH.paper ? "화이트 테마 — 문서를 원래(흰) 색으로 봅니다" : "다크 테마 — 문서도 어둡게 봅니다"; }
  };
  // 다른 형식과 같은 도구 줄 모양: 왼쪽 「PDF」 표시, 어두울 때 오른쪽에 「종이 밝게/어둡게」
  function addChrome() {
    const left = document.getElementById("toolbarViewerLeft"), right = document.getElementById("toolbarViewerRight");
    if (left && !document.getElementById("fxKind")) { const k = document.createElement("span"); k.id = "fxKind"; k.textContent = "PDF"; left.prepend(k); }
    if (right && !document.getElementById("fxPaperBtn")) {
      const b = document.createElement("button"); b.id = "fxPaperBtn"; b.type = "button"; b.className = "fxPaperBtn";
      b.onclick = () => { b.disabled = true; vscode.postMessage({ type: "darkPaper", on: !TH.paper }); setTimeout(() => { b.disabled = false; }, 1500); };
      right.append(b);
    }
    applyTheme(TH);
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", addChrome); else addChrome();
  applyTheme(TH);
  let dirtySent = false, workerReady = Promise.resolve();
  // 웹뷰 리소스는 다른 origin 이라 Worker 를 바로 못 띄운다 → 스크립트를 fetch 로 받아 blob 으로 띄운다.
  // (예전엔 동기 XHR 이었는데, 실제 VS Code 에서는 서비스워커를 안 거쳐 엉뚱한 응답을 받고 워커가 멈춰 0쪽으로 나왔다.)
  // 워커 옵션은 open() 때 읽히므로 비동기로 준비해도 된다. 실패하면 pdf.js 가 메인 스레드(가짜 워커)로 처리한다.
  async function makeWorker() {
    try {
      const src = new URL("../build/pdf.worker.mjs", document.baseURI).href;
      const r = await fetch(src);
      const text = r.ok ? await r.text() : "";
      L(`worker fetch ${r.status} ${text.length}자`);
      if (!text.includes("pdfjsVersion")) throw new Error("worker 응답 이상 " + r.status);
      const url = URL.createObjectURL(new Blob([text], { type: "text/javascript" }));
      const wk = new Worker(url, { type: "module" });
      // 워커가 실제로 살아나는지(첫 메시지 "ready") 5초 안에 확인. 안 오면 버리고 메인 스레드로.
      const alive = await new Promise((res) => {
        const t = setTimeout(() => res(false), 5000);
        wk.addEventListener("message", () => { clearTimeout(t); res(true); }, { once: true });
        wk.addEventListener("error", () => { clearTimeout(t); res(false); }, { once: true });
      });
      if (!alive) { wk.terminate(); throw new Error("worker 응답 없음"); }
      L("worker 준비됨(blob)");
      window.PDFViewerApplicationOptions.set("workerPort", wk);
    } catch (e) { console.warn("pdf worker blob 실패 — 메인 스레드로 처리", e); }
  }
  // 확장에서 온 바이트를 새 버퍼로 복사(뷰·평범한 객체·배열로 와도 됨). pdf.js 가 버퍼를 워커로 넘겨 버리므로 항상 복사본.
  function toBytes(b) {
    if (b instanceof ArrayBuffer) return new Uint8Array(b.slice(0));
    if (ArrayBuffer.isView(b)) return new Uint8Array(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength));
    if (typeof b === "string") return Uint8Array.from(atob(b), (c) => c.charCodeAt(0));
    return Uint8Array.from(Array.isArray(b) ? b : Object.values(b || {}));
  }
  async function openBytes(A, data) {
    await workerReady;
    L(`open 시작 ${data.length}B 머리=${String.fromCharCode(...data.slice(0, 5))}`);
    const watch = setTimeout(() => { if (!A.pagesCount) { L("12초 지나도 0쪽"); showFail("PDF 를 12초 안에 열지 못했습니다. 기록: ~/.cache/hanjang.log"); } }, 12000);
    try { await A.open({ data }); } finally { clearTimeout(watch); }
    L(`open 끝 doc=${!!A.pdfDocument} pages=${A.pagesCount}`);
    if (!A.pdfDocument || !A.pagesCount)
      throw new Error(`PDF 를 열지 못했습니다 (${data.length} 바이트, 머리 ${String.fromCharCode(...data.slice(0, 5))})`);
  }
  document.addEventListener("webviewerloaded", () => {
    const o = window.PDFViewerApplicationOptions;
    o.set("defaultUrl", "");
    o.set("disablePreferences", true);
    o.set("disableHistory", true);
    o.set("isEvalSupported", false);
    o.set("enableScripting", false);
    o.set("localeProperties", { lang: "ko" });
    // 한장 뷰어(보기 전용): 주석 편집 끄기 · 입력 칸은 그려만 둔다
    if (document.querySelector('meta[name="fx-view"]')) { o.set("annotationEditorMode", -1); o.set("annotationMode", 1); }
    if (TH.dark && TH.paper) { o.set("forcePageColors", true); o.set("pageColorsBackground", "#282828"); o.set("pageColorsForeground", "#d4d4d4"); }
    workerReady = makeWorker();
  });
  async function app() {
    while (!window.PDFViewerApplication) await new Promise((r) => setTimeout(r, 50));
    await window.PDFViewerApplication.initializedPromise;
    return window.PDFViewerApplication;
  }
  window.addEventListener("message", async (e) => {
    const m = e.data || {};
    const A = await app();
    try {
      if (m.type === "theme") { applyTheme(m.theme); return; }
      if (m.type === "load") {
        const b = m.bytes;
        L(`load 받음 형=${Object.prototype.toString.call(b)} 길이=${b && (b.byteLength ?? b.length)}`);
        dirtySent = false;
        let data = null;
        if (m.src) {
          try { const r = await fetch(m.src); if (!r.ok) throw new Error("HTTP " + r.status); data = new Uint8Array(await r.arrayBuffer()); L(`주소로 읽음 ${data.length}B`); }
          catch (err) { L(`주소로 못 읽음 ${m.src} ${err && err.message || err}`); }
        }
        await openBytes(A, data || toBytes(m.bytes));
      } else if (m.type === "getBytes") {
        const data = await A.pdfDocument.saveDocument();
        vscode.postMessage({ type: "bytes", id: m.id, bytes: data });
      } else if (m.type === "saved") {
        A.pdfDocument?.annotationStorage.resetModified();
        dirtySent = false;
      }
    } catch (err) {
      L(`실패 ${m.type}: ${err && (err.stack || err.message) || err}`);
      if (m.type === "load") showFail(`PDF 열기 실패: ${err && err.message || err}`);
      vscode.postMessage({ type: m.type === "getBytes" ? "bytes" : "error", id: m.id, error: String(err && err.message || err) });
    }
  });
  setInterval(() => {
    const A = window.PDFViewerApplication;
    if (A && A._annotationStorageModified && !dirtySent && !document.querySelector('meta[name="fx-view"]')) { dirtySent = true; vscode.postMessage({ type: "dirty" }); }
  }, 400);
  let gotLoad = false;
  window.addEventListener("message", (e) => { if ((e.data || {}).type === "load") gotLoad = true; });
  setTimeout(() => { if (!gotLoad) { L(`12초 동안 load 못 받음 app=${!!window.PDFViewerApplication} init=${window.PDFViewerApplication?.initialized}`); showFail("뷰어가 파일을 받지 못했습니다. 기록: ~/.cache/hanjang.log"); } }, 12000);
  app().then(() => { L("viewer 초기화 끝 → ready"); vscode.postMessage({ type: "ready" }); });
})();
