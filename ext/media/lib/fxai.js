// 한장 에디터 — 「AI로 만들기」 창(웹뷰 쪽, 모든 편집기 공용)
// 웹뷰는 인터넷을 쓰지 않는다: 요청은 확장으로 보내고(type:"ai"), 확장이 고른 AI 에 보낸 뒤 조각(aiDelta)을 돌려준다.
//
// 편집기는 이렇게 부른다(우클릭 메뉴 항목 하나):
//   FxAI.open({
//     kind: "text" | "table" | "cells" | "slide" | "markdown",  // 결과 모양(글 · 표(탭 구분) · 고른 표 칸 · 슬라이드 글 · 마크다운)
//     (표를 골랐을 때: kind "cells", selection = FxAI.tsv(고른 칸들), insert 는 FxAI.cellsOf(text) 를 고른 칸 왼쪽 위부터 채운다)
//     selection: () => "선택한 글" | "",           // 지금 선택(없으면 빈 글)
//     context: () => "문서 본문(일부여도 됨)",       // 참고용 문서 내용
//     insert: (text, { replace }) => void,         // 결과 넣기(replace=true 면 선택을 바꿈)
//   })
//   FxAI.menuLabel = "AI로 만들기…"  — 메뉴 글자를 통일
//   Fx.aiAdapter = () => adapter    — VS Code 단축키(Ctrl+Shift+A)·명령 팔레트·웹뷰 기본 우클릭이 이걸로 창을 연다
(function () {
  "use strict";
  if (window.FxAI) return;
  const vs = () => window.Fx && window.Fx.vscode;
  let seq = 0;
  const waits = new Map();   // id → { onDelta, ok, no }
  window.addEventListener("message", (e) => {
    const m = e.data || {};
    if (m.type !== "aiDelta" && m.type !== "aiReply") return;
    const w = waits.get(m.id); if (!w) return;
    if (m.type === "aiDelta") { w.onDelta && w.onDelta(m.text); return; }
    waits.delete(m.id);
    m.error ? w.no(Object.assign(new Error(m.error), { needSetup: !!m.needSetup })) : w.ok(m);
  });
  function call(op, args = {}, onDelta) {
    const id = "ai" + (++seq) + "-" + Date.now();
    return { id, done: new Promise((ok, no) => { waits.set(id, { ok, no, onDelta }); vs().postMessage({ type: "ai", op, id, ...args }); }) };
  }
  const req = (op, args) => call(op, args).done;

  const QUICK = [
    ["이어 쓰기", "선택한 글(없으면 문서 끝부분)에 자연스럽게 이어지는 내용을 써라."],
    ["다듬기", "선택한 글을 뜻은 그대로 두고 더 매끄럽고 분명하게 고쳐 써라."],
    ["요약", "선택한 글(없으면 문서 전체)을 핵심만 간결하게 요약하라."],
    ["공문서체", "선택한 글을 공공기관 제출용 문서 문체(개조식, '~함', '~임')로 바꿔라."],
    ["쉽게", "선택한 글을 누구나 이해하기 쉬운 말로 풀어 써라."],
    ["늘려 쓰기", "선택한 글의 내용을 근거와 예시를 더해 두 배 정도로 자세히 써라."],
    ["맞춤법", "선택한 글의 맞춤법·띄어쓰기·문법만 고쳐라. 내용은 바꾸지 마라."],
    ["영어로", "선택한 글을 자연스러운 영어로 번역하라."],
    ["한국어로", "선택한 글을 자연스러운 한국어로 번역하라."],
    ["표로", "선택한 글(없으면 문서 내용)을 표로 정리하라."],
    ["개요", "문서 주제에 맞는 목차·개요를 짜라."],
  ];
  const SYS = {
    base: "너는 문서 편집기 안에 있는 글쓰기 도우미다. 결과는 문서에 그대로 넣을 본문만 써라. 앞뒤 설명·인사·따옴표·코드 블록 표시는 쓰지 마라. 사용자가 언어를 정하지 않으면 문서와 같은 언어로 쓴다.",
    text: "문단은 빈 줄 하나로 나눈다. 마크다운 기호(#, **, ```)는 쓰지 마라. 목록이 필요하면 줄 앞에 '- ' 나 '1. ' 를 쓴다. 표를 만들라고 하면 한 줄에 한 행, 칸은 탭 문자로 나눈다.",
    table: "결과는 표 데이터로만 쓴다: 한 줄에 한 행, 칸은 탭 문자로 나눈다. 첫 줄은 머리글. 숫자 칸에는 단위 없이 숫자만. 계산이 필요하면 '=' 로 시작하는 엑셀 수식을 써도 된다.",
    cells: "고른 표 칸에 그대로 들어갈 결과다. 선택 첫 줄 [표 R행 × C열] 이 채울 칸의 모양이다: 빈 칸까지 모두 채워 정확히 R줄을 쓰고, 줄마다 탭 문자로 나눈 C칸을 쓴다(지시가 줄을 더 원하면 늘려도 된다). 결과 첫 줄은 선택 첫 행 자리에 들어가므로, 이미 글이 있는 칸(머리글 등)은 바꾸라는 지시가 없으면 그 글을 그대로 다시 쓴다. [표 …] 표시 줄은 결과에 쓰지 않는다. 칸 하나에 넣을 글이면 탭 없이 한 줄로 쓴다. 마크다운·코드 블록·수식 기호는 쓰지 마라.",
    markdown: "마크다운으로 쓴다: 제목은 #, 목록은 - 또는 1., 강조는 **, 표는 | 칸 | 문법. 전체를 코드 블록(```)으로 감싸지 마라.",
    slide: "슬라이드에 넣을 글이다. 짧은 문장·개조식으로 쓰고, 한 줄에 한 항목. 마크다운 기호는 쓰지 마라.",
  };
  const clean = (t) => t.replace(/^\s*```[a-z]*\n?/i, "").replace(/\n?```\s*$/, "").replace(/^\s+|\s+$/g, "");

  let css = false;
  function style() {
    if (css) return; css = true;
    const s = document.createElement("style");
    s.textContent = `
.fxai .fx-dlg{width:min(760px,94vw)} .fxai-body{display:flex;flex-direction:column;gap:8px;padding:0 16px 4px;overflow:auto}
.fxai-head{display:flex;align-items:center;gap:8px}.fxai-head .t{flex:1}
.fxai-model{display:flex;gap:6px;align-items:center;font-weight:400;font-size:12px;color:var(--fx-sub)} .fxai-model select{height:26px;max-width:220px}
.fxai-chips{display:flex;flex-wrap:wrap;gap:4px}.fxai-chips button{height:24px!important;border:1px solid var(--fx-line)!important;border-radius:12px!important;font-size:12px!important;padding:0 10px!important}
.fxai textarea{width:100%;box-sizing:border-box;font:13px/1.55 var(--fx-font);border:1px solid var(--fx-line);border-radius:6px;padding:8px;resize:vertical;color:var(--fx-text);background:var(--fx-field)}
.fxai textarea:focus{outline:2px solid var(--fx-accent);outline-offset:-1px}
.fxai-sel{font-size:12px;color:var(--fx-sub);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.fxai-out{min-height:180px;max-height:46vh}.fxai-out.busy{background:#fafbfc}
.fxai-foot{display:flex;gap:6px;align-items:center;padding:10px 16px;border-top:1px solid var(--fx-line)}.fxai-foot .sp{flex:1}
.fxai-msg{font-size:12px;color:var(--fx-sub)}.fxai-msg.err{color:#c5221f}
body.fx-dark .fxai-out.busy{background:var(--fx-head)} body.fx-dark .fxai-msg.err{color:#f28b82}
.fxai-opt{font-size:12px;color:var(--fx-sub);display:flex;align-items:center;gap:4px} .fxai-opt input{height:auto!important}`;
    document.head.append(s);
  }
  const E = (tag, cls, txt) => { const e = document.createElement(tag); if (cls) e.className = cls; if (txt != null) e.textContent = txt; return e; };
  const B = (txt, cls, fn) => { const b = E("button", "fx-btn " + (cls || ""), txt); b.type = "button"; b.onclick = fn; return b; };

  let openDlg = null;
  async function open(ad) {
    if (openDlg) openDlg.close();
    style();
    const kind = ad.kind || "text";
    const sel = (ad.selection && ad.selection()) || "";
    const back = E("div", "fx-dlg-back fxai"), dlg = E("div", "fx-dlg"); back.append(dlg);
    const head = E("div", "fx-dlg-head fxai-head"); head.append(E("span", "t", "AI로 만들기"));
    const mbox = E("div", "fxai-model"), provSel = E("select", "fx-select"), modelSel = E("select", "fx-select");
    mbox.append(provSel, modelSel, B("연결…", "", () => setup()));
    head.append(mbox);
    const body = E("div", "fxai-body");
    const chips = E("div", "fxai-chips");
    const ask = E("textarea"); ask.rows = 3; ask.placeholder = "무엇을 만들까요?  예) 이 사업의 기대효과를 3문단으로 써 줘 · 아래 내용을 표로 정리 (Ctrl+Enter 로 만들기)";
    for (const [n, p] of QUICK) chips.append(B(n, "", () => { ask.value = p; go(); }));
    const selInfo = E("div", "fxai-sel", sel ? `대상: 선택한 글 ${sel.length.toLocaleString()}자 — “${sel.slice(0, 80).replace(/\s+/g, " ")}${sel.length > 80 ? "…" : ""}”` : "선택한 글 없음 — 커서 자리에 넣습니다");
    const ctxOpt = E("label", "fxai-opt"); const ctxChk = E("input"); ctxChk.type = "checkbox"; ctxChk.checked = true; ctxOpt.append(ctxChk, document.createTextNode("문서 내용을 참고로 보냄"));
    const out = E("textarea", "fxai-out"); out.placeholder = "결과가 여기에 나옵니다. 넣기 전에 고칠 수 있습니다."; out.rows = 10;
    body.append(chips, ask, selInfo, ctxOpt, out);
    const foot = E("div", "fxai-foot"), msg = E("span", "fxai-msg");
    const bGo = B("만들기", "fx-primary", () => go()), bStop = B("멈추기", "", () => stop());
    const bIns = B(sel && ad.canReplace !== false ? "선택 바꾸기" : "넣기", "fx-primary", () => put(!!sel && ad.canReplace !== false));
    const bIns2 = B("커서 뒤에 넣기", "", () => put(false));
    const bCopy = B("복사", "", () => { navigator.clipboard && navigator.clipboard.writeText(out.value); msg.textContent = "복사했습니다"; });
    foot.append(msg, E("span", "sp"), bStop, bGo, bCopy, ...(sel && ad.canReplace !== false ? [bIns2] : []), bIns, B("닫기", "", () => close()));
    dlg.append(head, body, foot);
    document.body.append(back);
    const close = () => { stop(); back.remove(); document.removeEventListener("keydown", key, true); openDlg = null; };
    openDlg = { close };
    back.addEventListener("mousedown", (e) => { if (e.target === back) close(); });
    const key = (e) => {
      if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(); }
      else if (e.key === "Enter" && (e.ctrlKey || e.metaKey) && document.activeElement === ask) { e.preventDefault(); go(); }
    };
    document.addEventListener("keydown", key, true);
    // 키 입력이 뒤 편집기로 새지 않게
    for (const t of [ask, out]) t.addEventListener("keydown", (e) => e.stopPropagation());
    const busy = (b) => { bGo.disabled = b; bStop.style.display = b ? "" : "none"; bIns.disabled = bIns2.disabled = b || !out.value.trim(); out.classList.toggle("busy", b); };
    busy(false); out.oninput = () => busy(false);
    setTimeout(() => ask.focus(), 0);

    // 제공자·모델 고르기
    let state = null;
    async function refresh() {
      try { state = await req("state"); } catch (e) { msg.textContent = e.message; msg.className = "fxai-msg err"; return; }
      provSel.innerHTML = "";
      const ready = state.providers.filter((p) => p.ready);
      if (!ready.length) { provSel.append(new Option("연결된 AI 없음", "")); modelSel.style.display = "none"; msg.className = "fxai-msg"; msg.textContent = "「연결…」 또는 왼쪽 FraxGen 막대 → AI 연결에서 먼저 연결하세요."; return; }
      for (const p of ready) provSel.append(new Option(p.name, p.id));
      const cur = state.current && ready.find((p) => p.id === state.current.provider) ? state.current : { provider: ready[0].id, model: "" };
      provSel.value = cur.provider; await loadModels(cur.model);
    }
    async function loadModels(want) {
      modelSel.style.display = ""; modelSel.innerHTML = ""; modelSel.append(new Option("모델 불러오는 중…", want || ""));
      try {
        const r = await req("models", { provider: provSel.value });
        modelSel.innerHTML = "";
        for (const m of r.models) modelSel.append(new Option(m.name, m.id));
        if (want != null && r.models.some((m) => m.id === want)) modelSel.value = want;
        else if (want) { modelSel.append(new Option(want, want)); modelSel.value = want; }
        modelSel.style.display = r.models.length <= 1 && !want ? "none" : "";
      } catch (e) { modelSel.innerHTML = ""; modelSel.append(new Option(want || "(기본)", want || "")); msg.className = "fxai-msg err"; msg.textContent = "모델 목록: " + e.message; }
      use();
    }
    const use = () => provSel.value && req("use", { provider: provSel.value, model: modelSel.value }).catch(() => {});
    provSel.onchange = () => loadModels(""); modelSel.onchange = use;
    async function setup() { msg.className = "fxai-msg"; msg.textContent = "VS Code 창에서 연결을 마치세요…"; try { await req("setup", { provider: provSel.value || undefined }); } catch {} msg.textContent = ""; refresh(); }
    refresh();

    let run = null;
    function stop() { if (run) { vs().postMessage({ type: "ai", op: "stop", id: "stop-" + run.id, target: run.id }); run = null; busy(false); } }
    async function go() {
      const inst = ask.value.trim();
      if (!inst) { ask.focus(); msg.className = "fxai-msg err"; msg.textContent = "무엇을 만들지 적어 주세요."; return; }
      if (!provSel.value) { setup(); return; }
      stop();
      let doc = ""; if (ctxChk.checked && ad.context) { try { doc = ad.context() || ""; } catch {} }
      const MAX = 60000; if (doc.length > MAX) doc = doc.slice(0, MAX) + "\n…(뒤는 생략)";
      const prompt = (doc ? `[문서 내용 — 참고용]\n${doc}\n\n` : "") + (sel ? `[선택한 글 — 작업 대상]\n${sel}\n\n` : "") + `[지시]\n${inst}`;
      out.value = ""; msg.className = "fxai-msg"; msg.textContent = "만드는 중…"; busy(true);
      const c = call("gen", { provider: provSel.value, model: modelSel.value, system: SYS.base + "\n" + (SYS[kind] || SYS.text), prompt }, (t) => { out.value += t; out.scrollTop = out.scrollHeight; });
      run = c;
      try { const r = await c.done; if (run !== c) return; out.value = clean(out.value); msg.textContent = r.stopped ? "멈췄습니다" : `다 만들었습니다 (${out.value.length.toLocaleString()}자)`; }
      catch (e) { if (run !== c) return; msg.className = "fxai-msg err"; msg.textContent = e.message; if (e.needSetup) refresh(); }
      finally { if (run === c) { run = null; busy(false); } }
    }
    function put(replace) {
      const t = clean(out.value); if (!t) return;
      try { ad.insert(t, { replace }); close(); }
      catch (e) { msg.className = "fxai-msg err"; msg.textContent = "넣지 못했습니다: " + (e.message || e); }
    }
  }
  // 탭으로 나뉜 결과 → 2차원 배열(표 넣기용)
  const rows = (t) => t.split(/\r?\n/).filter((l) => l.trim()).map((l) => l.split("\t"));
  // 표 칸들(2차원 배열) → 탭 구분 글(AI 에 「선택」으로 보낼 때). 칸 안 줄바꿈·탭은 빈칸으로
  // 첫 줄에 [표 R행 × C열] 을 붙인다 — 빈 표면 탭만 남아 AI 가 모양을 모르고 몇 칸만 채웠다(12-17)
  const tsv = (rs) => { const C = Math.max(0, ...rs.map((r) => r.length)); return (rs.length * C > 1 ? `[표 ${rs.length}행 × ${C}열]\n` : "") + rs.map((r) => Array.from({ length: C }, (_, j) => String(r[j] == null ? "" : r[j]).replace(/[\t\r\n]+/g, " ").trim()).join("\t")).join("\n"); };
  // 표를 골랐을 때 공용 규칙: AI 결과가 탭 구분이면 그 칸들(rows), 아니면 줄마다 한 칸씩 아래로(rows = [[줄1],[줄2]…])
  const cellsOf = (t) => { const r = rows(String(t || "").split(/\r?\n/).filter((l) => !/^\s*\[표 \d+행 × \d+열\]\s*$/.test(l)).join("\n")); return r.some((x) => x.length > 1) ? r : r.map((x) => [x.join(" ")]); };
  window.FxAI = { open, rows, tsv, cellsOf, menuLabel: "AI로 만들기…", QUICK };
})();
