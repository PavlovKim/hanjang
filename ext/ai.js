// 한장 에디터 — AI 연결(확장 쪽)
// 웹뷰는 인터넷을 쓰지 않는다. AI 요청은 사용자가 「AI로 만들기」를 눌렀을 때만, 이 확장 호스트에서 고른 제공자로 보낸다.
//
// 로그인 두 갈래
//   웹 방식: GitHub Copilot(VS Code 언어 모델 API — 공식 허용 경로, Claude·GPT·Gemini·Grok 모델 고름)
//            Claude 로그인(Anthropic 공식 claude CLI 를 그대로 부름 — 로그인·토큰은 CLI 가 관리, 개인 용도)
//            Gemini 로그인(Google 공식 gemini CLI 를 그대로 부름)
//            ChatGPT 로그인(OpenAI 공식 codex CLI 가 로그인·호출을 직접 함 — 우리는 토큰을 만지지 않는다)
//   API 방식: 각 회사 API 키(VS Code 비밀 저장소에 보관)
// 구독 로그인 토큰을 꺼내 우리가 직접 API 를 부르는 방식은 약관 위반(계정 정지 사유)이라 넣지 않는다.
"use strict";
const vscode = require("vscode");
const os = require("os"), fs = require("fs"), path = require("path");
const { spawn, execFile } = require("child_process");

const P = {
  copilot:    { name: "GitHub Copilot", kind: "web", detail: "GitHub 로그인 · Claude·GPT·Gemini·Grok 모델 선택" },
  claudecli:  { name: "Claude 로그인 (claude CLI)", kind: "web", detail: "claude.ai 계정 로그인 · Anthropic 공식 Claude Code CLI · 개인 용도" },
  geminicli:  { name: "Gemini 로그인 (gemini CLI)", kind: "web", detail: "Google 계정 로그인 · Google 공식 Gemini CLI · 개인 용도" },
  codex:      { name: "ChatGPT 로그인 (codex)", kind: "web", detail: "ChatGPT 계정 로그인 · OpenAI 공식 codex CLI" },
  anthropic:  { name: "Claude (Anthropic API)", kind: "api", keyUrl: "https://console.anthropic.com/settings/keys", prefer: [/^claude-opus-5-5$/, /^claude-sonnet-5-5$/, /^claude-opus/, /^claude-sonnet/] },
  openai:     { name: "GPT (OpenAI API)", kind: "api", base: "https://api.openai.com/v1", compat: true, keyUrl: "https://platform.openai.com/api-keys",
                keep: /^(gpt|o\d|chatgpt)/, drop: /(audio|realtime|tts|transcribe|image|search|embedding|moderation|instruct|codex)/, prefer: [/^gpt-\d+(\.\d+)?$/, /^gpt-/] },
  gemini:     { name: "Gemini (Google AI Studio API)", kind: "api", base: "https://generativelanguage.googleapis.com/v1beta", keyUrl: "https://aistudio.google.com/apikey",
                drop: /(embedding|image|tts|aqa|imagen|veo|live|native-audio)/, prefer: [/^gemini-\d+(\.\d+)?-pro$/, /^gemini-\d+(\.\d+)?-flash$/, /^gemini/] },
  xai:        { name: "Grok (xAI API)", kind: "api", base: "https://api.x.ai/v1", compat: true, keyUrl: "https://console.x.ai", keep: /grok/, drop: /(image|vision-only)/, prefer: [/^grok-\d+$/, /^grok/] },
  openrouter: { name: "OpenRouter (여러 회사 모델)", kind: "api", base: "https://openrouter.ai/api/v1", compat: true, keyUrl: "https://openrouter.ai/keys" },
  deepseek:   { name: "DeepSeek API", kind: "api", base: "https://api.deepseek.com/v1", compat: true, keyUrl: "https://platform.deepseek.com/api_keys" },
  mistral:    { name: "Mistral API", kind: "api", base: "https://api.mistral.ai/v1", compat: true, keyUrl: "https://console.mistral.ai/api-keys" },
  custom:     { name: "사용자 지정 (OpenAI 호환 주소)", kind: "api", compat: true, detail: "사내·로컬 LLM 서버 등 (/v1/chat/completions)" },
};
const ORDER = Object.keys(P);
// 거절(refusal) 때 서버가 다른 모델로 이어 주는 기능을 켤 Claude 모델
const FALLBACK_MODELS = /^claude-(fable-5-2|fable-5-1|opus-5-5|opus-5|sonnet-5-5)$/;

class AI {
  constructor(ctx, log) {
    this.ctx = ctx; this.log = log || (() => {});
    this.runs = new Map();     // 요청 id → { abort() }
    this._ev = new vscode.EventEmitter(); this.onChange = this._ev.event;
  }
  get current() { return this.ctx.globalState.get("ai.current") || null; }   // { provider, model }
  async setCurrent(provider, model) { await this.ctx.globalState.update("ai.current", { provider, model }); this._ev.fire(); }
  key(id) { return this.ctx.secrets.get("ai.key." + id); }
  customBase() { return (this.ctx.globalState.get("ai.customBase") || "").replace(/\/+$/, ""); }

  async ready(id) {
    const p = P[id];
    if (id === "copilot") { try { return !!(vscode.lm && (await vscode.lm.selectChatModels()).length); } catch { return false; } }
    if (id === "codex") return new Promise((ok) => execFile("codex", ["login", "status"], { timeout: 8000 }, (e, so, se) => ok(!e && /logged in/i.test(String(so) + String(se)) && !/not logged in/i.test(String(so) + String(se)))));
    if (id === "claudecli") return new Promise((ok) => execFile("claude", ["auth", "status"], { timeout: 15000 }, (e, so) => { try { ok(!e && JSON.parse(String(so)).loggedIn === true); } catch { ok(false); } }));
    if (id === "geminicli") return geminiLoggedIn();
    if (id === "custom") return !!this.customBase();
    return p.kind === "api" ? !!(await this.key(id)) : false;
  }
  async states() { return Promise.all(ORDER.map(async (id) => ({ id, name: P[id].name, kind: P[id].kind, detail: P[id].detail || "", ready: await this.ready(id) }))); }

  // ── 모델 목록 ──
  async models(id) {
    const p = P[id];
    const pick = (ids) => {
      let l = [...new Set(ids)].filter((m) => (!p.keep || p.keep.test(m)) && (!p.drop || !p.drop.test(m)));
      const rank = (m) => { const i = (p.prefer || []).findIndex((r) => r.test(m)); return i < 0 ? 99 : i; };
      return l.sort((a, b) => rank(a) - rank(b) || b.localeCompare(a));
    };
    if (id === "copilot") {
      const ms = await vscode.lm.selectChatModels();
      return ms.map((m) => ({ id: m.id, name: m.name || m.id, detail: [m.vendor, m.family].filter(Boolean).join(" · ") }));
    }
    if (id === "claudecli") return [
      { id: "", name: "claude 기본 모델", detail: "Claude Code 설정을 따름" },
      ...["claude-opus-5-5", "claude-sonnet-5-5", "claude-haiku-5-5", "claude-fable-5-2"].map((x) => ({ id: x, name: x })),
    ];
    if (id === "geminicli") return [
      { id: "", name: "gemini 기본 모델", detail: "Gemini CLI 설정을 따름" },
      ...["gemini-2.5-pro", "gemini-2.5-flash"].map((x) => ({ id: x, name: x })),
    ];
    if (id === "codex") return [{ id: "", name: "codex 기본 모델", detail: "~/.codex/config.toml 설정을 따름" }];
    if (id === "anthropic") {
      const c = await this.claude(); const ids = [];
      for await (const m of c.models.list()) ids.push(m.id);
      return pick(ids).map((x) => ({ id: x, name: x }));
    }
    if (id === "gemini") {
      const r = await this.http(`${p.base}/models?pageSize=200`, { headers: { "x-goog-api-key": await this.key(id) } });
      const ids = (r.models || []).filter((m) => (m.supportedGenerationMethods || []).includes("generateContent")).map((m) => m.name.replace(/^models\//, ""));
      return pick(ids).map((x) => ({ id: x, name: x }));
    }
    const { base, headers } = await this.compat(id);
    const r = await this.http(`${base}/models`, { headers });
    return pick((r.data || r.models || []).map((m) => m.id || m.name)).map((x) => ({ id: x, name: x }));
  }

  async claude() {
    const A = require("./lib/anthropic.js"); const Anthropic = A.default || A.Anthropic || A;
    const k = await this.key("anthropic");
    return k ? new Anthropic({ apiKey: k }) : new Anthropic();   // 키가 없으면 SDK 가 ANTHROPIC_API_KEY · ant auth login 프로필을 찾는다
  }
  async compat(id) {
    const base = id === "custom" ? this.customBase() : P[id].base;
    const k = await this.key(id), headers = { "content-type": "application/json" };
    if (k) headers.authorization = "Bearer " + k;
    return { base, headers };
  }
  async http(url, opt = {}) {
    const r = await fetch(url, opt);
    const t = await r.text();
    if (!r.ok) throw new Error(errText(r.status, t));
    try { return JSON.parse(t); } catch { return {}; }
  }

  // ── 글 만들기(조각마다 onText) ──
  async generate({ provider, model, system, prompt }, onText, signal) {
    const id = provider;
    if (id === "anthropic") {
      const c = await this.claude();
      const body = { model, max_tokens: 64000, system, messages: [{ role: "user", content: prompt }] };
      const s = FALLBACK_MODELS.test(model)
        ? c.beta.messages.stream({ ...body, betas: ["server-side-fallback-2026-07-01"], fallbacks: "default" })
        : c.messages.stream(body);
      signal.onabort = () => s.abort();
      s.on("text", (t) => onText(t));
      const msg = await s.finalMessage();
      if (msg.stop_reason === "refusal") throw new Error("모델이 이 요청을 거절했습니다.");
      return;
    }
    if (id === "copilot") {
      const [m] = await vscode.lm.selectChatModels({ id: model });
      if (!m) throw new Error("Copilot 모델을 찾지 못했습니다: " + model);
      const cts = new vscode.CancellationTokenSource(); signal.onabort = () => cts.cancel();
      const res = await m.sendRequest([vscode.LanguageModelChatMessage.User(system + "\n\n---\n\n" + prompt)], { justification: "한장 에디터에서 문서 내용을 만듭니다." }, cts.token);
      for await (const t of res.text) onText(t);
      return;
    }
    if (id === "claudecli") return this.claudeRun(model, system, prompt, onText, signal);
    if (id === "geminicli") return this.geminiRun(model, system, prompt, onText, signal);
    if (id === "codex") return this.codexRun(model, system, prompt, onText, signal);
    if (id === "gemini") {
      const r = await fetch(`${P.gemini.base}/models/${encodeURIComponent(model)}:streamGenerateContent?alt=sse`, {
        method: "POST", signal, headers: { "content-type": "application/json", "x-goog-api-key": await this.key("gemini") },
        body: JSON.stringify({ systemInstruction: { parts: [{ text: system }] }, contents: [{ role: "user", parts: [{ text: prompt }] }] }),
      });
      if (!r.ok) throw new Error(errText(r.status, await r.text()));
      return sse(r, (j) => { const c = j.candidates && j.candidates[0]; if (c && c.content) for (const p of c.content.parts || []) if (p.text && !p.thought) onText(p.text); });
    }
    const { base, headers } = await this.compat(id);
    const r = await fetch(`${base}/chat/completions`, {
      method: "POST", signal, headers,
      body: JSON.stringify({ model, stream: true, messages: [{ role: "system", content: system }, { role: "user", content: prompt }] }),
    });
    if (!r.ok) throw new Error(errText(r.status, await r.text()));
    return sse(r, (j) => { const d = j.choices && j.choices[0] && j.choices[0].delta; if (d && d.content) onText(d.content); });
  }

  // claude CLI: 도구 없이(--tools "") 한 번 답하게 하고, stream-json 조각을 그대로 흘려 준다. 빈 임시 폴더에서 돌려 프로젝트 설정을 읽지 않게 한다.
  claudeRun(model, system, prompt, onText, signal) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "fxai-"));
    const args = ["-p", "--output-format", "stream-json", "--verbose", "--include-partial-messages", "--tools", "", "--strict-mcp-config", "--no-session-persistence", "--system-prompt", system, ...(model ? ["--model", model] : [])];
    return new Promise((ok, no) => {
      const ch = spawn("claude", args, { cwd: dir, stdio: ["pipe", "pipe", "pipe"] });
      let err = "", buf = "", got = false, fail = "";
      const done = (f) => { fs.rmSync(dir, { recursive: true, force: true }); f(); };
      ch.stderr.on("data", (d) => { err = (err + d).slice(-2000); });
      ch.stdout.on("data", (d) => {
        buf += d; let i;
        while ((i = buf.indexOf("\n")) >= 0) {
          const line = buf.slice(0, i); buf = buf.slice(i + 1);
          let j; try { j = JSON.parse(line); } catch { continue; }
          if (j.type === "stream_event" && j.event && j.event.type === "content_block_delta" && j.event.delta && j.event.delta.type === "text_delta") { got = true; onText(j.event.delta.text); }
          else if (j.type === "result") { if (j.is_error) fail = String(j.result || j.subtype || "오류"); else if (!got && j.result) onText(String(j.result)); }
        }
      });
      signal.onabort = () => { try { ch.kill("SIGTERM"); } catch {} };
      ch.on("error", (e) => done(() => no(new Error("claude 를 실행하지 못했습니다: " + e.message))));
      ch.on("close", (code) => done(() => {
        if (signal.aborted) return ok();
        if (fail || (code !== 0 && !got)) { const m = fail || err.trim().split("\n").slice(-3).join(" "); return no(new Error(/log ?in|auth|credential/i.test(m) ? "Claude 로그인이 필요합니다(AI 연결에서 로그인)." : "claude 실패: " + m)); }
        ok();
      }));
      ch.stdin.end(prompt);
    });
  }

  // gemini CLI: 머리 없는 모드(-p) + stream-json. 시스템 지시 옵션이 없어 본문 앞에 붙인다.
  geminiRun(model, system, prompt, onText, signal) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "fxai-"));
    const args = ["-p", "위 지시에 맞는 결과 글만 바로 써라. 도구·명령·파일은 쓰지 마라.", "-o", "stream-json", ...(model ? ["-m", model] : [])];
    return new Promise((ok, no) => {
      const ch = spawn("gemini", args, { cwd: dir, stdio: ["pipe", "pipe", "pipe"], env: { ...process.env, NO_BROWSER: "true" } });
      let err = "", buf = "", got = false, fail = "";
      const done = (f) => { fs.rmSync(dir, { recursive: true, force: true }); f(); };
      ch.stderr.on("data", (d) => { err = (err + d).slice(-2000); });
      ch.stdout.on("data", (d) => {
        buf += d; let i;
        while ((i = buf.indexOf("\n")) >= 0) {
          const line = buf.slice(0, i); buf = buf.slice(i + 1);
          let j; try { j = JSON.parse(line); } catch { continue; }
          if (j.type === "message" && j.role === "assistant" && typeof j.content === "string") { got = true; onText(j.content); }
          else if (j.type === "error") fail = String((j.error && j.error.message) || j.message || "오류");
          else if (j.type === "result" && j.status && j.status !== "success") fail = String((j.error && j.error.message) || j.status);
        }
      });
      signal.onabort = () => { try { ch.kill("SIGTERM"); } catch {} };
      ch.on("error", (e) => done(() => no(new Error("gemini 를 실행하지 못했습니다: " + e.message))));
      ch.on("close", (code) => done(() => {
        if (signal.aborted) return ok();
        if (fail || (code !== 0 && !got)) { const m = fail || err.trim().split("\n").slice(-3).join(" "); return no(new Error(/auth|log ?in|credential/i.test(m) ? "Gemini 로그인이 필요합니다(AI 연결에서 로그인)." : "gemini 실패: " + m)); }
        ok();
      }));
      ch.stdin.end(system + "\n\n---\n\n" + prompt);
    });
  }

  codexRun(model, system, prompt, onText, signal) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "fxai-")), out = path.join(dir, "answer.txt");
    const args = ["exec", "--skip-git-repo-check", "--ephemeral", "-s", "read-only", "--color", "never", "-o", out, ...(model ? ["-m", model] : []), "-"];
    return new Promise((ok, no) => {
      const ch = spawn("codex", args, { cwd: dir, stdio: ["pipe", "ignore", "pipe"] });
      let err = ""; ch.stderr.on("data", (d) => { err = (err + d).slice(-2000); });
      signal.onabort = () => { try { ch.kill("SIGTERM"); } catch {} };
      ch.on("error", (e) => no(new Error("codex 를 실행하지 못했습니다: " + e.message)));
      ch.on("close", (code) => {
        let txt = ""; try { txt = fs.readFileSync(out, "utf8"); } catch {}
        fs.rmSync(dir, { recursive: true, force: true });
        if (signal.aborted) return ok();
        if (code !== 0 && !txt) return no(new Error(/login|auth/i.test(err) ? "ChatGPT 로그인이 필요합니다(AI 연결에서 로그인)." : "codex 실패: " + err.trim().split("\n").slice(-3).join(" ")));
        onText(txt.trim()); ok();
      });
      ch.stdin.end("도구·명령·파일을 쓰지 말고, 아래 지시에 맞는 결과 글만 바로 써라.\n\n" + system + "\n\n---\n\n" + prompt);
    });
  }

  // ── 웹뷰 메시지 ──
  async onMessage(m, w) {
    const reply = (x) => w.postMessage({ type: "aiReply", id: m.id, ...x });
    try {
      if (m.op === "state") return reply({ current: this.current, providers: await this.states() });
      if (m.op === "models") return reply({ models: await this.models(m.provider) });
      if (m.op === "use") { await this.setCurrent(m.provider, m.model); return reply({ current: this.current }); }
      if (m.op === "setup") { await vscode.commands.executeCommand("hanjang.ai.setup", m.provider); return reply({ current: this.current, providers: await this.states() }); }
      if (m.op === "stop") { const r = this.runs.get(m.target); if (r) r.abort(); return reply({}); }
      if (m.op === "gen") {
        const cur = m.provider ? { provider: m.provider, model: m.model } : this.current;
        if (!cur) return reply({ error: "AI 가 연결되어 있지 않습니다. 왼쪽 한장 막대의 「AI 연결」에서 먼저 연결하세요.", needSetup: true });
        const ac = new AbortController(); this.runs.set(m.id, ac);
        this.log(`AI ${cur.provider}/${cur.model} 요청 ${m.prompt.length}자`);
        try {
          await this.generate({ ...cur, system: m.system, prompt: m.prompt }, (t) => w.postMessage({ type: "aiDelta", id: m.id, text: t }), ac.signal);
          return reply({ done: true, stopped: ac.signal.aborted });
        } catch (e) {
          if (ac.signal.aborted) return reply({ done: true, stopped: true });
          throw e;
        } finally { this.runs.delete(m.id); }
      }
    } catch (e) { this.log("AI 오류 " + (e.stack || e)); return reply({ error: String(e.message || e) }); }
  }

  // ── 연결 설정(명령) ──
  async setup(id) {
    if (!id) {
      const st = await this.states();
      const it = await vscode.window.showQuickPick(
        [{ label: "웹 방식 (계정 로그인)", kind: vscode.QuickPickItemKind.Separator }, ...st.filter((s) => s.kind === "web").map(qp),
         { label: "API 방식 (API 키)", kind: vscode.QuickPickItemKind.Separator }, ...st.filter((s) => s.kind === "api").map(qp)],
        { placeHolder: "연결할 AI" });
      if (!it) return; id = it.id;
    }
    const p = P[id];
    if (id === "copilot") {
      if (!vscode.lm) { vscode.window.showErrorMessage("이 VS Code 는 언어 모델 API 를 지원하지 않습니다. VS Code 를 업데이트하세요."); return; }
      let ms = []; try { ms = await vscode.lm.selectChatModels(); } catch {}
      if (!ms.length) {
        const x = await vscode.window.showInformationMessage("GitHub Copilot Chat 확장을 설치하고 GitHub 계정으로 로그인하면 Claude·GPT·Gemini·Grok 모델을 고를 수 있습니다.", "Copilot 설치", "로그인");
        if (x === "Copilot 설치") await vscode.commands.executeCommand("workbench.extensions.installExtension", "GitHub.copilot-chat");
        if (x === "로그인") await vscode.authentication.getSession("github", ["read:user"], { createIfNone: true }).then(() => {}, () => {});
        return;
      }
    } else if (id === "claudecli") {
      if (!(await this.ready("claudecli"))) {
        const t = vscode.window.createTerminal({ name: "Claude 로그인" }); t.show(); t.sendText("claude auth login");
        vscode.window.showInformationMessage("터미널 안내대로 Claude 계정으로 로그인한 뒤, AI 연결에서 다시 고르세요.");
        return;
      }
    } else if (id === "geminicli") {
      if (!geminiLoggedIn()) {
        // 처음 실행하면 인증 방법을 묻는다 → 「Login with Google」. 원격이면 주소·코드를 보여 준다(NO_BROWSER)
        const t = vscode.window.createTerminal({ name: "Gemini 로그인", env: vscode.env.remoteName ? { NO_BROWSER: "true" } : {} }); t.show(); t.sendText("gemini");
        vscode.window.showInformationMessage("터미널의 Gemini 에서 「Login with Google」로 로그인하고 /quit 로 나온 뒤, AI 연결에서 다시 고르세요.");
        return;
      }
    } else if (id === "codex") {
      if (!(await this.ready("codex"))) {
        const t = vscode.window.createTerminal({ name: "ChatGPT 로그인 (codex)" }); t.show();
        // 원격 서버에서는 브라우저 되돌림 주소가 닿지 않으므로 기기 코드 방식으로 로그인
        t.sendText(vscode.env.remoteName ? "codex login --device-auth" : "codex login");
        vscode.window.showInformationMessage("터미널 안내대로 ChatGPT 계정으로 로그인한 뒤, AI 연결에서 다시 고르세요.");
        return;
      }
    } else {
      if (id === "custom") {
        const b = await vscode.window.showInputBox({ prompt: "OpenAI 호환 주소 (…/v1 까지)", value: this.customBase() || "http://localhost:8118/v1", ignoreFocusOut: true });
        if (!b) return; await this.ctx.globalState.update("ai.customBase", b.trim());
      }
      const had = await this.key(id);
      const k = await vscode.window.showInputBox({
        prompt: `${p.name} API 키${id === "custom" ? " (없으면 비워 두기)" : ""}${p.keyUrl ? " — 받는 곳: " + p.keyUrl : ""}`,
        password: true, ignoreFocusOut: true, placeHolder: had ? "저장된 키 유지하려면 Enter" : "API 키",
      });
      if (k === undefined) return;
      if (k.trim()) await this.ctx.secrets.store("ai.key." + id, k.trim());
      else if (!had && id !== "custom") return;
    }
    // 연결 확인 겸 모델 고르기
    let list;
    try { list = await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: `${p.name} 연결 확인 중…` }, () => this.models(id)); }
    catch (e) { vscode.window.showErrorMessage(`${p.name} 연결 실패: ${e.message}`); return; }
    await this.pickModel(id, list);
  }
  async pickModel(id, list) {
    id = id || (this.current && this.current.provider);
    if (!id) return this.setup();
    try { list = list || await this.models(id); } catch (e) { vscode.window.showErrorMessage(`모델 목록을 못 받았습니다: ${e.message}`); return; }
    let model;
    if (list.length === 1) model = list[0].id;
    else {
      const items = list.map((m) => ({ label: m.name, description: m.name !== m.id ? m.id : "", detail: m.detail, id: m.id }));
      items.push({ label: "$(edit) 모델 이름 직접 쓰기…", id: null });
      const it = await vscode.window.showQuickPick(items, { placeHolder: `${P[id].name} — 쓸 모델`, matchOnDescription: true });
      if (!it) return;
      model = it.id === null ? await vscode.window.showInputBox({ prompt: "모델 이름" }) : it.id;
      if (!model && it.id === null) return;
    }
    await this.setCurrent(id, model);
    vscode.window.showInformationMessage(`AI: ${P[id].name}${model ? " · " + model : ""} 사용`);
  }
  async disconnect(id) {
    if (id === "codex") { const t = vscode.window.createTerminal({ name: "codex 로그아웃" }); t.show(); t.sendText("codex logout"); }
    else if (id === "geminicli") vscode.window.showInformationMessage("이 확장에서만 끊었습니다. Gemini CLI 로그인은 그대로입니다.");
    else if (id === "claudecli") vscode.window.showInformationMessage("이 확장에서만 끊었습니다. Claude CLI 로그인은 그대로입니다(완전히 끊으려면 터미널에서 claude auth logout).");
    else if (id === "copilot") vscode.window.showInformationMessage("Copilot 로그아웃은 VS Code 왼쪽 아래 계정 메뉴에서 합니다.");
    else { await this.ctx.secrets.delete("ai.key." + id); if (id === "custom") await this.ctx.globalState.update("ai.customBase", undefined); }
    if (this.current && this.current.provider === id) await this.ctx.globalState.update("ai.current", undefined);
    this._ev.fire();
  }
}
// Gemini CLI 로그인 여부: 구글 로그인 자격(oauth_creds.json) 또는 설정의 인증 방식
function geminiLoggedIn() {
  const d = path.join(os.homedir(), ".gemini");
  if (fs.existsSync(path.join(d, "oauth_creds.json"))) return true;
  try { const j = JSON.parse(fs.readFileSync(path.join(d, "settings.json"), "utf8")); const t = (j.security && j.security.auth && j.security.auth.selectedType) || j.selectedAuthType; return !!t && (t !== "gemini-api-key" || !!process.env.GEMINI_API_KEY); } catch { return false; }
}
const qp = (s) => ({ label: (s.ready ? "$(check) " : "$(plug) ") + s.name, description: s.ready ? "연결됨" : "", detail: s.detail, id: s.id });

function errText(status, body) {
  let m = body; try { const j = JSON.parse(body); m = (j.error && (j.error.message || j.error)) || j.message || body; } catch {}
  const hint = status === 401 || status === 403 ? " (API 키를 확인하세요)" : status === 429 ? " (사용 한도·요금을 확인하세요)" : "";
  return `${status} ${String(typeof m === "string" ? m : JSON.stringify(m)).slice(0, 300)}${hint}`;
}
// 서버 보냄 이벤트(SSE) 읽기
async function sse(r, onJson) {
  const dec = new TextDecoder(); let buf = "";
  for await (const chunk of r.body) {
    buf += dec.decode(chunk, { stream: true });
    let i; while ((i = buf.indexOf("\n")) >= 0) {
      const line = buf.slice(0, i).trim(); buf = buf.slice(i + 1);
      if (!line.startsWith("data:")) continue;
      const d = line.slice(5).trim(); if (!d || d === "[DONE]") continue;
      let j; try { j = JSON.parse(d); } catch { continue; }
      if (j.error) throw new Error(j.error.message || JSON.stringify(j.error));
      onJson(j);
    }
  }
}

// ── 왼쪽 바 「AI 연결」 보기 ──
function registerAI(ctx, log) {
  const ai = new AI(ctx, log);
  const ev = new vscode.EventEmitter();
  const view = {
    onDidChangeTreeData: ev.event, getTreeItem: (x) => x,
    getChildren: async (x) => {
      if (x) return [];
      const cur = ai.current, st = await ai.states();
      return st.map((s) => {
        const on = cur && cur.provider === s.id;
        const it = new vscode.TreeItem(s.name);
        it.description = on ? `사용 중${cur.model ? " · " + cur.model : ""}` : s.ready ? "연결됨" : s.kind === "web" ? "로그인 필요" : "키 없음";
        it.tooltip = `${s.kind === "web" ? "웹 방식(계정 로그인)" : "API 방식(API 키)"}${s.detail ? "\n" + s.detail : ""}`;
        it.iconPath = new vscode.ThemeIcon(on ? "pass-filled" : s.ready ? "check" : s.kind === "web" ? "account" : "key");
        it.contextValue = s.ready ? "aiReady" : "aiOff";
        it.command = s.ready ? { command: "hanjang.ai.pickModel", title: "모델 고르기", arguments: [s.id] } : { command: "hanjang.ai.setup", title: "연결", arguments: [s.id] };
        it.id = "ai:" + s.id;
        return it;
      });
    },
  };
  const idOf = (x) => (typeof x === "string" ? x : x && x.id ? String(x.id).replace(/^ai:/, "") : undefined);
  ctx.subscriptions.push(
    vscode.window.registerTreeDataProvider("hanjang.ai", view),
    ai.onChange(() => ev.fire()),
    vscode.commands.registerCommand("hanjang.ai.setup", async (x) => { await ai.setup(idOf(x)); ev.fire(); }),
    vscode.commands.registerCommand("hanjang.ai.pickModel", async (x) => { await ai.pickModel(idOf(x)); ev.fire(); }),
    vscode.commands.registerCommand("hanjang.ai.disconnect", (x) => ai.disconnect(idOf(x))),
    vscode.commands.registerCommand("hanjang.ai.refresh", () => ev.fire()),
  );
  if (vscode.lm && vscode.lm.onDidChangeChatModels) ctx.subscriptions.push(vscode.lm.onDidChangeChatModels(() => ev.fire()));
  return ai;
}

module.exports = { registerAI, AI, PROVIDERS: P };
