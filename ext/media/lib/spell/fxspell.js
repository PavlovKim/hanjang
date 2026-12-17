// FraxGen 공용 맞춤법 엔진(docx · pptx · hwp 가 함께 쓴다) — 인터넷 없이.
//  · 영어: nspell(MIT) + 영어 hunspell 사전(SCOWL en_US, MIT/BSD)을 웹 워커(spell-worker.js)에서
//  · 한국어: 직접 쓴 규칙(ko-rules.json)을 ko-spell.js 로 (자유 라이선스 한국어 사전이 없어 규칙에 있는 말만 본다)
//  · 개인 사전은 모든 형식이 같은 저장소 키를 쓴다. 「모두 무시」는 문서마다(엔진은 페이지마다 하나).
//
//   const sp = FxSpell.engine({ media, log });
//   await sp.boot();
//   const ws = sp.words("This sentense 몇일");      // [{ word, a, b, ko?, fix?, msg? }]  (a·b 는 글 안 위치, b 는 끝 다음)
//   await sp.know(ws.filter((x) => !x.ko).map((x) => x.word));
//   ws.filter(sp.isBad)                             // 틀린 것
//   await sp.suggest(x)                             // 고칠 말 목록
//   sp.addPersonal(w) · sp.ignore(w)
(function (root) {
  const KEY = "fxdocx-spell-personal";
  let shared = null;
  // 영어 낱말: 주소 · 경로 · 숫자 섞인 덩어리 · 대문자 약어 · 낙타 표기는 건너뛴다(Word 기본값과 같게)
  function enWords(text, out) {
    for (const m of text.matchAll(/[A-Za-z0-9_@.:/\\'’+#&=-]+/g)) {
      const chunk = m[0];
      if (/[0-9_@/\\:#&=+]/.test(chunk) || /\.[A-Za-z]/.test(chunk.replace(/\.$/, ""))) continue;
      for (const w of chunk.matchAll(/[A-Za-z]+(?:['’][A-Za-z]+)*/g)) {
        const word = w[0].replace(/’/g, "'");
        if (word.length < 2 || word === word.toUpperCase() || /[a-z][A-Z]/.test(word) || /[A-Z].*[A-Z]/.test(word)) continue;
        out.push({ word, a: m.index + w.index, b: m.index + w.index + w[0].length });
      }
    }
    return out;
  }
  function engine({ media, log = () => {} } = {}) {
    if (shared) return shared;
    const personal = new Set((() => { try { return JSON.parse(localStorage.getItem(KEY) || "[]"); } catch { return []; } })());
    const ignored = new Set(), cache = new Map(), pend = new Map();
    let worker = null, ready = null, seq = 0, ko = null;
    const get = (f) => fetch(media + "/lib/spell/" + f).then((r) => { if (!r.ok) throw new Error(f + " 못 읽음"); return r.text(); });
    const loadKoSpell = () => root.FxKoSpell ? Promise.resolve() : new Promise((ok, no) => {
      const s = document.createElement("script"); s.src = media + "/lib/spell/ko-spell.js"; s.onload = ok; s.onerror = () => no(new Error("ko-spell.js 못 읽음")); document.head.append(s);
    });
    const call = (msg) => new Promise((ok) => { const id = ++seq; pend.set(id, ok); worker.postMessage({ ...msg, id }); });
    const save = () => { try { localStorage.setItem(KEY, JSON.stringify([...personal])); } catch {} };
    const E = shared = {
      KEY, personal, ignored,
      get ko() { return ko; }, get worker() { return worker; },
      boot() {
        if (ready) return ready;
        ready = Promise.all([
          (async () => {
            const [src, aff, dic] = await Promise.all(["spell-worker.js", "en.aff", "en.dic"].map(get));
            worker = new Worker(URL.createObjectURL(new Blob([src], { type: "text/javascript" })));
            worker.onmessage = (e) => { const m = e.data || {}; const f = pend.get(m.id); if (f) { pend.delete(m.id); f(m); } else if (m.type === "ready") log(`맞춤법 영어 사전 준비 ${m.ms}ms`); else if (m.type === "error") log("맞춤법 일꾼 오류 " + m.message); };
            worker.postMessage({ type: "init", aff, dic, personal: [...personal] });
          })().catch((e) => log("영어 맞춤법을 켜지 못함 " + e.message)),
          (async () => {
            await loadKoSpell();
            ko = root.FxKoSpell.compile(JSON.parse(await get("ko-rules.json")));
            log(`한국어 맞춤법 규칙 ${ko.count}개`);
          })().catch((e) => log("한국어 맞춤법 규칙을 못 읽음 " + e.message)),
        ]);
        return ready;
      },
      enWords: (text) => enWords(text, []),
      koWords: (text) => (ko && /[가-힣]/.test(text) ? ko.check(text).map((k) => ({ word: k.word, a: k.a, b: k.b, ko: true, fix: k.fix, cat: k.cat, msg: k.msg })) : []),
      words(text) { return [...E.enWords(text), ...E.koWords(text)]; },
      // 영어 낱말이 사전에 있는지 일꾼에게 물어 기억해 둔다
      async know(words) {
        await E.boot(); if (!worker) return;
        const unknown = [...new Set(words.filter((w) => !cache.has(w)))];
        for (let i = 0; i < unknown.length; i += 4000) {
          const part = unknown.slice(i, i + 4000), r = await call({ type: "check", words: part }), bad = new Set(r.bad || []);
          for (const w of part) cache.set(w, bad.has(w));
        }
      },
      badWord: (w) => !!cache.get(w),
      allowed: (w) => personal.has(w) || personal.has(w.toLowerCase()) || ignored.has(w),
      isBad: (x) => !!(x.ko || cache.get(x.word)) && !E.allowed(x.word),
      async suggest(x) {
        if (x.ko) return Array.isArray(x.fix) ? x.fix : x.fix ? [x.fix] : [];
        await E.boot(); if (!worker) return [];
        const list = (await call({ type: "suggest", word: x.word })).list || [];
        return list.map((s) => (/^[A-Z]/.test(x.word) && /^[a-z]/.test(s) ? s[0].toUpperCase() + s.slice(1) : s));
      },
      addPersonal(w) { personal.add(w); save(); worker && worker.postMessage({ type: "add", word: w }); },
      ignore(w) { ignored.add(w); },
      // 문서를 닫을 때: 일꾼을 끝내고 다음 문서가 새로 만들게 한다
      destroy() { try { worker && worker.terminate(); } catch {} worker = null; ready = null; shared = null; },
    };
    return E;
  }
  root.FxSpell = { engine, enWords: (t) => enWords(t, []), KEY };
})(typeof globalThis !== "undefined" ? globalThis : this);
