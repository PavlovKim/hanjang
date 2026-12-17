// 맞춤법 검사 일꾼(웹 워커): nspell(MIT) + 영어 hunspell 사전(SCOWL, MIT/BSD). 한국어는 흔한 잘못 쓴 말 목록(직접 작성)을 본체에서 본다.
import nspell from "nspell";
let sp = null;
const extra = new Set();
self.onmessage = (e) => {
  const m = e.data || {};
  try {
    if (m.type === "init") { const t = Date.now(); sp = nspell({ aff: m.aff, dic: m.dic }); for (const w of m.personal || []) sp.add(w); self.postMessage({ type: "ready", ms: Date.now() - t }); }
    else if (m.type === "check") {
      const bad = [];
      for (const w of m.words) { if (extra.has(w)) continue; if (!sp.correct(w) && !(w !== w.toLowerCase() && sp.correct(w.toLowerCase()))) bad.push(w); }
      self.postMessage({ type: "checked", id: m.id, bad });
    } else if (m.type === "suggest") self.postMessage({ type: "suggested", id: m.id, list: sp ? sp.suggest(m.word).slice(0, 7) : [] });
    else if (m.type === "add") { extra.add(m.word); sp && sp.add(m.word); }
  } catch (err) { self.postMessage({ type: "error", id: m.id, message: String(err && err.message || err) }); }
};
