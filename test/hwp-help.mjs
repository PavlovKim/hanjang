// hwp 시험 공용 도구 — import { H } from "./hwp-help.mjs"
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url";
export const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
export const ok = (cond, what) => { console.log((cond ? "  ok   " : "  FAIL ") + what); if (!cond) fails++; return !!cond; };
export const finish = () => { stop(); console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과"); process.exit(fails ? 1 : 0); };
// 페이지 안에서 doc·S 로 코드 실행
export const D = (t, src, arg) => t.page.evaluate(([src, arg]) => { const S = window.__fraxgenState(); return (new Function("S", "doc", "T", "arg", src))(S, S.doc, S._t, arg); }, [src, arg]);
export const DJ = async (t, src, arg) => { const r = await D(t, src, arg); return typeof r === "string" ? JSON.parse(r) : r; };
export const screenOf = (t, page, x, y) => t.page.evaluate(([page, x, y]) => {
  // 위에 붙은 도구 줄(#top)에 가리지 않게 점을 화면 가운데로 굴린다
  const box = document.querySelectorAll(".hwppage")[page]; const S = window.__fraxgenState();
  let r = box.getBoundingClientRect(); const n = S._t.pages[page].nat; const k = r.width / n.w;
  window.scrollBy(0, r.top + y * k - innerHeight / 2); S._t.drawVisible();
  r = box.getBoundingClientRect(); return { x: r.left + x * k, y: r.top + y * k, k };
}, [page, x, y]);
// 본문 (sec, para, off) 누르기
export async function clickAt(t, para, off, opt = {}, sec = 0) {
  const r = JSON.parse(await D(t, "return doc.getCursorRect(arg[2], arg[0], arg[1])", [para, off, sec]));
  await t.page.evaluate(() => window.scrollTo(0, 0));
  const s = await screenOf(t, r.pageIndex, r.x + 0.5, r.y + r.height / 2);
  await t.page.mouse.click(s.x, s.y, opt);
}
// 표 칸 [줄, 칸] 누르기 (바깥 표)
export async function cellClick(t, ppi, ci, rc, opt = {}) {
  const all = JSON.parse(await D(t, "return doc.getTableCellBboxesByPath(0,arg[0],JSON.stringify([{controlIndex:arg[1],cellIndex:0,cellParaIndex:0}]))", [ppi, ci]));
  const b = all.find((c) => c.row === rc[0] && c.col === rc[1]);
  const s = await screenOf(t, b.pageIndex, b.x + b.w / 2, b.y + b.h / 2);
  if (opt.shift) { await t.page.keyboard.down("Shift"); await t.page.mouse.click(s.x, s.y); await t.page.keyboard.up("Shift"); }
  else await t.page.mouse.click(s.x, s.y, opt);
}
// 차림표 단추 → 항목
export async function menu(t, bar, label) {
  await t.page.click(`button[title="${bar} 차림표"]`);
  await t.page.click(`.fx-menu .fx-item:has(> span:text-is("${label}"))`);
}
export const dlgFill = async (t, vals) => {
  for (const [k, v] of Object.entries(vals)) {
    const sel = `.hwpdlg [name="${k}"]`, tag = await t.page.$eval(sel, (e) => e.tagName + ":" + (e.type || ""));
    if (tag.startsWith("SELECT")) await t.page.selectOption(sel, String(v));
    else if (tag.endsWith("checkbox")) await (v ? t.page.check(sel) : t.page.uncheck(sel));
    else if (tag.endsWith("color")) await t.page.$eval(sel, (e, v) => { e.value = v; }, v);
    else await t.page.fill(sel, String(v));
  }
};
export const dlgOk = (t, label = null) => t.page.click(label ? `.hwpdlg button:text-is("${label}")` : ".hwpdlg .fx-primary");
export const allText = (t) => D(t, "let s='';for(let i=0;i<doc.pageCount();i++)s+=doc.renderPageSvg(i).replace(/<[^>]+>/g,'');return s.replace(/\\s+/g,'')");
export const bodyPara = (t) => D(t, "const busy=new Set(JSON.parse(doc.getObjects()).map(o=>o.para));for(let i=0;i<doc.getParagraphCount(0);i++){if(!busy.has(i)&&doc.getParagraphLength(0,i)>2)return i}return 0");
// 저장 → samples 에 임시로 두고 다시 열기
export async function reopen(t, ext, fn) {
  const bytes = await t.save(`out/_re.${ext}`);
  const name = `_re${Date.now() % 100000}.${ext}`; fs.writeFileSync(path.join(HERE, "samples", name), bytes);
  try { const u = await open(name); await u.page.waitForTimeout(300); try { await fn(u, bytes); } finally { ok(u.errors.length === 0, "다시 연 문서 오류 없음 " + u.errors.join(" | ").slice(0, 300)); await u.close(); } }
  finally { fs.unlinkSync(path.join(HERE, "samples", name)); }
  return bytes;
}
export { open, stop, fs, path };
