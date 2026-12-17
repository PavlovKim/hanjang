// 도형 종류 늘리기 (node test/hwp-shapes.test.mjs)
// rhwp createShapeControl 종류(사각형·타원·선·글상자·호·다각형) + FxShape 모양(별·삼각형·화살표·하트·말풍선…)을 다각형으로, 화살표 선·둥근 사각형
// → 저장 → 다시 열어 같은 꼭짓점인지(hwp·hwpx)
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen } from "./hwp-help.mjs";

const shapes = (t) => DJ(t, `const out=[];for(let p=0;p<doc.pageCount();p++)for(const c of JSON.parse(doc.getPageControlLayout(p)).controls)if(c.type==='shape'||c.type==='line'){const s=JSON.parse(doc.getShapeProperties(c.secIdx??0,c.paraIdx,c.controlIdx));out.push({ppi:c.paraIdx,ci:c.controlIdx,d:s.description,ae:s.arrowEnd,as:s.arrowStart,rr:s.roundRate})}return JSON.stringify(out)`);
const pathsOf = (t) => D(t, "let n=0;for(let p=0;p<doc.pageCount();p++)n+=(doc.renderPageSvg(p).match(/<path d=\"M[^\"]{40,}/g)||[]).length;return n");

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 도형`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  const before = (await shapes(t)).length, p0 = await pathsOf(t);
  const pick = async (fn) => { await clickAt(t, P, 1); await t.page.click('button[title="도형"]'); await fn(); await t.page.waitForTimeout(150); await t.page.keyboard.press("Escape"); };
  for (const label of ["호", "글상자"]) await pick(() => t.page.click(`.fx-menu .fx-item:has(> span:text-is("${label}"))`));
  const PRSTS = ["triangle", "star5", "rightArrow", "heart", "wedgeRectCallout", "pentagon", "roundRect", "arrowLine", "diamond", "chevron"];
  for (const p of PRSTS) await pick(() => t.page.click(`.fx-menu .fx-shapebtn[data-prst="${p}"]`));
  const all = await shapes(t);
  ok(all.length === before + 2 + PRSTS.length, `도형 ${all.length - before}개 넣음 (${2 + PRSTS.length}개 기대)`);
  ok(all.some((s) => /호/.test(s.d || "")), "호 넣음");
  for (const n of ["삼각형", "별", "오른쪽 화살표", "하트", "말풍선", "오각형"]) ok(all.some((s) => (s.d || "").startsWith(n)), `다각형: ${n}`);
  ok(all.some((s) => s.rr === 20), "둥근 사각형(roundRate 20)");
  ok(all.some((s) => s.ae === 1), "화살표 선(끝 화살표)");
  ok((await pathsOf(t)) - p0 >= 6, `다각형이 경로로 그려짐 (+${(await pathsOf(t)) - p0})`);
  // 별의 꼭짓점 10개(+닫는 점)
  const star = await D(t, "for(let p=0;p<doc.pageCount();p++){const m=doc.renderPageSvg(p).match(/<path d=\"(M[^\"]+)\"[^>]*>/g)||[];for(const x of m){const n=(x.match(/L/g)||[]).length;if(n===10)return n}}return 0");
  ok(star === 10, `별: 꼭짓점 10개 (${star})`);
  // 고른 선에 양쪽 화살표
  const line = all.find((s) => s.ae === 1);
  await D(t, "T.selObj={sec:0,ppi:arg.ppi,ci:arg.ci,type:'shape'}", line);
  await t.page.click('button[title="선 색·굵기·종류"]'); await t.page.click('.fx-menu .fx-item:has(> span:text-is("양쪽 화살표"))');
  const lp = await DJ(t, "return doc.getShapeProperties(0,arg.ppi,arg.ci)", line);
  ok(lp.arrowStart === 1 && lp.arrowEnd === 1, `양쪽 화살표 (${lp.arrowStart}/${lp.arrowEnd})`);
  ok((await D(t, "let n=0;for(let p=0;p<doc.pageCount();p++)n+=(doc.renderPageSvg(p).match(/<marker /g)||[]).length;return n")) >= 2, "화살표 머리 그려짐");
  const svgPaths = await D(t, "let s=[];for(let p=0;p<doc.pageCount();p++)s.push(...(doc.renderPageSvg(p).match(/<path d=\"M[^\"]{40,}\"/g)||[]));return s.sort().join('|')");
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await t.shot(`out/hwp-shapes-${ext}.png`);
  await reopen(t, ext, async (u) => {
    const a2 = await shapes(u);
    ok(a2.length === all.length, `다시 열기: 도형 ${a2.length}개`);
    const sp2 = await D(u, "let s=[];for(let p=0;p<doc.pageCount();p++)s.push(...(doc.renderPageSvg(p).match(/<path d=\"M[^\"]{40,}\"/g)||[]));return s.sort().join('|')");
    ok(sp2 === svgPaths, "다시 열기: 다각형 꼭짓점 그대로");
    ok(a2.some((s) => s.as === 1 && s.ae === 1), "다시 열기: 양쪽 화살표");
  });
  await t.close();
}
finish();
