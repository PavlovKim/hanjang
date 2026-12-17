// 글자 모양(장평·자간·외곽선·그림자·양각·강조점) · 문단 모양(줄 간격 종류·외톨이줄·다음 문단과 함께·문단 보호·쪽 나눔) (node test/hwp-format.test.mjs)
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen, dlgFill, dlgOk } from "./hwp-help.mjs";

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 글자·문단 모양`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, 1);
  await D(t, "T.pos={sec:0,para:arg,off:3}; T.anchor={sec:0,para:arg,off:0}", P);
  await t.page.keyboard.press("Alt+l"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { ratio: 80, spacing: -10, outline: true, shadow: true, relief: "emboss", dot: "1" }); await dlgOk(t);
  const c = await DJ(t, "return doc.getCharPropertiesAt(0,arg,1)", P);
  ok(c.ratios[0] === 80 && c.spacings[0] === -10, `장평 80% · 자간 -10% (${c.ratios[0]}, ${c.spacings[0]})`);
  ok(c.outlineType === 1 && c.shadowType === 1 && c.emboss && c.emphasisDot === 1, "외곽선 · 그림자 · 양각 · 강조점");
  await D(t, "T.pos={sec:0,para:arg,off:1}", P);
  await t.page.keyboard.press("Alt+t"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { lst: "Fixed", ls: 20, wo: true, kwn: true, kl: true, pbb: true }); await dlgOk(t);
  const p = await DJ(t, "return doc.getParaPropertiesAt(0,arg)", P);
  ok(p.lineSpacingType === "Fixed" && Math.abs(p.lineSpacing * 0.75 - 20) < 0.2, `줄 간격 고정 20pt (${p.lineSpacingType} ${p.lineSpacing})`);
  ok(p.widowOrphan && p.keepWithNext && p.keepLines && p.pageBreakBefore, "외톨이줄 · 다음 문단과 함께 · 문단 보호 · 앞에서 쪽 나눔");
  // 창을 다시 열면 지금 값이 채워져 있다
  await t.page.keyboard.press("Alt+t"); await t.page.waitForSelector(".hwpdlg");
  const shown = await t.page.$eval('.hwpdlg [name="ls"]', (e) => +e.value);
  ok(Math.abs(shown - 20) < 0.2, `다시 연 창의 줄 간격 값 20 (${shown})`);
  await t.page.keyboard.press("Escape");
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await reopen(t, ext, async (u) => {
    const c2 = JSON.parse(await D(u, "return doc.getCharPropertiesAt(0,arg,1)", P)), p2 = JSON.parse(await D(u, "return doc.getParaPropertiesAt(0,arg)", P));
    ok(c2.ratios[0] === 80 && c2.spacings[0] === -10 && c2.emboss, "다시 열기: 장평·자간·양각 남음");
    ok(p2.lineSpacingType === "Fixed" && p2.keepWithNext && p2.pageBreakBefore, "다시 열기: 줄 간격·쪽 나눔 남음");
  });
  await t.close();
}
finish();
