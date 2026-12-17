// 표 편집기 시험: node test/sheet.test.mjs
// 값·수식 입력 → 계산 · 의존 칸 다시 계산 · 서식 · 행 삽입 · 저장 → ExcelJS · LibreOffice 로 확인
import { open, stop } from "./lib.mjs";
import { ensureBig } from "./gen/ensure-big.mjs"; ensureBig("big20k");
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
const require = createRequire(import.meta.url);
const ExcelJS = require("../build/node_modules/exceljs");
const HERE = path.dirname(fileURLToPath(import.meta.url));
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(a === b, `${msg} (${JSON.stringify(a)}${a === b ? "" : " ≠ " + JSON.stringify(b)})`);

const T = (t) => ({
  click: async (a, opt) => { const p = await t.page.evaluate((a) => window.__fxSheet.rect(a), a); await t.page.mouse.click(p.x, p.y, opt); },
  dbl: async (a) => { const p = await t.page.evaluate((a) => window.__fxSheet.rect(a), a); await t.page.mouse.dblclick(p.x, p.y); },
  text: (a, s) => t.page.evaluate(([a, s]) => window.__fxSheet.text(a, s), [a, s]),
  raw: (a) => t.page.evaluate((a) => window.__fxSheet.raw(a), a),
  type: async (s) => { await t.page.keyboard.type(s); },
  key: (k) => t.page.keyboard.press(k),
  tool: async (title) => { await t.page.click(`#tools button[title^="${title}"]`); },
});
function lo(file, to) {
  const out = path.join(HERE, "out", "lo"); fs.mkdirSync(out, { recursive: true });
  execFileSync("soffice", ["--headless", "--convert-to", to, "--outdir", out, file], { stdio: "ignore", timeout: 120000 });
  return path.join(out, path.basename(file).replace(/\.[^.]+$/, "." + to.split(":")[0]));
}

// ---------------- 1. 빈 xlsx 에 입력 ----------------
console.log("[1] 입력 · 수식 · 서식 · 행 삽입 · 저장");
{
  const t = await open("blank.xlsx"), u = T(t);
  await u.click("A1"); await u.type("10"); await u.key("Enter");
  await u.type("20"); await u.key("Enter");
  await u.type("30"); await u.key("Enter");
  await u.type("=SUM(A1:A3"); await u.key("Enter");   // 닫는 괄호 자동
  eq(await u.text("A4"), "60", "=SUM(A1:A3) 계산");
  eq(await u.raw("A4"), "=SUM(A1:A3)", "괄호 자동 닫기");
  await u.click("B1"); await u.type("=A4*2"); await u.key("Tab");
  eq(await u.text("B1"), "120", "의존 수식");
  await u.click("A2"); await u.type("25"); await u.key("Enter");
  eq(await u.text("A4"), "65", "입력 바꾸면 합계 다시 계산");
  eq(await u.text("B1"), "130", "의존의 의존도 다시 계산");
  // F2 편집 · Esc 취소
  await u.click("A1"); await u.key("F2"); await u.type("5"); await u.key("Escape");
  eq(await u.text("A1"), "10", "Esc 로 취소");
  await u.dbl("A1"); await u.key("Backspace"); await u.key("Backspace"); await u.type("12"); await u.key("Enter");
  eq(await u.text("A1"), "12", "두 번 눌러 편집");
  eq(await u.text("A4"), "67", "다시 계산");
  // 수식 입력 중 칸 눌러 참조 넣기
  await u.click("C1"); await u.type("=");
  await u.click("A1"); await u.type("+"); await u.click("A2"); await u.key("Enter");
  eq(await u.raw("C1"), "=A1+A2", "칸 눌러 참조 넣기");
  eq(await u.text("C1"), "37", "참조 넣은 수식 계산");
  // 다른 시트 참조 · 순환
  await u.click("D1"); await u.type("=D1+1"); await u.key("Enter");
  eq(await u.text("D1"), "#CIRCULAR!", "순환 참조 표시");
  await u.click("D1"); await u.key("Delete");
  // 서식
  await u.click("A1"); await t.page.keyboard.down("Shift"); await u.key("ArrowDown"); await u.key("ArrowDown"); await u.key("ArrowDown"); await t.page.keyboard.up("Shift");
  eq(await t.page.inputValue(".xs-name"), "A1:A4", "Shift+화살표 범위");
  await t.page.keyboard.press("Control+b");
  await u.tool("채우기 색"); await t.page.click('.fx-swatches span[title="#FFFF00"]');
  // 그리기는 다음 화면 틀(requestAnimationFrame)에 일어나므로 굵게 그려질 때까지 기다린다(최대 3초)
  ok(await t.page.waitForFunction(() => { const n = document.querySelector('.xs-txts .t[data-a="A1"]'); return n && getComputedStyle(n).fontWeight === "700"; }, null, { timeout: 3000 }).then(() => true, () => false), "굵게 보임");
  // 표시 형식
  await u.click("A5"); await u.type("1234.5"); await u.key("Enter");
  await u.click("A5"); await t.page.selectOption(".xs-fmt", "#,##0.00");
  eq(await u.text("A5"), "1,234.50", "표시 형식 1,000.00");
  // 행 삽입: 2행 위
  await u.click("A2", { button: "right" }); await t.page.click('.fx-menu .fx-item:has-text("위에 행 1개 삽입")');
  eq(await u.raw("A5"), "=SUM(A1:A4)", "행 삽입 후 수식 참조 늘어남");
  eq(await u.text("A5"), "67", "행 삽입 후 값 유지");
  eq(await u.text("A3"), "25", "아래로 밀림");
  // 되돌리기 / 다시
  await t.page.keyboard.press("Control+z");
  eq(await u.raw("A4"), "=SUM(A1:A3)", "Ctrl+Z 로 행 삽입 되돌림");
  await t.page.keyboard.press("Control+y");
  eq(await u.raw("A5"), "=SUM(A1:A4)", "Ctrl+Y 다시");
  // 채우기 손잡이: E1=1, E2=2 → E1:E5
  await u.click("E1"); await u.type("1"); await u.key("Enter"); await u.type("2"); await u.key("Enter");
  await u.click("E1"); await t.page.keyboard.down("Shift"); await u.key("ArrowDown"); await t.page.keyboard.up("Shift");
  const h = await t.page.$(".xs-fillh"); const hb = await h.boundingBox(); const e5 = await t.page.evaluate(() => window.__fxSheet.rect("E5"));
  await t.page.mouse.move(hb.x + 4, hb.y + 4); await t.page.mouse.down(); await t.page.mouse.move(e5.x, e5.y, { steps: 5 }); await t.page.mouse.up();
  eq(await u.text("E5"), "5", "채우기 손잡이 연속 값");
  // 복사·붙여넣기(내부)
  await u.click("B1"); await t.page.keyboard.press("Control+c"); await u.click("B2"); await t.page.keyboard.press("Control+v");
  eq(await u.raw("B2"), "=A6*2", "붙여넣기 상대 참조 이동");
  await t.shot("out/sheet-1.png");
  const bytes = await t.save("out/sheet-1.xlsx");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
  ok(t.external.length === 0, "외부 요청 없음 " + t.external.join(" "));
  await t.close();
  // ExcelJS 로 확인
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes);
  const ws = wb.worksheets[0];
  eq(ws.getCell("A5").value && ws.getCell("A5").value.formula, "SUM(A1:A4)", "저장: 수식");
  eq(ws.getCell("A5").value && ws.getCell("A5").value.result, 67, "저장: 계산 결과");
  ok(ws.getCell("A1").font && ws.getCell("A1").font.bold, "저장: 굵게");
  ok(ws.getCell("A1").fill && ws.getCell("A1").fill.fgColor && ws.getCell("A1").fill.fgColor.argb === "FFFFFF00", "저장: 채우기 노랑");
  eq(ws.getCell("A6").numFmt, "#,##0.00", "저장: 표시 형식");
  // LibreOffice 로 csv 변환해 값 확인
  const csv = fs.readFileSync(lo(path.join(HERE, "out/sheet-1.xlsx"), "csv"), "utf8").split(/\r?\n/);
  eq(csv[4].split(",")[0], "67", "LibreOffice: 합계 67");
  eq(csv[0].split(",")[1], "134", "LibreOffice: B1=A5*2");
}

// ---------------- 2. 수식 시료(공유 수식·다른 시트) ----------------
console.log("[2] 파일 속 수식 · 공유 수식 · 다른 시트");
{
  const t = await open("formulas.xlsx"), u = T(t);
  eq(await u.text("F5"), "5", "공유 수식 계산");
  eq(await u.text("D7"), "5000", "결과 없던 MAX 계산");
  eq(await u.text("B1", "요약"), "31200", "다른 시트 참조");
  await u.click("C2"); await u.type("2000"); await u.key("Enter");
  eq(await u.text("D2"), "6,000", "금액 다시 계산(#,##0)");
  eq(await u.text("D6"), "18000", "합계 다시 계산");
  eq(await u.text("B1", "요약"), "36000", "다른 시트 다시 계산");
  await u.click("F1"); await u.type("10"); await u.key("Enter");
  eq(await u.text("F5"), "14", "공유 수식 사슬 다시 계산");
  // 시트 이름 바꾸면 수식도 바뀜
  await t.page.dblclick('.xs-tab:has-text("데이터")'); await t.page.keyboard.press("Control+a"); await t.page.keyboard.type("자료"); await t.page.keyboard.press("Enter");
  await t.page.click('.xs-tab:has-text("요약")');
  eq(await u.raw("B1"), "=자료!D6*2", "시트 이름 바꾸기 → 수식 고침");
  eq(await u.text("B1"), "36000", "이름 바꾼 뒤 계산");
  await t.shot("out/sheet-2.png");
  const bytes = await t.save("out/sheet-2.xlsx");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
  await t.close();
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes);
  eq(wb.worksheets.map((w) => w.name).join(","), "자료,요약", "저장: 시트 이름");
  const csv = fs.readFileSync(lo(path.join(HERE, "out/sheet-2.xlsx"), "csv"), "utf8").split(/\r?\n/);
  eq(csv[5].split(",")[3], "18000", "LibreOffice: 첫 시트 합계");
}

// ---------------- 3. csv (CP949) ----------------
console.log("[3] CP949 csv");
{
  const t = await open("cp949.csv"), u = T(t);
  eq(await u.text("A4"), "175", "csv 수식 보이기");
  await u.click("B3"); await u.type("95"); await u.key("Enter");
  eq(await u.text("A4"), "185", "csv 다시 계산");
  const b = await t.save("out/sheet-3.csv");
  const s = new TextDecoder("euc-kr").decode(b);
  eq(s, "이름,점수,메모\r\n김철수,90,\"쉼표, 있음\"\r\n이영희,95,\r\n=SUM(B2:B3),,\r\n", "csv 원래 모양(CP949·CRLF·따옴표) 그대로 저장");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
  await t.close();
}

// ---------------- 4. xls ----------------
console.log("[4] xls");
{
  const t = await open("formulas.xls"), u = T(t);
  eq(await u.text("D6"), "15600", "xls 수식 값");
  await u.click("B2"); await u.type("4"); await u.key("Enter");
  eq(await u.text("D6"), "16800", "xls 다시 계산");
  const b = await t.save("out/sheet-4.xls");
  ok(b[0] === 0xd0 && b[1] === 0xcf, "xls(BIFF8) 로 저장");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
  await t.close();
  const csv = fs.readFileSync(lo(path.join(HERE, "out/sheet-4.xls"), "csv"), "utf8").split(/\r?\n/);
  eq(csv[1].split(",")[1], "4", "LibreOffice: xls 값");
}

// ---------------- 5. 2만 행 ----------------
console.log("[5] 2만 행 성능");
{
  const t0 = Date.now(); const t = await open("big20k.xlsx"), u = T(t);
  console.log(`    열기 ${Date.now() - t0}ms`);
  const n = await t.page.$$eval(".xs-txts .t", (x) => x.length);
  ok(n < 3000, `보이는 칸만 그림 (${n}개)`);
  await t.page.click(".xs-scroll"); await t.page.keyboard.press("Control+End");
  eq(await t.page.inputValue(".xs-name"), "D20001", "Ctrl+End 끝으로");
  eq(await u.text("D20001"), String(Array.from({ length: 20000 }, (_, i) => ((i + 1) * 7) % 101).reduce((a, b) => a + b, 0)), "2만 행 누계 사슬 계산");
  const s = Date.now(); await u.click("B2"); await u.type("1000"); await u.key("Enter");
  const v = await u.text("D20001"); console.log(`    편집 후 끝 칸 다시 계산 ${Date.now() - s}ms`);
  ok(Date.now() - s < 3000, "편집 반응 3초 안");
  await t.page.mouse.wheel(0, 30000); await t.page.waitForTimeout(200);
  await t.shot("out/sheet-5.png");
  ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join(" | "));
  await t.close();
}

stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
