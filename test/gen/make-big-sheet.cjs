// 큰 표 시료 만들기(저장소에 넣지 않음 — .gitignore, 시험 때 없으면 test/gen/ensure-big.mjs 가 부른다)
//   node test/gen/make-big-sheet.cjs            → big20k.xlsx · big100k.xlsx 둘 다
//   node test/gen/make-big-sheet.cjs big20k     → 하나만
// big20k.xlsx : 20,000행 × 4열(번호 · 값 · 두배 수식 · 누계 수식) — sheet.test.mjs [5]
// big100k.xlsx: 100,000행 × 30열(글자 3 · 숫자 26 · =SUM 1) — sheet-perf · sheet-bigsave · sheet-fastload
// 내용은 규칙으로 만든 숫자와 지어낸 이름뿐이다.
const path = require("path"), fs = require("fs");
const ExcelJS = require(path.resolve(__dirname, "../../build/node_modules/exceljs"));
const S = path.resolve(__dirname, "../samples");

async function big20k() {
  const wb = new ExcelJS.Workbook(); wb.creator = wb.lastModifiedBy = "Hanjang test";
  const ws = wb.addWorksheet("big");
  ws.addRow(["번호", "값", "두배", "누계"]);
  for (let i = 1; i <= 20000; i++) ws.addRow([i, (i * 7) % 101, { formula: `B${i + 1}*2` }, i === 1 ? { formula: "B2" } : { formula: `D${i}+B${i + 1}` }]);
  const out = path.join(S, "big20k.xlsx"), tmp = out + ".part";
  await wb.xlsx.writeFile(tmp); fs.renameSync(tmp, out);
  console.log("만듦", out);
}

async function big100k() {
  const out = path.join(S, "big100k.xlsx"), tmp = out + ".part";
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: tmp, useSharedStrings: true, useStyles: true });
  wb.creator = wb.lastModifiedBy = "Hanjang test";
  const ws = wb.addWorksheet("Data");
  const head = ["번호", "이름", "부서"]; for (let j = 0; j < 26; j++) head.push("값" + (j + 1)); head.push("합계");
  const h = ws.addRow(head); h.font = { bold: true }; h.commit();
  for (let i = 1; i <= 100000; i++) {
    const r = [i, "사람" + i, ["영업", "개발", "인사", "재무"][i % 4]];
    for (let j = 0; j < 26; j++) r.push((i * 31 + j * 17) % 1000);
    r.push({ formula: `SUM(D${i + 1}:AC${i + 1})` });
    ws.addRow(r).commit();
  }
  await ws.commit(); await wb.commit(); fs.renameSync(tmp, out);
  console.log("만듦", out);
}

(async () => {
  fs.mkdirSync(S, { recursive: true });
  const want = process.argv.slice(2);
  if (!want.length || want.includes("big20k")) await big20k();
  if (!want.length || want.includes("big100k")) await big100k();
})().catch((e) => { console.error(e); process.exit(1); });
