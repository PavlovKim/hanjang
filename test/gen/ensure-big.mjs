// 큰 표 시료(big20k.xlsx · big100k.xlsx)는 저장소에 넣지 않는다 → 시험이 쓰기 전에 없으면 만든다.
//   import { ensureBig } from "./gen/ensure-big.mjs";  ensureBig("big100k");
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process"; import { fileURLToPath } from "node:url";
const HERE = path.dirname(fileURLToPath(import.meta.url));
export function ensureBig(...names) {
  const miss = names.filter((n) => !fs.existsSync(path.join(HERE, "../samples", n + ".xlsx")));
  if (!miss.length) return;
  console.log(`큰 시료 ${miss.join(" · ")} 없음 → 만드는 중(한 번만)`);
  execFileSync(process.execPath, [path.join(HERE, "make-big-sheet.cjs"), ...miss], { stdio: "inherit" });
}
