// 파워포인트 견본 전부 다시 만들기 — node test/gen/make-pptx-samples.mjs [--big]
// 차례: 그림·소리·동영상 → 일반 덱(pptx-gen) → 기본 덱(t.pptx) → 기능 덱(pptx-features) → LibreOffice 덱 셋(pptx-lo-*)
// pptx-more · pptx-full · pptx-spell 은 각 시험이 pptx-features 에서 시험 때 만든다.
// pptx-big.pptx(약 22MB)는 저장소에 넣지 않는다 — pptx-perf 시험이 없으면 만든다(--big 이면 여기서도 만든다).
import path from "node:path"; import { fileURLToPath } from "node:url"; import { execFileSync } from "node:child_process";
const HERE = path.dirname(fileURLToPath(import.meta.url));
const steps = ["make-pptx-media.mjs", "make-pptx-gen.mjs", "make-pptx-deck.mjs", "make-pptx-features.mjs", "make-pptx-lo.mjs"];
if (process.argv.includes("--big")) steps.push("make-pptx-big.mjs");
for (const s of steps) { console.log("—", s); execFileSync("node", [path.join(HERE, s)], { stdio: "inherit" }); }
