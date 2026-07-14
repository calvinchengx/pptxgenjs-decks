// Functional regression test for the pptxgenjs-decks fix.
// Proves two things against the REAL pptxgenjs version installed in CI:
//   1. assertNoDanglingParts CATCHES the phantom-slideMaster bug on raw output.
//   2. makeSafe FIXES it (the same file then passes the guard).
// If a future pptxgenjs release changes the output shape, this fails in CI
// instead of shipping decks that prompt for repair.
//
// Requires pptxgenjs installed (CI does `npm install pptxgenjs`).
const pptxgen = require("pptxgenjs");
const { makeSafe, assertNoDanglingParts } = require("../skills/pptxgenjs-decks/pptx-safe");

const OUT = "/tmp/pptxgenjs-decks-smoke.pptx";

async function buildRawMultiSlide() {
  const pres = new pptxgen();
  pres.addSlide().addText("one", { x: 1, y: 1, w: 3, h: 1 });
  pres.addSlide().addText("two", { x: 1, y: 1, w: 3, h: 1 });
  pres.addSlide().addText("three", { x: 1, y: 1, w: 3, h: 1 });
  await pres.writeFile({ fileName: OUT });
}

(async () => {
  // 1. Raw multi-slide output must trip the guard (proves the bug still exists
  //    and the guard detects it). If pptxgenjs ever fixes this upstream, this
  //    assertion flips — which is a signal to revisit, not a silent pass.
  await buildRawMultiSlide();
  let caught = false;
  try {
    await assertNoDanglingParts(OUT);
  } catch {
    caught = true;
  }
  if (!caught) {
    console.error("NOTE: raw pptxgenjs output no longer has dangling parts — the " +
      "upstream bug may be fixed. Revisit whether the fix is still needed.");
    // Not a hard failure: a fixed upstream is good news, but flag it loudly.
  } else {
    console.log("✅ guard catches the phantom-slideMaster bug on raw output");
  }

  // 2. makeSafe must produce a file with no dangling parts.
  await buildRawMultiSlide();
  await makeSafe(OUT);
  await assertNoDanglingParts(OUT); // throws if not clean
  console.log("✅ makeSafe produces a PowerPoint-clean file (no dangling parts)");

  require("fs").unlinkSync(OUT);
  console.log("smoke test passed");
})().catch((e) => {
  console.error("SMOKE TEST FAILED:", e.message);
  process.exit(1);
});
