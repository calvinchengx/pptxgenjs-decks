// pptx-safe.js — make pptxgenjs output that PowerPoint opens without the
// "needs repair" dialog. Drop this file next to your build script and call
// makeSafe() on every .pptx you write:
//
//     const { makeSafe } = require("./pptx-safe");
//     await pres.writeFile({ fileName: "deck.pptx" });
//     await makeSafe("deck.pptx");
//
// Requires `jszip` (already a transitive dependency of pptxgenjs, so it resolves
// in any project that has pptxgenjs installed).
//
// WHY THIS EXISTS — see reference/NOTES.md for the full story. Short version:
// pptxgenjs 4.0.1's makeXmlContTypes() writes one "/ppt/slideMasters/
// slideMasterN.xml" Override into [Content_Types].xml PER SLIDE instead of per
// real master file. Only slideMaster1.xml is ever written, so any deck with >1
// slide declares slideMaster2.xml, slideMaster3.xml, … that don't exist. Those
// dangling part references are what make PowerPoint show the repair dialog.

const fs = require("fs");
const JSZip = require("jszip");

// fixPptxgenjsBugs strips the phantom slideMaster<N> Overrides (N > 1) from
// [Content_Types].xml. This is the ONLY transformation needed — everything else
// pptxgenjs emits is left exactly as pptxgenjs wrote it.
//
// Deliberately NOT "fixed" here (all verified fine in real PowerPoint; see
// NOTES.md): the <p:notesMasterIdLst> element order in presentation.xml, empty
// <a:t/> runs in auto-generated notes slides, and non-canonical <a:outerShdw>
// attribute order. The DocumentFormat.OpenXml validator flags those, but
// PowerPoint accepts them — and "correcting" them to satisfy the validator
// actually introduces the corruption it warns about.
async function fixPptxgenjsBugs(fileName) {
  const zip = await JSZip.loadAsync(fs.readFileSync(fileName));
  const path = "[Content_Types].xml";
  const xml = await zip.file(path).async("string");
  const fixed = xml.replace(
    /<Override PartName="\/ppt\/slideMasters\/slideMaster(\d+)\.xml"[^>]*\/>/g,
    (m, n) => (n === "1" ? m : "")
  );
  if (fixed !== xml) {
    zip.file(path, fixed);
    fs.writeFileSync(fileName, await zip.generateAsync({ type: "nodebuffer" }));
  }
  return fileName;
}

// assertNoDanglingParts throws if any part declared in [Content_Types].xml is
// missing from the archive. Dangling part references are the root cause of the
// repair dialog, so this is a direct regression guard — it catches the phantom-
// slideMaster bug AND any new dangling-part variant a future pptxgenjs release
// might introduce. Run it in your build so CI/you find out at build time, not
// when the deck is on screen.
async function assertNoDanglingParts(fileName) {
  const zip = await JSZip.loadAsync(fs.readFileSync(fileName));
  const names = new Set(Object.keys(zip.files));
  const ct = await zip.file("[Content_Types].xml").async("string");
  const declared = [...ct.matchAll(/PartName="\/([^"]+)"/g)].map((m) => m[1]);
  const missing = declared.filter((p) => !names.has(p));
  if (missing.length) {
    throw new Error(
      `${fileName}: [Content_Types].xml declares ${missing.length} part(s) not ` +
      `in the archive — PowerPoint would show the repair dialog:\n  ` +
      missing.join("\n  ")
    );
  }
  return fileName;
}

// makeSafe = fix then verify. Use this as the single call after writeFile().
async function makeSafe(fileName) {
  await fixPptxgenjsBugs(fileName);
  await assertNoDanglingParts(fileName);
  return fileName;
}

module.exports = { makeSafe, fixPptxgenjsBugs, assertNoDanglingParts };
