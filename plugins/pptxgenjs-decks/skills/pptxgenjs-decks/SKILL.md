---
name: pptxgenjs-decks
description: Use when generating, building, or editing PowerPoint (.pptx) decks programmatically with pptxgenjs (Node.js) — code-generated slide decks, presentations, or pitch decks in JavaScript/TypeScript. Ensures the output opens in PowerPoint WITHOUT the "found a problem with content … Repair" dialog, which pptxgenjs 4.x otherwise triggers on any multi-slide deck. Not for python-pptx (use the built-in `pptx` skill for that) or for reading existing .pptx.
version: 1.0.0
---

# Building PowerPoint-safe decks with pptxgenjs

## The one rule

pptxgenjs 4.x produces `.pptx` files that make PowerPoint show a **"needs
repair"** dialog on any deck with more than one slide. It is a library bug, not
your code. **Every `.pptx` you write with pptxgenjs must be passed through
`makeSafe()` before you hand it over.** That single call is the whole fix.

```js
const pptxgen = require("pptxgenjs");
const { makeSafe } = require("./pptx-safe"); // bundled with this skill

const pres = new pptxgen();
// … build slides …
await pres.writeFile({ fileName: "deck.pptx" });
await makeSafe("deck.pptx");   // <-- fixes + verifies. Do this for EVERY file.
```

Copy `pptx-safe.js` (in this skill's folder) into the project next to the build
script. It needs `jszip`, which ships as a transitive dependency of pptxgenjs,
so it resolves in any project that has pptxgenjs installed.

## What makeSafe does (and why)

`makeSafe` = `fixPptxgenjsBugs` then `assertNoDanglingParts`:

1. **`fixPptxgenjsBugs`** — strips the phantom `slideMaster<N>.xml` Overrides
   (N > 1) that pptxgenjs writes into `[Content_Types].xml`. pptxgenjs emits one
   per *slide* instead of per real master file, so a deck declares
   `slideMaster2.xml`, `slideMaster3.xml`, … that were never written. Those
   dangling part references are exactly what PowerPoint rejects.
2. **`assertNoDanglingParts`** — throws if any part declared in
   `[Content_Types].xml` is missing from the archive. It's a regression guard:
   if a pptxgenjs upgrade reintroduces this (or a similar) bug, the build fails
   loudly instead of shipping a deck that prompts for repair on stage.

## Critical trap — do NOT trust the OpenXML validator

Microsoft's `DocumentFormat.OpenXml` `OpenXmlValidator` is **not** a reliable
oracle for whether PowerPoint will open a file. It is stricter than, and
diverges from, PowerPoint for Mac's real parser. It flags things PowerPoint
opens perfectly:

- `<p:notesMasterIdLst>` element order in `presentation.xml`
- empty `<a:t/>` text runs in auto-generated notes slides
- non-canonical `<a:outerShdw>` attribute order

**"Fixing" any of those to satisfy the validator introduces corruption** — e.g.
reordering `notesMasterIdLst` to the schema-canonical position is itself enough
to *cause* the repair dialog. So `makeSafe` deliberately touches only the
Content_Types phantom masters and leaves everything else pptxgenjs emits alone.
A file can be SDK-valid and still trigger repair, or SDK-invalid and open fine.

## If a NEW repair trigger ever appears

The only reliable oracle is PowerPoint itself. Diagnosis technique that works:

1. Open the file in PowerPoint, let the dialog appear, click **Repair**.
2. **Save As** the repaired copy under a new name.
3. `unzip` both the original and the repaired copy; diff them part-by-part.
   Whatever PowerPoint removed or rewrote is the offending content.
4. Bisect down to the smallest reproducing deck (one shape / one slide),
   changing one variable at a time. Build every comparison file through the
   **same** pipeline — a "clean" control that used a different post-processing
   path is not a valid control.

Then narrow the `fixPptxgenjsBugs` change to *only* what PowerPoint actually
rejects, and re-verify by opening in PowerPoint — not by re-running the SDK
validator.

## Reference & example

- `reference/NOTES.md` — the full postmortem of how this was diagnosed.
- `examples/emulator-build.js` — a complete, real deck build: shared design
  system (wide 13.33×7.5 layout, per-project palette), reusable slide builders
  (title, acronym reference, diagram nodes/arrows, install card, closing), and
  `makeSafe` wired into the build pipeline. Use it as a scaffold for new decks.
