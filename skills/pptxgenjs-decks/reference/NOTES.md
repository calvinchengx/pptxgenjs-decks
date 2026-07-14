# Notes: the PowerPoint "needs repair" dialog

This file captures a debugging session so it never has to be repeated. If a
generated `.pptx` makes PowerPoint show **"PowerPoint found a problem with
content … Repair"**, read this first.

## The one real bug (and the only fix that's needed)

**pptxgenjs 4.0.1** has a bug in `makeXmlContTypes()`: it writes one
`/ppt/slideMasters/slideMasterN.xml` `<Override>` entry into `[Content_Types].xml`
**per slide**, instead of one per actual master file. We never call
`defineSlideMaster`, so only `slideMaster1.xml` is ever written to the archive.
Every deck with more than one slide therefore *declares* `slideMaster2.xml`,
`slideMaster3.xml`, … that don't exist. **PowerPoint rejects those dangling part
references** — that is what triggers the repair dialog.

The fix (`fixPptxgenjsBugs` in `build.js`) is a single post-write step: strip
every `slideMaster<N>` Override from `[Content_Types].xml` except `slideMaster1`.
That's it. Everything else pptxgenjs emits is left exactly as-is.

`assertNoDanglingParts` (also in `build.js`) runs after the fix and **throws** if
any part declared in `[Content_Types].xml` is missing from the archive. It's a
regression guard — if a future pptxgenjs upgrade reintroduces this (or a similar
dangling-part) bug, the build fails loudly instead of shipping a broken deck.

## The trap that cost hours: the OpenXML SDK validator is NOT PowerPoint

Microsoft's `DocumentFormat.OpenXml` `OpenXmlValidator` is stricter than — and
**diverges from** — PowerPoint for Mac's actual parser. It flags things
PowerPoint happily opens:

- `<p:notesMasterIdLst>` element order in `presentation.xml` (pptxgenjs puts it
  after `<p:sldIdLst>`; the schema wants it before — PowerPoint doesn't care)
- empty `<a:t/>` text runs in the auto-generated notes slides
- non-canonical attribute order in `<a:outerShdw>`

Every one of those is **fine in PowerPoint**. "Correcting" them to satisfy the
SDK actually *introduced* corruption — reordering `notesMasterIdLst` to the
schema-canonical position is itself enough to cause the repair dialog. So:

> **Do not treat the OpenXML SDK validator as an oracle for "will PowerPoint
> open this."** A file can be SDK-valid and still trigger repair, and (as here)
> SDK-invalid yet open perfectly.

## How to actually diagnose it (if a new trigger ever appears)

The only reliable oracle is PowerPoint itself. The technique that worked:

1. Open the file in PowerPoint, let the repair dialog appear, click **Repair**.
2. **Save As** the repaired copy under a new name.
3. `unzip` both the original and the repaired copy and diff them part-by-part.
   Whatever PowerPoint *removed or rewrote* is the offending content.
4. Bisect: reproduce with the smallest possible deck (one shape / one slide),
   toggling one variable at a time, to isolate the exact trigger.

Watch for the confound that bit us: build every comparison file through the
**same** pipeline. A "clean" file that used a different post-processing path
isn't a valid control.

## Applying it in your own build

Copy `../pptx-safe.js` next to your build script and call `makeSafe()` on every
`.pptx` after `writeFile()`:

```js
const { makeSafe } = require("./pptx-safe");
await pres.writeFile({ fileName: "deck.pptx" });
await makeSafe("deck.pptx");   // fixPptxgenjsBugs + assertNoDanglingParts
```

Pin pptxgenjs to a known-good version (`"pptxgenjs": "4.0.1"`, not `^4.0.1`) so a
silent upgrade can't change the output from under you — and rely on
`assertNoDanglingParts` to catch it at build time if it ever does.

See `../examples/emulator-build.js` for a complete build using this pattern.
