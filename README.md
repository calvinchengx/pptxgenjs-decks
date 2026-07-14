# calvinchengx marketplace — `pptxgenjs-decks`

A Claude Code plugin for building **PowerPoint-safe decks with pptxgenjs**.

pptxgenjs 4.x produces `.pptx` files that make PowerPoint show the "found a
problem with content … Repair" dialog on any multi-slide deck. This plugin gives
Claude (and you) the one-call fix, a build-time regression guard, and the
diagnosis knowledge so it never has to be rediscovered.

## What's inside

A single plugin, `pptxgenjs-decks`, containing the `pptxgenjs-decks` skill:

- `pptx-safe.js` — drop-in helper exporting `makeSafe(file)` (= fix + verify),
  plus `fixPptxgenjsBugs` and `assertNoDanglingParts` individually.
- `SKILL.md` — when-to-use + the workflow + the "OpenXML validator is not a
  PowerPoint oracle" trap.
- `reference/NOTES.md` — the full postmortem and diagnosis technique.
- `examples/emulator-build.js` — a complete real build (shared design system +
  reusable slide builders) using `makeSafe`, as a scaffold for new decks.

## Install

From this repo (local path):

```
/plugin marketplace add ~/calvinchengx/pptxgenjs-decks-plugin
/plugin install pptxgenjs-decks@calvinchengx
```

Or, once pushed to GitHub, point `marketplace add` at the repo URL instead. To
distribute widely, change the plugin `source` in
`.claude-plugin/marketplace.json` from the local `"./plugins/pptxgenjs-decks"`
to a `git-subdir` source (see the Claude Code marketplace docs).

## Use

Just start a deck task ("build a slide deck with pptxgenjs", "generate a
presentation in Node") and the skill activates. The core rule it enforces: call
`makeSafe()` on every `.pptx` after `writeFile()`.
