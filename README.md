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

This plugin is distributed through the **`calvinchengx` marketplace**
(https://github.com/calvinchengx/claude-plugins), which lists all of Calvin's
Claude Code plugins:

```
/plugin marketplace add calvinchengx/claude-plugins
/plugin install pptxgenjs-decks@calvinchengx
```

This repo IS the plugin (the marketplace references it by `github` source), so
`.claude-plugin/plugin.json` lives at the root and there is no per-repo
`marketplace.json`.

## Use

Just start a deck task ("build a slide deck with pptxgenjs", "generate a
presentation in Node") and the skill activates. The core rule it enforces: call
`makeSafe()` on every `.pptx` after `writeFile()`.
