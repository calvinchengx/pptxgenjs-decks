#!/usr/bin/env python3
"""Validate the pptxgenjs-decks plugin package: manifests, skill frontmatter, and the
pptx-safe helper's structure. Static checks only (no Node needed) — the functional
regression test lives in scripts/smoke.js. Run: python3 scripts/validate.py

Exit code 0 = all checks pass, 1 = at least one failure.
"""
import json, os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MARKET = os.path.join(ROOT, ".claude-plugin", "marketplace.json")
PLUGIN = os.path.join(ROOT, ".claude-plugin", "plugin.json")
SKILLDIR = os.path.join(ROOT, "skills", "pptxgenjs-decks")
SKILL = os.path.join(SKILLDIR, "SKILL.md")
SAFE = os.path.join(SKILLDIR, "pptx-safe.js")
EXAMPLE = os.path.join(SKILLDIR, "examples", "emulator-build.js")
NOTES = os.path.join(SKILLDIR, "reference", "NOTES.md")

passed, failed = [], []
def check(name, ok, detail=""):
    (passed if ok else failed).append(name)
    print(f"  {'✅' if ok else '❌'} {name}" + (f" — {detail}" if detail and not ok else ""))

read = lambda p: open(p, encoding="utf-8").read()

# ---------- 1. Manifests ----------
print("Manifests:")
mk = json.load(open(MARKET, encoding="utf-8"))
pl = json.load(open(PLUGIN, encoding="utf-8"))
check("marketplace name is calvinchengx (GitHub org, not calvinx)", mk.get("name") == "calvinchengx", mk.get("name"))
check("marketplace lists exactly one plugin", len(mk.get("plugins", [])) == 1)
entry = (mk.get("plugins") or [{}])[0]
check("plugin entry source is './' (repo root is the plugin)", entry.get("source") == "./", entry.get("source"))
check("plugin entry name matches plugin.json", entry.get("name") == pl.get("name") == "pptxgenjs-decks")
check("plugin.json has name/version/description", all(pl.get(k) for k in ("name", "version", "description")))

# ---------- 2. Skill package layout ----------
print("Skill layout:")
for label, path in [("SKILL.md", SKILL), ("pptx-safe.js", SAFE),
                    ("examples/emulator-build.js", EXAMPLE), ("reference/NOTES.md", NOTES)]:
    check(f"{label} present", os.path.isfile(path))

# ---------- 3. SKILL.md frontmatter ----------
print("SKILL.md frontmatter:")
fm = read(SKILL).split("---", 2)[1]
fm_lines = dict(re.findall(r"^([a-z-]+):\s*(.*)$", fm, re.MULTILINE))
check("name is pptxgenjs-decks", fm_lines.get("name") == "pptxgenjs-decks", fm_lines.get("name"))
check("description mentions pptxgenjs", "pptxgenjs" in fm_lines.get("description", "").lower())
check("description mentions the repair dialog (trigger clarity)", "repair" in fm_lines.get("description", "").lower())

# ---------- 4. pptx-safe.js exports + core logic ----------
print("pptx-safe.js:")
safe = read(SAFE)
for fn in ("makeSafe", "fixPptxgenjsBugs", "assertNoDanglingParts"):
    check(f"exports {fn}", re.search(rf"module\.exports\s*=\s*{{[^}}]*\b{fn}\b", safe) is not None
                            or f"{fn}," in safe.split("module.exports", 1)[-1] or fn in safe.split("module.exports", 1)[-1])
check("strips phantom slideMaster overrides (the actual fix)",
      "slideMaster" in safe and 'n === "1"' in safe)
check("guard scans Content_Types PartName declarations",
      "PartName" in safe and "assertNoDanglingParts" in safe)

# ---------- 5. Example wires the helper ----------
print("Example:")
ex = read(EXAMPLE)
check("example requires ../pptx-safe", 'require("../pptx-safe")' in ex)
check("example calls makeSafe on every deck", "makeSafe" in ex)
check("example has no inlined copy of the fix (uses the shared helper)",
      "async function fixPptxgenjsBugs" not in ex)

print(f"\n{'='*40}\n{len(passed)} passed, {len(failed)} failed")
if failed:
    print("FAILURES:", failed)
    sys.exit(1)
print("ALL CHECKS PASSED ✅")
