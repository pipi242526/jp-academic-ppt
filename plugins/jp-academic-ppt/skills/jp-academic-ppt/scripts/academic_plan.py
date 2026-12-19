"""Resolve optional local skill entry points. No host scans, installations or writes."""

import argparse
import json
from pathlib import Path
import re

BUILTIN = Path(__file__).resolve().parents[1] / "references"
WRITING = {
    "structure": "research-structure.md",
    "evidence": "argument-evidence.md",
    "language": "japanese-writing.md",
}


def readable(path):
    try:
        return path.is_file() and bool(path.read_text(encoding="utf-8-sig").strip())
    except (OSError, UnicodeError):
        return False


def plan(paths=(), *, task="academic"):
    if task == "visual":
        return {}
    skills = {}
    for path in paths:
        root = Path(path)
        if root.is_file() and root.name == "SKILL.md":
            root = root.parent
        entry = root / "SKILL.md"
        if not readable(entry):
            continue
        header = entry.read_text(encoding="utf-8-sig").split("---", 2)
        if len(header) != 3 or header[0].strip():
            continue
        name = re.search(r'(?m)^name:\s*["\x27]?([\w:-]+)', header[1])
        if name and header[2].strip():
            skills.setdefault(name[1].lower().split(":")[-1], root)

    def resolve(key, filename):
        if key in skills:
            ref = skills[key] / "references" / filename
            if readable(ref):
                return {"provider": key, "entry": str(skills[key] / "SKILL.md"), "reference": str(ref)}
        fallback = BUILTIN / ("academic-reading.md" if key == "academic-study" else "academic-writing.md")
        if not readable(fallback):
            raise FileNotFoundError(fallback)
        return {"provider": "builtin", "reference": str(fallback)}

    if "cf-r" in skills:
        reading = {"provider": "cf-r", "entry": str(skills["cf-r"] / "SKILL.md")}
    else:
        reading = resolve("academic-study", "cf-r.md")
    return {
        "reading": reading,
        "writing": {
            section: resolve("academic-writing", filename) for section, filename in WRITING.items()
        },
    }


if __name__ == "__main__":
    import sys
    if hasattr(sys.stdout, "reconfigure") and not sys.stdout.isatty():
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--skill", type=Path, action="append", default=[])
    parser.add_argument("--task", choices=["academic", "visual"], default="academic")
    options = parser.parse_args()
    print(json.dumps(plan(options.skill, task=options.task), ensure_ascii=False, indent=2))
