"""Record explicit decisions for one deck. Progress never depends on parsing chat text."""

import argparse
import hashlib
import json
from pathlib import Path
from zipfile import BadZipFile

STEPS = ("direction", "palette", "sample")
STATE = ".jp-academic-ppt.json"


def history(project):
    f = Path(project) / STATE
    if not f.exists():
        return []
    records = json.loads(f.read_text(encoding="utf-8"))
    if [r["step"] for r in records] != list(STEPS[: len(records)]):
        raise ValueError("Invalid review order")
    return records


def next_step(project):
    return (STEPS + ("final",))[len(history(project))]


def _write(project, entries):
    f = Path(project) / STATE
    f.parent.mkdir(exist_ok=True, parents=True)
    tmp = f.with_suffix(".tmp")
    tmp.write_text(json.dumps(entries, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    tmp.replace(f)


def revise(project, step):
    """Reopen this decision and invalidate only later approvals."""
    _write(project, history(project)[: STEPS.index(step)])


def _sample(path):
    from pptx import Presentation

    from pptx.exc import PackageNotFoundError

    try:
        prs = Presentation(str(path))
    except (BadZipFile, PackageNotFoundError, KeyError) as exc:
        raise ValueError("Cannot open the sample deck") from exc
    if path.suffix.lower() != ".pptx" or len(prs.slides) != 3:
        raise ValueError("The sample must contain three slides")
    from deck_structure import require_structure

    require_structure(prs, sample=True)
    return hashlib.sha256(path.read_bytes()).hexdigest()


def approve(project, step, decision, deck=None):
    entries = history(project)
    if step not in STEPS or next_step(project) != step:
        raise ValueError("Expected " + next_step(project))
    if not decision.strip():
        raise ValueError("Record the user's decision")
    entry = dict(step=step, decision=decision.strip())
    if step == "palette" and decision.strip().isdigit():
        number = int(decision)
        catalog = json.loads(Path(__file__).with_name("palettes.json").read_text(encoding="utf-8"))
        if f"{number:02d}" not in catalog:
            raise ValueError("Use palette 01..12")
        entry["decision"] = f"{number:02d}"
        entry["colors"] = catalog[entry["decision"]]
    if step == "sample":
        if not deck:
            raise ValueError("Supply the reviewed sample via --deck")
        p = Path(deck).resolve()
        entry["file"] = str(p.relative_to(Path(project).resolve()))
        entry["sha256"] = _sample(p)
    _write(project, entries + [entry])


def skip(project, step, reason):
    """Record an explicit user waiver separately from actual approvals."""
    if step not in STEPS or next_step(project) != step or not reason.strip():
        raise ValueError("Supply the current step and the user instruction to skip it")
    _write(project, history(project) + [dict(step=step, skipped=reason.strip())])


def check(project, stage):
    if stage not in ("sample", "final") or next_step(project) != stage:
        raise ValueError("Expected " + next_step(project))
    if stage == "final":
        record = history(project)[-1]
        if not record.get("skipped") and record["sha256"] != _sample(Path(project) / record["file"]):
            raise ValueError("Sample changed. Reopen sample review.")


def save(prs, project, filename, stage, *, no_photo=False, no_table=False):
    """Use for the interactive workflow. Preserve the approved sample as a separate file."""
    from deck_structure import require_structure

    check(project, stage)
    require_structure(prs, sample=stage == "sample", no_photo=no_photo, no_table=no_table)
    dst = (Path(project) / filename).resolve()
    dst.relative_to(Path(project).resolve())
    if dst.suffix.lower() != ".pptx":
        raise ValueError("Use a .pptx file")
    if dst.exists():
        raise FileExistsError(f"Choose a new output name: {dst.name}")
    prs.save(str(dst))


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("project", type=Path)
    cmd = ap.add_subparsers(dest="cmd", required=True)
    cmd.add_parser("status")
    cmd.add_parser("revise").add_argument("step", choices=STEPS)
    cmd.add_parser("check").add_argument("step", choices=("sample", "final"))
    waive = cmd.add_parser("skip")
    waive.add_argument("step", choices=STEPS)
    waive.add_argument("reason")
    confirm = cmd.add_parser("approve")
    confirm.add_argument("step", choices=STEPS)
    confirm.add_argument("decision")
    confirm.add_argument("--deck", type=Path)
    args = ap.parse_args()
    try:
        if args.cmd == "revise":
            revise(args.project, args.step)
        elif args.cmd == "skip":
            skip(args.project, args.step, args.reason)
        elif args.cmd == "approve":
            approve(args.project, args.step, args.decision, args.deck)
        elif args.cmd == "check":
            check(args.project, args.step)
        entries = history(args.project)
        result = dict(
            next=next_step(args.project),
            confirmed=[r for r in entries if "skipped" not in r],
            skipped=[r for r in entries if "skipped" in r],
        )
        print(json.dumps(result, ensure_ascii=False))
    except (ValueError, OSError) as e:
        ap.error(str(e))


if __name__ == "__main__":
    import sys
    if hasattr(sys.stdout, "reconfigure") and not sys.stdout.isatty():
        sys.stdout.reconfigure(encoding="utf-8")
    main()
