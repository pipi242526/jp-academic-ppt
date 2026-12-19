"""Record explicit decisions for one deck. Progress never depends on parsing chat text."""

import argparse
import hashlib
import json
import secrets
from pathlib import Path
from zipfile import BadZipFile

STEPS = ("direction", "palette", "sample")
STATE = ".jp-academic-ppt.json"
PENDING = ".jp-academic-ppt.pending.json"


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


def _write(project, entries, filename=STATE):
    f = Path(project) / filename
    f.parent.mkdir(exist_ok=True, parents=True)
    tmp = f.with_suffix(".tmp")
    tmp.write_text(json.dumps(entries, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    tmp.replace(f)


def revise(project, step):
    """Reopen this decision and invalidate only later approvals."""
    index = STEPS.index(step)
    entries = history(project)
    if index > len(entries):
        raise ValueError("Expected " + next_step(project))
    _write(project, entries[:index])
    (Path(project) / PENDING).unlink(missing_ok=True)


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


def pending(project):
    path = Path(project) / PENDING
    if not path.exists():
        return None
    request = json.loads(path.read_text(encoding="utf-8"))
    if request["step"] != next_step(project):
        raise ValueError("Stale request. Check history and revise the current step.")
    return request


def prompt(project, step, *, proposal=None, recommend=None, deck=None, palette=None):
    """Prepare one question for the host. Creating it never approves a step."""
    if step not in STEPS or next_step(project) != step:
        raise ValueError("Expected " + next_step(project))
    if pending(project):
        raise ValueError("Waiting for reply. Use status to resume or revise to replace.")
    request = dict(step=step, id=secrets.token_hex(8))
    if palette is not None:
        if step != "direction":
            raise ValueError("Only direction can carry an explicitly supplied palette")
        request["specified_palette"] = _palette(palette)
    if step == "direction":
        if not proposal or not proposal.strip():
            raise ValueError("Supply the direction or the remaining choice with --proposal")
        request["proposal"] = proposal.strip()
        title = "制作方向按这个方案继续吗？" + request["proposal"]
        options = ["按这个方向继续", "调整内容重点", "调整视觉风格"]
    elif step == "palette":
        codes = [v.strip().zfill(2) for v in (recommend or "").split(",")]
        catalog = _catalog()
        if len(codes) != 4 or len(set(codes)) != 4 or not all(c in catalog for c in codes):
            raise ValueError("Supply four different recommended palette numbers from 01 to 12")
        title = "选哪套配色？也可以回复总览中的色号、指定配色或要求换一批。"
        options = [code + " " + catalog[code]["name"] for code in codes]
    else:
        if not deck:
            raise ValueError("Supply the displayed sample via --deck")
        path = Path(deck).resolve()
        request["file"] = str(path.relative_to(Path(project).resolve()))
        request["sha256"] = _sample(path)
        title = "看过这三页样稿后，下一步怎么做？"
        options = ["通过，制作整稿", "调整内容后再看", "调整版式后再看", "重新选配色"]
    request["questions"] = [dict(title=title, options=options)]
    _write(project, request, PENDING)
    return request


def _catalog():
    return json.loads(Path(__file__).with_name("palettes.json").read_text(encoding="utf-8"))


def _palette(decision):
    value = decision.strip()
    if not value:
        raise ValueError("Supply the user's palette")
    entry = dict(step="palette", decision=value)
    if value.isdigit():
        code = f"{int(value):02d}"
        catalog = _catalog()
        if code not in catalog:
            raise ValueError("Use palette 01..12")
        entry.update(decision=code, colors=catalog[code])
    return entry


def answer(project, request_id, choice):
    """Resolve an actual selection, never the default, a tool receipt or a timeout."""
    request = pending(project)
    if not request or request["id"] != request_id:
        raise ValueError("Missing or stale request ID")
    step = request["step"]
    options = request["questions"][0]["options"]
    choice = choice.strip()
    if step == "palette" and choice.isascii() and choice.isdecimal():
        decision = choice
    elif choice not in options:
        raise ValueError("Unrecognized choice. Keep waiting or revise this step.")
    elif step == "palette":
        decision = choice.split()[0]
    elif choice != options[0]:
        revise(project, "palette" if step == "sample" and choice == options[-1] else step)
        return
    else:
        decision = request.get("proposal", choice)
    deck = Path(project) / request["file"] if step == "sample" else None
    _record(project, step, decision, deck, request)
    (Path(project) / PENDING).unlink()


def _ready(project):
    if pending(project):
        raise ValueError("Waiting for the user's reply. Use answer or revise.")


def approve(project, step, decision, deck=None):
    """Record an explicit decision already supplied for this project."""
    _ready(project)
    _record(project, step, decision, deck)


def _record(project, step, decision, deck=None, request=None):
    entries = history(project)
    if step not in STEPS or next_step(project) != step:
        raise ValueError("Expected " + next_step(project))
    if not decision.strip():
        raise ValueError("Record the user's decision")
    entry = dict(step=step, decision=decision.strip())
    if step == "palette":
        entry = _palette(decision)
    if step == "sample":
        if not deck:
            raise ValueError("Supply the reviewed sample via --deck")
        p = Path(deck).resolve()
        entry["file"] = str(p.relative_to(Path(project).resolve()))
        entry["sha256"] = _sample(p)
        if request and entry["sha256"] != request["sha256"]:
            raise ValueError("Sample changed since display. Revise and ask again.")
    entries.append(entry)
    if request and step == "direction" and "specified_palette" in request:
        entries.append(request["specified_palette"])
    _write(project, entries)


def skip(project, step, reason):
    """Record an explicit user waiver separately from actual approvals."""
    _ready(project)
    if step not in STEPS or next_step(project) != step or not reason.strip():
        raise ValueError("Supply the current step and the user instruction to skip it")
    _write(project, history(project) + [dict(step=step, skipped=reason.strip())])


def check(project, stage):
    _ready(project)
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
    ask = cmd.add_parser("prompt")
    ask.add_argument("step", choices=STEPS)
    ask.add_argument("--proposal")
    ask.add_argument("--recommend")
    ask.add_argument("--palette", help="Palette explicitly selected by the user in advance")
    ask.add_argument("--deck", type=Path)
    reply = cmd.add_parser("answer")
    reply.add_argument("request_id")
    reply.add_argument("choice")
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
        if args.cmd == "prompt":
            prompt(args.project, args.step, proposal=args.proposal, recommend=args.recommend, deck=args.deck,
                   palette=args.palette)
        elif args.cmd == "answer":
            answer(args.project, args.request_id, args.choice)
        elif args.cmd == "revise":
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
            pending=pending(args.project),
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
