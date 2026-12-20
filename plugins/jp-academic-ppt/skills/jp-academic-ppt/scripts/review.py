"""Shared review state. The host displays one question and relays a real reply."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import secrets
from types import SimpleNamespace
from zipfile import BadZipFile

STEPS = ("direction", "palette", "sample")
STATE = ".jp-academic-ppt.json"
PENDING = ".jp-academic-ppt.pending.json"  # read-only legacy input


def _load(project):
    root = Path(project)
    path = root / STATE
    data = json.loads(path.read_text(encoding="utf-8-sig")) if path.exists() else []
    if isinstance(data, list):
        old = root / PENDING
        card = json.loads(old.read_text(encoding="utf-8")) if old.exists() else None
        data = dict(version=2, history=data, pending=card)
        if card and "specified_palette" in card:
            data["palette"] = card["specified_palette"]
    if not isinstance(data, dict) or data.get("version") != 2 or not isinstance(data.get("history"), list):
        raise ValueError("Unknown project format")
    entries = data["history"]
    if len(entries) > len(STEPS) or [r.get("step") for r in entries] != list(STEPS[:len(entries)]):
        raise ValueError("Invalid review order")
    if data.get("pending") and data["pending"]["step"] != _next(data):
        raise ValueError("Stale pending question. Review the project record.")
    return data


def _write(project, data):
    path = Path(project) / STATE
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    tmp.replace(path)


def _next(data):
    return (STEPS + ("final",))[len(data["history"])]


def history(project):
    return _load(project)["history"]


def next_step(project):
    return _next(_load(project))


def pending(project):
    return _load(project).get("pending")


def status(project):
    data = _load(project)
    step = _next(data)
    entries = data.pop("history")
    return dict(next=step, **data,
                confirmed=[r for r in entries if "skipped" not in r],
                skipped=[r for r in entries if "skipped" in r])


def _ready(data, step):
    if data.get("pending"):
        raise ValueError("Waiting for reply. Resume with status, answer or revise.")
    if _next(data) != step:
        raise ValueError("Expected " + _next(data))


def _reset(data, step):
    index = STEPS.index(step)
    entries = data["history"]
    if index > len(entries):
        raise ValueError("Expected " + _next(data))
    if step == "direction" and len(entries) > 1:
        data["palette"] = entries[1]
    if step == "palette":
        data.pop("palette", None)
    del entries[index:]
    data["pending"] = None
    if step == "direction":
        data.pop("saved_agenda", None)
    data.pop("checks", None)
    data.pop("files", None)


def revise(project, step):
    data = _load(project)
    _reset(data, step)
    _write(project, data)


def plan(project, pages=None, requirements=None, *, custom_sample=None, agenda=None):
    """Store constraints without approving a review step."""
    from chapters import agenda_labels, page_plan
    data = _load(project)
    if pages is not None:
        page_plan(pages)
    if agenda is not None:
        agenda = agenda_labels(agenda)
    for field, value in (("requirements", requirements), ("chapter_pages", pages),
                         ("agenda", agenda), ("custom_sample", custom_sample)):
        if value is None or data.get(field) == value:
            continue
        if data.get("pending") or _next(data) == "final":
            raise ValueError("Reopen the affected review before changing the plan")
        data[field] = value
    if (data.get("agenda") and data.get("chapter_pages")
            and len(data["agenda"]) != len(data["chapter_pages"])):
        raise ValueError("目录标题数与章节页段数不符")
    _write(project, data)


def _catalog():
    return json.loads(Path(__file__).with_name("palettes.json").read_text(encoding="utf-8"))


def _palette(decision):
    value = decision.strip()
    if not value:
        raise ValueError("Supply the user's palette")
    entry = dict(step="palette", decision=value)
    if re.fullmatch(r"(?:0?[1-9]|1[0-2])\s+.+", value):
        code, label = value.split(maxsplit=1)
        if label in (_catalog()[code.zfill(2)]["name"], _catalog()[code.zfill(2)]["name"].split()[0]):
            value = code
    if value.isdecimal():
        code = f"{int(value):02d}"
        catalog = _catalog()
        if code not in catalog:
            raise ValueError("Use palette 01..12")
        entry.update(decision=code, colors=catalog[code])
    elif re.fullmatch(r"#[a-fA-F0-9]{6}", value):
        from render_palette_sampler import custom_palette
        entry["colors"] = custom_palette(SimpleNamespace(main=value, accent=None))
    elif value.startswith("#"):
        raise ValueError("Use #RRGGBB")
    return entry


def _sample(project, deck, data):
    from pptx import Presentation
    from pptx.exc import PackageNotFoundError
    from deck_structure import require_structure, sample_signature
    if not deck:
        raise ValueError("Supply the displayed sample via --deck")
    path = Path(deck).resolve()
    if path.suffix.lower() != ".pptx":
        raise ValueError("Use a .pptx sample")
    filename = path.relative_to(Path(project).resolve()).as_posix()
    try:
        prs = Presentation(str(path))
    except (BadZipFile, PackageNotFoundError, KeyError) as exc:
        raise ValueError("Cannot open the sample deck") from exc
    require_structure(prs, sample=True, **rules(data, True))
    return dict(file=filename, sha256=hashlib.sha256(path.read_bytes()).hexdigest(),
                signature=sample_signature(prs))


def _rules(data):
    palette = next((r.get("colors") for r in data["history"] if r["step"] == "palette"), None)
    return dict(chapter_pages=data.get("chapter_pages"), agenda=data.get("agenda") or data.get("saved_agenda"),
                palette=palette,
                custom_sample=data.get("custom_sample", False))


def prompt(project, step, *, proposal=None, recommend=None, deck=None, palette=None):
    data = _load(project)
    _ready(data, step)
    request = dict(step=step, id=secrets.token_hex(8))
    if palette is not None:
        if step != "direction":
            raise ValueError("Only direction can carry a palette")
        data["palette"] = _palette(palette)
    if step == "direction":
        if not proposal or not proposal.strip():
            raise ValueError("Supply the remaining choice with --proposal")
        request["proposal"] = proposal.strip()
        title = "制作方向按这个方案继续吗？" + request["proposal"]
        options = ["按这个方向继续", "调整内容重点", "调整视觉风格"]
    elif step == "palette":
        codes = [v.strip().zfill(2) for v in (recommend or "").split(",")]
        catalog = _catalog()
        if len(codes) != 4 or len(set(codes)) != 4 or not all(c in catalog for c in codes):
            raise ValueError("Supply four different palette numbers from 01 to 12")
        title = "选哪套配色？也可回复色号、#RRGGBB、换一批、沿用原稿或返回上一步。"
        options = [code + " " + catalog[code]["name"] for code in codes]
    elif step == "sample":
        request.update(_sample(project, deck, data))
        data.setdefault("files", {})[request["file"]] = "sample"
        title = "看过这三页样稿后，下一步怎么做？"
        options = ["通过，制作整稿", "调整内容后再看", "调整版式后再看", "重新选配色"]
    else:
        raise ValueError("Review complete")
    request["questions"] = [dict(title=title, options=options)]
    data["pending"] = request
    _write(project, data)
    return request


def _record(project, data, step, decision, deck=None, request=None, waived=False):
    if step not in STEPS or not decision.strip():
        raise ValueError("Supply the user's decision")
    entry = dict(step=step, decision=decision.strip())
    if waived:
        entry = dict(step=step, skipped=decision.strip())
    elif step == "palette":
        entry = _palette(decision)
    elif step == "sample":
        entry.update(_sample(project, deck, data))
        if request and entry["sha256"] != request["sha256"]:
            raise ValueError("Sample changed since display. Revise and ask again.")
        data.setdefault("files", {})[entry["file"]] = "sample"
    data["history"].append(entry)
    if step == "direction" and data.get("palette"):
        data["history"].append(data.pop("palette"))
    data["pending"] = None
    _write(project, data)


def answer(project, request_id, choice):
    data = _load(project)
    request = data.get("pending")
    if not request or request["id"] != request_id:
        raise ValueError("Missing or stale request ID")
    step = request["step"]
    options = request["questions"][0]["options"]
    choice = choice.strip()
    back = {"返回上一步": {"direction": "direction", "palette": "direction", "sample": "palette"}[step],
            "修改方向": "direction"}
    if step == "palette":
        back.update({"换一批": step, "自定义颜色": step})
    if step == "sample":
        back.update({"修改样稿": step, "重新选配色": "palette"})
    if choice in back or (step != "palette" and choice in options[1:]):
        _reset(data, back.get(choice, step))
        _write(project, data)
        return
    if step == "palette":
        ordinal = re.fullmatch(r"第\s*([1-4一二三四])\s*(?:个|套|组|项|款)?", choice)
        if ordinal:
            pos = ordinal[1].translate(str.maketrans("一二三四", "1234"))
            choice = options[int(pos) - 1]
        if choice in options:
            choice = choice.split()[0]
        if not (choice.isdecimal() or choice in ("沿用原稿", "沿用参考稿") or choice.startswith("#")):
            raise ValueError("Unrecognized palette. Keep waiting.")
    elif choice != options[0]:
        raise ValueError("Unrecognized choice. Keep waiting.")
    deck = Path(project) / request["file"] if step == "sample" else None
    _record(project, data, step, request.get("proposal", choice), deck, request)


def approve(project, step, decision, deck=None):
    data = _load(project)
    _ready(data, step)
    _record(project, data, step, decision, deck)


def skip(project, step, reason):
    data = _load(project)
    _ready(data, step)
    _record(project, data, step, reason, waived=True)


def check(project, stage):
    data = _load(project)
    _ready(data, stage)
    if stage not in ("sample", "final"):
        raise ValueError("Expected sample or final")
    if stage == "final":
        record = data["history"][-1]
        if not record.get("skipped"):
            file = (Path(project) / record["file"]).resolve()
            file.relative_to(Path(project).resolve())
            if not file.is_file() or record["sha256"] != hashlib.sha256(file.read_bytes()).hexdigest():
                raise ValueError("Sample changed. Reopen sample review.")
    return data


def rules(data, sample):
    opts = _rules(data)
    opts.update(data.get("media", {}))
    if not sample and len(data["history"]) == 3:
        opts["approved"] = data["history"][-1].get("signature")
    return opts


def save(prs, project, filename, stage, *, no_photo=None, no_table=None):
    from deck_structure import require_structure, deck_agenda
    data = check(project, stage)
    dst = (Path(project) / filename).resolve()
    relative = dst.relative_to(Path(project).resolve()).as_posix()
    if dst.suffix.lower() != ".pptx":
        raise ValueError("Use a .pptx file")
    if dst.exists():
        raise FileExistsError(f"Choose a new output name: {dst.name}")
    sample = stage == "sample"
    if not sample and getattr(prs, "_jp_chapters", None) and not data.get("chapter_pages"):
        from chapters import ranges
        data["chapter_pages"] = ranges(prs._jp_chapters)
    for key, flag in (("no_photo", no_photo), ("no_table", no_table)):
        if flag is not None:
            data.setdefault("media", {})[key] = flag
    require_structure(prs, sample=sample, **rules(data, sample))
    if not sample and not data.get("agenda"):
        # Preserve older projects without claiming a user approved the extracted list.
        data["saved_agenda"] = deck_agenda(prs)
    dst.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(dst))
    data.setdefault("files", {})[relative] = stage
    data.get("checks", {}).pop(relative, None)
    _write(project, data)


def for_deck(path, project=None):
    """Auto-load only registered files, never apply another project's rules by accident."""
    path = Path(path).resolve()
    roots = [Path(project).resolve()] if project else [path.parent]
    for root in roots:
        data = _load(root)
        if project or path.relative_to(root).as_posix() in data.get("files", {}):
            return root, data
    return None, None


def record_check(root, path, issues, suggestions, previews):
    data = _load(root)
    name = Path(path).resolve().relative_to(root).as_posix()
    data.setdefault("checks", {})[name] = dict(
        sha256=hashlib.sha256(Path(path).read_bytes()).hexdigest(),
        issues=issues, suggestions=suggestions, previews=previews)
    _write(root, data)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("project", type=Path)
    cmd = ap.add_subparsers(dest="cmd", required=True)
    cmd.add_parser("status")
    config = cmd.add_parser("plan")
    config.add_argument("--pages", nargs="+")
    config.add_argument("--agenda", nargs="+", help="Ordered titles without chapter numbers")
    config.add_argument("--requirements")
    config.add_argument("--custom-sample", action=argparse.BooleanOptionalAction, default=None)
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
        if args.cmd == "plan":
            plan(args.project, args.pages, args.requirements, custom_sample=args.custom_sample, agenda=args.agenda)
        elif args.cmd == "prompt":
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
        print(json.dumps(status(args.project), ensure_ascii=False))
    except (ValueError, OSError) as e:
        ap.error(str(e))


if __name__ == "__main__":
    import sys
    if hasattr(sys.stdout, "reconfigure") and not sys.stdout.isatty():
        sys.stdout.reconfigure(encoding="utf-8")
    main()
