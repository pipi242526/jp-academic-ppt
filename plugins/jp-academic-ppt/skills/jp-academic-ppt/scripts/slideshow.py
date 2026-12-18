"""Replay trusted local .pptx copies in PowerPoint. Never edit the source or send global keys."""
import argparse
import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time
import uuid

from PIL import Image, ImageChops
from pptx import Presentation


def steps(prs):
    """One entry per visible page and per main-sequence click on a single object."""
    for number, slide in enumerate(prs.slides, 1):
        if slide._element.get("show", "1").lower() in ("0", "false", "off"):
            continue
        yield number, 0, None
        objects = {str(t.shape_id): t for t in slide.shapes}
        clicks = slide._element.xpath("./p:timing//p:cTn[@nodeType='clickEffect']")
        for k, click in enumerate(clicks, 1):
            ids = {t.get("spid") for t in click.xpath(".//p:spTgt", namespaces=click.nsmap)}
            if len(ids) != 1 or not ids.issubset(objects):
                raise ValueError(f"P{number}: unsupported or missing animation target")
            shape = objects[ids.pop()]
            yield number, k, (shape.left / prs.slide_width, shape.top / prs.slide_height,
                              shape.width / prs.slide_width, shape.height / prs.slide_height)


def region_change(before, after, rect):
    """Measure the expected shape only. The slide fills the client area with letterboxing."""
    if before.size != after.size:
        raise ValueError("Slideshow window changed size")
    w, h = before.size
    x, y, dx, dy = rect
    area = (max(0, round(x*w)), max(0, round(y*h)), min(w, round((x+dx)*w)), min(h, round((y+dy)*h)))
    diff = ImageChops.difference(before.crop(area).convert("RGB"), after.crop(area).convert("RGB"))
    mask = diff.convert("L").point(lambda v: 255 if v > 22 else 0)
    return mask.histogram()[255]


class Mac:
    pixels = True

    def call(self, mode):
        return subprocess.check_output(["osascript", Path(__file__).with_name("powerpoint_mac.applescript"),
                                        mode, self.name], timeout=40, text=True).strip()

    def start(self, path):
        self.name = path.name
        self.version = self.call("check")
        subprocess.run(["open", "-b", "com.microsoft.Powerpoint", path], check=True, timeout=20)
        return int(self.call("start"))

    def advance(self):
        return int(self.call("advance"))

    def capture(self, dest, aspect):
        # Query only this run's PowerPoint show. Do not fall back to a desktop screenshot.
        query = '''ObjC.import("CoreGraphics")
        function run(args) {
          let windows = ObjC.deepUnwrap(ObjC.castRefToObject($.CGWindowListCopyWindowInfo(17,0)))
          return JSON.stringify(windows.filter(w=>w.kCGWindowOwnerName==="Microsoft PowerPoint"
            && (w.kCGWindowName||"").includes("["+args[0]+"]"))
            .map(w=>[w.kCGWindowNumber,w.kCGWindowBounds.Width]))
        }'''
        matches = json.loads(subprocess.check_output(
            ["osascript", "-l", "JavaScript", "-e", query, self.name], timeout=10))
        if len(matches) != 1:
            raise RuntimeError("Cannot identify the show window. Check macOS screen capture access.")
        wid, points = matches[0]
        subprocess.run(["screencapture", "-o", "-x", "-l"+str(wid), dest], check=True, timeout=15)
        with Image.open(dest) as image:
            w, h = image.size
            bar = round(30 * w / points)
            width = min(w, round((h-bar)*aspect))
            height = round(width/aspect)
            left = (w-width)//2
            top = bar+(h-bar-height)//2
            frame = image.crop((left, top, left+width, top+height)).convert("RGB")
        frame.thumbnail((1600, 1200))
        frame.save(dest)
        return frame

    def close(self):
        self.call("close")


class Windows:
    """Optional COM position checks only. No input injection or desktop recording."""
    pixels = False
    presentation = window = None

    def start(self, path):
        from win32com.client import Dispatch
        app = Dispatch("PowerPoint.Application")
        self.version = app.Version
        if app.SlideShowWindows.Count:
            raise RuntimeError("A slide show is already open")
        self.presentation = app.Presentations.Open(str(path), True, False, False)
        settings = self.presentation.SlideShowSettings
        settings.ShowType = 2  # ppShowTypeWindow
        settings.AdvanceMode = 1
        settings.RangeType = 1
        self.window = settings.Run()
        time.sleep(1)
        return self.window.View.Slide.SlideIndex

    def advance(self):
        self.window.View.Next()
        time.sleep(.8)
        return self.window.View.Slide.SlideIndex

    def close(self):
        try:
            if self.window is not None:
                self.window.View.Exit()
        finally:
            if self.presentation is not None:
                self.presentation.Close()


def replay(path, output, driver):
    if path.suffix.lower() != ".pptx":
        raise ValueError("Use a trusted local .pptx")
    prs = Presentation(str(path))
    sequence = list(steps(prs))
    if not sequence:
        raise ValueError("No visible slides")
    output.mkdir(parents=True, exist_ok=False)
    report = dict(sha256=hashlib.sha256(path.read_bytes()).hexdigest(), frames=[],
                  status="incomplete", engine=type(driver).__name__)
    previous = None
    with tempfile.TemporaryDirectory() as temp:
        copy = Path(temp) / ("jp-test-" + uuid.uuid4().hex[:12] + ".pptx")
        shutil.copyfile(path, copy)
        try:
            for index, (expected, click, rect) in enumerate(sequence):
                actual = driver.start(copy) if index == 0 else driver.advance()
                if index == 0:
                    report["version"] = getattr(driver, "version", None)
                row = dict(page=expected, click=click, observed=actual)
                report["frames"].append(row)
                if actual != expected:
                    raise RuntimeError(f"Expected P{expected} after click {click}, found P{actual}")
                if driver.pixels:
                    dest = output / f"page{expected:02d}-step{click:02d}.png"
                    frame = driver.capture(dest, prs.slide_width / prs.slide_height)
                    if rect:
                        count = region_change(previous, frame, rect)
                        row["changed_pixels"] = count
                        if count < 24:
                            raise RuntimeError(f"P{expected} click {click}: no clear target change")
                    previous = frame
                print(json.dumps(row), flush=True)
            report["status"] = "target_changes_observed" if driver.pixels else "positions_only"
        finally:
            try:
                driver.close()
            except Exception:
                report["status"] = "cleanup_failed"
                raise
            finally:
                (output / "playback.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path)
    parser.add_argument("output", type=Path)
    options = parser.parse_args()
    if sys.platform not in ("darwin", "win32"):
        parser.error("Desktop PowerPoint required. Use office_preview.py for static rendering.")
    replay(options.deck, options.output, Mac() if sys.platform == "darwin" else Windows())
