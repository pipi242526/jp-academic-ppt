"""Release check on the Git index only. Report locations, never matched content."""
from pathlib import Path
import re
import subprocess
import unittest
import unicodedata

ROOT = Path(__file__).resolve().parents[1]
PATTERNS = {
    "student ID": r"(?<!\d)(?:19|20)\d{2}[A-Za-z]{2}\d{4,6}(?!\d)",
    "home path": r"(?i)(?:/(?:Users|home)/|[a-z]:[\\/]+Users[\\/]+)[^\s/\\]+",
    "email": r"[\w.+-]+@[\w.-]+\.[a-zA-Z]{2,}\b",
    "local document": r"(?i)\.(?:pptx?|docx?|xlsx?|heic|key|pages|zip|bundle|pdf)$",
}


def findings(name, content):
    text = unicodedata.normalize("NFKC", name + "\n" + content.decode("utf-8", "replace"))
    for label, pattern in PATTERNS.items():
        if re.search(pattern, name if label == "local document" else text):
            yield label


class PrivacyCheck(unittest.TestCase):
    def test_patterns(self):
        for sample in ("20" + "00AB1234", "/Users" + "/example", "a@" + "b.invalid", "draft.pptx"):
            self.assertTrue(list(findings(sample, b"")))
        self.assertFalse(list(findings("docs/example.md", b"v1.7.2 2026-12-20")))

    @unittest.skipUnless((ROOT / ".git").exists(), "Source archive has no Git index")
    def test_release_index(self):
        def git(*args):
            return subprocess.check_output(["git", *args], cwd=ROOT)

        failures = []
        for entry in git("ls-files", "--stage", "-z").split(b"\0"):
            if entry:
                meta, path = entry.split(b"\t", 1)
                oid = meta.split()[1].decode()
                for label in findings(path.decode(errors="replace"), git("cat-file", "blob", oid)):
                    failures.append(f"{oid[:10]} ({label})")
        self.assertFalse(failures, "Review staged blobs: " + ", ".join(failures))


if __name__ == "__main__":
    unittest.main()
