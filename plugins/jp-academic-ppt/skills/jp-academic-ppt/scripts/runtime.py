"""Find a working Python command without installing packages or changing host settings."""
import os
import shlex
import shutil
import subprocess
import sys

PROBE = """
import sys, pptx, PIL
from PIL import Image
from pptx import Presentation
sys.exit(0 if sys.version_info >= (3, 10) and int(pptx.__version__.split('.')[0]) >= 1
         and int(PIL.__version__.split('.')[0]) >= 10 else 1)
"""


def detect():
    candidates = [[sys.executable], ["python3"], ["python"]]
    if os.name == "nt":
        candidates.append(["py", "-3"])
    candidates.append(["uv", "run", "--offline", "--no-project", "--with",
                       "python-pptx>=1.0", "--with", "pillow>=10", "python"])
    seen = set()
    for cmd in candidates:
        exe = shutil.which(cmd[0])
        if not exe or exe in seen:
            continue
        seen.add(exe)
        try:
            if subprocess.run(cmd + ["-c", PROBE], capture_output=True, timeout=15).returncode == 0:
                return cmd
        except (OSError, subprocess.TimeoutExpired):
            continue
    return None


if __name__ == "__main__":
    command = detect()
    if command is None:
        sys.exit("Requires Python 3.10+, python-pptx>=1.0 and Pillow>=10. See README.")
    if os.name == "nt":
        print(" ".join(f'"{arg}"' if ">" in arg or " " in arg else arg for arg in command))
    else:
        print(shlex.join(command))
