#!/usr/bin/env python3
"""pip install every skill's scripts/requirements.txt (used by CI; handy for local testing)."""

import subprocess
import sys

from skilllib import find_skills


def main():
    reqs = [s["dir"] / "scripts" / "requirements.txt" for s in find_skills()]
    reqs = [r for r in reqs if r.exists()]
    if not reqs:
        print("no requirements.txt files")
        return 0
    cmd = [sys.executable, "-m", "pip", "install"]
    for r in reqs:
        cmd += ["-r", str(r)]
    print(" ".join(cmd))
    return subprocess.call(cmd)


if __name__ == "__main__":
    sys.exit(main())
