#!/usr/bin/env python3
"""Run every skill's smoke test: skills/<category>/<skill>/tests/smoke_test.py

Each test runs with the skill folder as working directory and must exit 0.
Install the skill's scripts/requirements.txt first (CI does this automatically).

  python scripts/run_skill_tests.py                 # all skills
  python scripts/run_skill_tests.py ppt-3d-popout   # one skill
"""

import subprocess
import sys

from skilllib import find_skills


def main():
    only = set(sys.argv[1:])
    failed, ran = [], 0
    for s in find_skills():
        if only and s["name"] not in only and s["dir"].name not in only:
            continue
        test = s["dir"] / "tests" / "smoke_test.py"
        if not test.exists():
            print(f"-- {s['rel']}: no tests/smoke_test.py (skipped)")
            continue
        ran += 1
        print(f"== {s['rel']}", flush=True)
        r = subprocess.run([sys.executable, str(test)], cwd=s["dir"])
        if r.returncode != 0:
            failed.append(s["rel"])
    print(f"\n{ran} smoke test(s) run, {len(failed)} failed" + (": " + ", ".join(failed) if failed else ""))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
