#!/usr/bin/env python3
"""The render harness installs without bash (Windows: `bash` may be the WSL launcher, or missing).
Usage: python3 test_setup_render.py <work_dir>"""
import os
import re
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKILLS = os.path.join(ROOT, "plugins", "quicker-appraisal", "skills")
SETUP = os.path.join(SKILLS, "quicker-appraisal-template", "scripts", "setup_render.py")
work = os.path.abspath(sys.argv[1])
shutil.rmtree(work, ignore_errors=True)
os.makedirs(os.path.join(work, "bin"))


def run(args, path):
    return subprocess.run([sys.executable, SETUP, *args], capture_output=True, text=True, encoding="utf-8",
                          errors="replace", env={**os.environ, "PATH": path})


# 1. a bash that only fails, first in PATH: a fresh install still works
fake = os.path.join(work, "bin", "bash")
with open(fake, "w", newline="\n") as f:
    f.write("#!/bin/sh\necho 'Windows Subsystem for Linux has no installed distributions.'\nexit 1\n")
os.chmod(fake, 0o755)
dest = os.path.join(work, "harness")
r = run(["v3", dest], os.path.join(work, "bin") + os.pathsep + os.environ["PATH"])
assert r.returncode == 0, r.stderr
assert os.path.samefile(r.stdout.strip(), dest), r.stdout
assert os.path.isfile(os.path.join(dest, "node_modules", "easy-template-x", "package.json"))
assert os.path.isfile(os.path.join(dest, "render_check.mjs"))

# 2. no node/npm: exit 1 with the reason, no traceback
r = run(["v3", os.path.join(work, "none")], os.path.join(work, "bin"))
assert r.returncode == 1 and r.stderr.strip() == "node/npm not available", r.stderr

# 3. no script of the skills starts bash
for d, _, names in os.walk(SKILLS):
    for n in names:
        if n.endswith(".py"):
            with open(os.path.join(d, n), encoding="utf-8") as f:
                assert not re.search(r"""\[\s*["']bash["']""", f.read()), f"{n} starts bash"
print("setup_render: ok")
