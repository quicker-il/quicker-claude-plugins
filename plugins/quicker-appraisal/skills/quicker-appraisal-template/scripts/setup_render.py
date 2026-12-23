#!/usr/bin/env python3
"""
One-time setup of the render harness outside the skill folder.

Usage:
    python3 setup_render.py [v3|v8] [target_dir]

  v3 (default)  Quicker production (master) - easy-template-x 3.2.1.
  v8            Quicker branch feat/easy-template-x-v8 - easy-template-x 8; validates image placeholders and
                [% %] tag options (plus Quicker's image plugin, when a local copy is present - see below).
Prints the harness directory. Needs node + npm and network access to the npm registry; exits 1 (with a
message on stderr) when they are missing - the skill then falls back to lint-only checks.

Python and not a shell script: on Windows `bash` is often the WSL launcher (C:/Windows/System32/bash.exe),
which fails when no Linux distribution is installed, or there is no bash at all.
"""
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
IMAGE_PLUGIN = "word-image-plugin.cjs"


class HarnessUnavailable(Exception):
    pass


def installed_major(dest):
    try:
        with open(os.path.join(dest, "node_modules", "easy-template-x", "package.json"), encoding="utf-8") as f:
            return json.load(f)["version"].split(".")[0]
    except (OSError, ValueError, KeyError):
        return None


def setup(engine="v3", dest=None):
    """Prepare the harness of one engine and return its directory; HarnessUnavailable says why it can't."""
    npm = shutil.which("npm")                       # the full path: on Windows it is npm.cmd
    if not (npm and shutil.which("node")):
        raise HarnessUnavailable("node/npm not available")
    dest = os.path.abspath(dest or os.path.join(os.path.expanduser("~"), f".qtpl-render-{engine}"))
    os.makedirs(dest, exist_ok=True)
    shutil.copyfile(os.path.join(HERE, "package.v3.json" if engine == "v3" else "package.json"),
                    os.path.join(dest, "package.json"))
    shutil.copyfile(os.path.join(HERE, "render_check.mjs"), os.path.join(dest, "render_check.mjs"))
    # Quicker image plugin: optional, not shipped in the public plugin (engine 7+ only). Drop a copy of
    # Quicker's server image plugin here as quicker/word-image-plugin.cjs to test grids/frames (gitignored).
    src, dst = os.path.join(HERE, "quicker", IMAGE_PLUGIN), os.path.join(dest, IMAGE_PLUGIN)
    if os.path.isfile(src):
        shutil.copyfile(src, dst)
    elif os.path.exists(dst):
        os.remove(dst)
    if installed_major(dest) != engine.lstrip("v"):
        r = subprocess.run([npm, "install", "--loglevel=error", "--no-audit", "--no-fund"], cwd=dest,
                           capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode != 0:
            raise HarnessUnavailable(f"npm install failed in {dest}: {(r.stderr or r.stdout).strip()[-200:]}")
    return dest


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    try:
        print(setup(*sys.argv[1:3]))
    except HarnessUnavailable as e:
        sys.exit(str(e))
