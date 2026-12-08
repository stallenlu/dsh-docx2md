#!/usr/bin/env python3
"""browser_probe.py -- deterministic regression for canvas._browsers().

The old implementation only checked PATH plus WSL/macOS hard-coded paths.
On native Windows, msedge/chrome are NOT in PATH, so canvas rendering always
failed with "no headless browser found". This test simulates Program Files
locations on any OS, so the bug is reproducible on Linux CI too.

Usage: python test/browser_probe.py    (exit 0 = all pass)
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "py"))
import canvas

fail = 0


def check(name, cond):
    global fail
    if cond:
        print("  ok   " + name)
    else:
        print("  FAIL " + name)
        fail += 1


orig_which = canvas.shutil.which
orig_isfile = canvas.os.path.isfile
orig_env = dict(os.environ)
try:
    fake_pf = os.path.join(os.sep, "opt", "Program Files")
    fake_pf86 = os.path.join(os.sep, "opt", "Program Files (x86)")
    fake_local = os.path.join(os.sep, "opt", "AppData", "Local")
    edge86 = os.path.join(fake_pf86, "Microsoft", "Edge", "Application", "msedge.exe")
    chrome = os.path.join(fake_pf, "Google", "Chrome", "Application", "chrome.exe")
    local_edge = os.path.join(fake_local, "Microsoft", "Edge", "Application", "msedge.exe")
    present = {edge86, chrome, local_edge}

    canvas.shutil.which = lambda name: None
    canvas.os.path.isfile = lambda path: path in present
    os.environ["ProgramFiles(x86)"] = fake_pf86
    os.environ["ProgramFiles"] = fake_pf
    os.environ["LOCALAPPDATA"] = fake_local
    got = canvas._browsers()
    check("native Edge (Program Files x86) discovered", edge86 in got)
    check("native Chrome (Program Files) discovered", chrome in got)
    check("LOCALAPPDATA Edge discovered", local_edge in got)
    check("dedup preserves uniqueness", len(got) == len(set(got)))

    canvas.shutil.which = lambda name: ("/fake/which/" + name if name == "chromium" else None)
    check("PATH browser retained", "/fake/which/chromium" in canvas._browsers())

    canvas.shutil.which = lambda name: None
    canvas.os.path.isfile = lambda path: False
    check("empty list when nothing found", canvas._browsers() == [])
finally:
    canvas.shutil.which = orig_which
    canvas.os.path.isfile = orig_isfile
    os.environ.clear()
    os.environ.update(orig_env)

print("RESULT:", "PASS" if fail == 0 else "FAIL(%d)" % fail)
sys.exit(fail)
