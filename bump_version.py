# -*- coding: utf-8 -*-
"""Bump the application version in version.py (and stamp today's date).

Usage:
    python bump_version.py patch            1.4   -> 1.4.1     1.4.1 -> 1.4.2
    python bump_version.py minor            1.4.2 -> 1.5
    python bump_version.py major            1.4.2 -> 2.0
    python bump_version.py patch --stage    also `git add version.py` (used by the git hook)
    python bump_version.py --install-hook   install a git pre-commit hook that runs `patch --stage`
    python bump_version.py --show           print the current version
"""

import re
import stat
import subprocess
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent
VERSION_FILE = ROOT / "version.py"
HOOK_MARK = "# mizan-auto-version"


def read_version() -> tuple[list[int], str]:
    text = VERSION_FILE.read_text(encoding="utf-8")
    match = re.search(r'APP_VERSION\s*=\s*"([\d.]+)"', text)
    if not match:
        raise SystemExit("version.py: APP_VERSION not found")
    return [int(part) for part in match.group(1).split(".")], text


def bump(parts: list[int], kind: str) -> list[int]:
    parts = (parts + [0, 0, 0])[:3]
    major, minor, patch = parts
    if kind == "major":
        major, minor, patch = major + 1, 0, 0
    elif kind == "minor":
        minor, patch = minor + 1, 0
    else:
        patch += 1
    return [major, minor, patch]


def format_version(parts: list[int]) -> str:
    major, minor, patch = parts
    return f"{major}.{minor}" if patch == 0 else f"{major}.{minor}.{patch}"


def write_version(version: str, text: str) -> None:
    text = re.sub(r'APP_VERSION\s*=\s*"[\d.]+"', f'APP_VERSION = "{version}"', text)
    text = re.sub(r'LAST_UPDATE\s*=\s*"[\d-]+"', f'LAST_UPDATE = "{date.today().isoformat()}"', text)
    VERSION_FILE.write_text(text, encoding="utf-8")


def install_hook() -> None:
    hooks = ROOT / ".git" / "hooks"
    if not hooks.is_dir():
        raise SystemExit("No .git folder here: run `git init` first, then re-run --install-hook")
    hook = hooks / "pre-commit"
    existing = hook.read_text(encoding="utf-8") if hook.exists() else "#!/bin/sh\n"
    if HOOK_MARK in existing:
        print("Hook already installed")
        return
    python = Path(sys.executable).as_posix()
    existing += f'\n{HOOK_MARK}\n"{python}" bump_version.py patch --stage || exit 1\n'
    hook.write_text(existing, encoding="utf-8")
    hook.chmod(hook.stat().st_mode | stat.S_IEXEC)
    print("Installed pre-commit hook: every commit bumps the patch version")


def main(argv: list[str]) -> int:
    if "--install-hook" in argv:
        install_hook()
        return 0
    parts, text = read_version()
    if "--show" in argv or not argv:
        print(format_version((parts + [0, 0, 0])[:3]))
        return 0
    kind = next((a for a in argv if a in ("major", "minor", "patch")), "patch")
    new_version = format_version(bump(parts, kind))
    write_version(new_version, text)
    print(f"Version bumped to {new_version}")
    if "--stage" in argv:
        subprocess.run(["git", "add", str(VERSION_FILE)], cwd=ROOT, check=False)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
