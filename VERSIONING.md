# Versioning (ميزان)

The version lives in ONE place: `version.py` (`APP_VERSION`, `LAST_UPDATE`).
It is shown automatically in the window title, the footer, the console banner, the matcher
`LOG` sheet and the renamer log panel. Never type the number anywhere else.

## After every change

    python bump_version.py patch     # 1.4 -> 1.4.1 -> 1.4.2   (fixes, small edits)
    python bump_version.py minor     # 1.4.2 -> 1.5            (new feature)
    python bump_version.py major     # 1.5 -> 2.0              (breaking redesign)
    python bump_version.py --show    # print the current version

Each bump also stamps `LAST_UPDATE` with today's date.

## Automatic bump on every save of work (git)

    git init                          # once, inside the project folder
    python bump_version.py --install-hook

From then on every `git commit` runs `bump_version.py patch --stage`, so the patch number
rises automatically and `version.py` is included in that same commit. Use `minor` / `major`
by hand before committing when the change deserves it.

## Rule for future edits (for developers and for Claude)

1. Make the change.
2. Run `python bump_version.py patch` (or `minor` for a new feature).
3. Mention the new number in the patch notes.
