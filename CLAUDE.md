# Project rules for Claude

## What this is

FolderComparer is a Windows desktop tool that compares folders by their size, files and subfolders.
It is written in Visual Basic 6. `README.md` is the user documentation, with a screenshot.

- `Folder Comparer-Projekt/`: the VB6 project. `FolderComparer.vbp` is the project file,
  `FolderComparer.frm` / `.frx` the form, `Module1.bas` the module, plus the icon and a built
  `FolderComparer.exe`.
- `Folder Comparer-Package/`: the VB6 Package and Deployment Wizard output (`setup.exe`, the `.CAB`,
  the support DLLs).

## Building and running

This builds only with the Visual Basic 6 IDE on Windows, there is no modern toolchain for it. It
cannot be built or run on this machine, so a code change here is reviewed by reading, not by a build.

## Known quirks

- **Build and setup output is checked in.** The `.exe`, `setup.exe`, the `.CAB` and the support files
  are tracked. That is the existing state, leave them unless the task is specifically to rebuild them.
- **The sources and some comments are German.** That is the original style of a VB6 project from that
  time, do not translate or rename existing code. New commit messages still follow the English rule
  below.
- **`MSSCCPRJ.SCC`** is a leftover source control binding file, leave it alone.

## Releasing

1. Make the change.
2. Add an entry at the top of `Changelog.md` in the existing format:
   `* **Version 1.0.2.0 (2026-12-18)** : Short description.`
3. Commit that.
4. Tag the commit with the plain version number, no `v` prefix (`1.0.2`, `1.0.1`, ...). The existing
   tags are lightweight tags, create new ones the same way.
5. Push the commits and the tag.

## Git

- **Never amend a commit.** No `git commit --amend`, not for a typo in the message, not to add a
  forgotten file, not even when the commit is still local. Write a follow-up commit instead. The
  release tags sit on exact commits, so rewriting history moves the ground under a tag. Keep the
  history append-only.

## Writing style

- Commit messages are written **in English only**: short, precise subject line, explanatory body
  when needed.
- Code comments and comments in project or configuration files are **English**, regardless of the
  language used in the conversation.
- **No em dashes or en dashes**, neither in prose, commit messages, code comments nor documentation.
  Use a regular hyphen, comma, colon, parentheses or a separate sentence.
- German texts (documentation, chat replies) always use real umlauts and ß, never ASCII
  transliterations such as `ae`, `oe`, `ue` or `ss`. Identifiers, file names and configuration keys
  stay unchanged where umlauts are technically undesirable.
