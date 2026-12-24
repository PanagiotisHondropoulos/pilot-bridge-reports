"""Which program wrote a report, written into the .docx's own properties.

On 08/12/2026 the Epirus pilot report turned out to have been produced by an
old copy of the Pilot generator kept outside our repositories. The only way
to tell was a comment that exists in that copy alone. Since then every report
records which code produced it, in Word's File ▸ Info ▸ Properties:

    Comments (dc:description)  SmartBridges 1.1.44 · Pilot b1a1d4e (06/12/2026) · 08/12/2026 14:05
    Version  (cp:version)      the same text without the date and time
    Created / Modified         when the report was generated (UTC in the file)

The parts:
  - the app: "SmartBridges <version>" when the report is run from the app
    (the GUI puts it in the SMARTBRIDGES_APP environment variable, see
    GUI_Smart_Bridges/build_info.py); «εκτός εφαρμογής» when the generator
    is run on its own;
  - the generator and the git commit of its project, with the commit date.
    «τοπικές αλλαγές» is added when tracked .py or .docx files differ from
    that commit, i.e. the code that ran is not exactly the commit;
  - the time the report was generated (Athens time).

The commit comes from `code_version.json` next to the project when there is
one (the compiled app has no .git: packaging/SmartBridges.spec writes that
file into each bundled generator), else from `git`, run once per process.

A report without this stamp was not produced by our current code. Word keeps
these properties when a document is edited and saved; they are lost only if
the content is pasted into a new document.
"""
from __future__ import annotations

import functools
import json
import os
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

try:
    from zoneinfo import ZoneInfo
    _ATHENS = ZoneInfo("Europe/Athens")
except Exception:  # noqa: BLE001 - no tz database: the machine's local time
    _ATHENS = None

#: Set by the GUI (build_info.APP_ENV) to e.g. "SmartBridges 1.1.44".
APP_ENV = "SMARTBRIDGES_APP"
#: Written by packaging/SmartBridges.spec into each bundled generator.
VERSION_FILE = "code_version.json"
#: This module lives in <project>/bridge_common/; the project is one up.
PROJECT_DIR = Path(__file__).resolve().parent.parent


def _git(project_dir: Path, *args: str) -> str:
    # --no-optional-locks: a plain `git status` refreshes .git/index under
    # index.lock, which in a Dropbox tree shared by several PCs can collide
    # with a commit on another machine. Reading must never write.
    return subprocess.run(
        ["git", "--no-optional-locks", *args], cwd=project_dir, capture_output=True, text=True,
        timeout=10, check=True,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    ).stdout.strip()


def git_version(project_dir: Path | str) -> dict:
    """{"commit", "date" (dd/mm/yyyy), "dirty"} of the repository at
    `project_dir`, or {} when it is not a repository or git is missing."""
    project_dir = Path(project_dir)
    try:
        commit = _git(project_dir, "rev-parse", "--short=7", "HEAD")
        date = _git(project_dir, "log", "-1", "--format=%cd", "--date=format:%d/%m/%Y")
        dirty = bool(_git(project_dir, "status", "--porcelain", "--untracked-files=no",
                          "--", "*.py", "*.docx"))
    except Exception:  # noqa: BLE001 - no git, no repository, timeout
        return {}
    return {"commit": commit, "date": date, "dirty": dirty}


@functools.lru_cache(maxsize=None)
def code_version(project_dir: str = str(PROJECT_DIR)) -> dict:
    """The project's commit: code_version.json first, then git (never in a
    compiled app, where git would at best flash a console window)."""
    try:
        data = json.loads((Path(project_dir) / VERSION_FILE).read_text(encoding="utf-8"))
        if isinstance(data, dict) and data.get("commit"):
            return data
    except (OSError, ValueError):
        pass
    if getattr(sys, "frozen", False):
        return {}
    return git_version(project_dir)


def label(generator: str, project_dir: Path | str = PROJECT_DIR) -> str:
    """'SmartBridges 1.1.44 · Pilot b1a1d4e (06/12/2026)', without the time."""
    app = os.environ.get(APP_ENV, "").strip() or "εκτός εφαρμογής"
    info = code_version(str(project_dir))
    if info.get("commit"):
        code = f"{generator} {info['commit']}"
        if info.get("date"):
            code += f" ({info['date']})"
        if info.get("dirty"):
            code += " + τοπικές αλλαγές"
    else:
        code = f"{generator} (άγνωστη έκδοση)"
    return f"{app} · {code}" if app.startswith("SmartBridges") else f"{code} · {app}"


_CORE_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"


def _set_version(props, version: str) -> None:
    """Write cp:version in the core-properties namespace, whatever python-docx
    would do. Importing docxcompose (the Pilot region report does) points
    python-docx's «cp» prefix at the CUSTOM-properties namespace, so
    `props.version = ...` then wrote <cp:version> in a namespace core.xml does
    not allow, and Word called the whole document corrupted («unreadable
    content»; every assembled Pilot report from 08/12 to 23/12/2026). Any
    version element left in a wrong namespace is removed."""
    root = props._element
    for child in list(root):
        if isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] == "version":
            root.remove(child)
    element = root.makeelement(f"{{{_CORE_NS}}}version", {})
    element.text = version
    root.append(element)


def stamp(document, generator: str, project_dir: Path | str = PROJECT_DIR) -> str:
    """Write the stamp into a python-docx Document (or docxcompose's
    composer.doc) just before it is saved. Returns the text, for the log.
    Never raises: a report is not lost over its properties."""
    try:
        text = label(generator, project_dir)
        now = datetime.now(_ATHENS) if _ATHENS else datetime.now()
        # Every value is built before any is assigned, and cut to the 255
        # characters python-docx accepts, so the stamp is written whole or
        # not at all.
        comments = f"{text} · {now:%d/%m/%Y %H:%M}"[:255]
        version = text[:255]
        utc = datetime.now(timezone.utc).replace(tzinfo=None)
        props = document.core_properties
        _set_version(props, version)
        props.comments = comments
        props.created = utc
        props.modified = utc
        return comments
    except Exception as exc:  # noqa: BLE001
        return f"(version stamp not written: {exc})"
