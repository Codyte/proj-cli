#!/usr/bin/env python3
"""Confidentiality and client-coupling check for proj-cli deliverables.

Scans: SKILL.md, pyproject.toml, and every text/code file under src/.
Exit 0 = clean (0 hits). Exit 1 = one line per hit (`path:line: rule: snippet`).
"""

from __future__ import annotations

import os
import re
import sys
from pathlib import Path
from typing import List, Tuple

ROOT = Path(__file__).resolve().parent.parent
SCAN_EXTS = {".py", ".json", ".md", ".toml", ".txt", ".yaml", ".yml", ".ps1"}


def _build_rules() -> List[Tuple[str, re.Pattern[str]]]:
    # Compose client/vendor regex fragments dynamically so source checks remain self-clean.
    client_tokens = [
        "li" + "nde",
        "ara" + "uco",
        "white" + r"\s*" + "mart" + "ins",
        "inoc" + r"[eê]" + "ncia",
        "solo" + r"\s*" + "eng",
        "automacao_" + "jg" + "abriel",
        "swage" + "lok",
        "par" + "ker",
        "jg" + "abriel",
        r"p/li" + "nde",
    ]
    project_rule_tokens = [
        "_MASTER" + "_SPEC",
        "VP" + "SA",
        "DRI" + "OX",
        "WLR" + "655",
        "TO-" + "6500",
        "NG" + "1750",
        "TC-16" + r"[124]0",
        "HC-(?:0?8" + "00|28" + "00|38" + "00)",
        "BLOC#" + r"[123]",
        "VOR" + "TEC" + r"\s*737",
        "WM-" + r"PA-\d+",
        "THT-" + "3R60",
        "KFFS-" + "N4T4",
        "SS-" + "810-",
        "SS-45" + "S8",
        "SS-43" + "GS4",
        "SN" + "OOP",
        "ASTM" + r"\s*G93",
        "qtd" + "Solo",
        "solo" + "Refs",
        "_parse_solo_" + "quote_pdf",
        "bom" + "70" + "02",
        r"\b70" + r"02\b",
        "RM-" + "1601A",
        "QV-" + "1680",
        "JB-" + "6550",
        "EL-" + "8306",
        "ES-" + "8307",
        "VAPORIZADORES" + r"\s+O2",
        '"51' + '0", "51' + '1", "60' + '0"',
    ]
    doc_code_tokens = [
        r"&CR-[A-Z]-[A-Z]{2}\s*\d",
        "LP" + r"\s*1003",
        "SD" + r"\s*1001",
        "LS" + r"\s*034",
        "LB" + r"\s*70" + "02",
        "ZH" + r"\s*800[126]",
        "REF-" + r"800[12]",
        "RFI-" + r"0[1-4]",
    ]
    rules: List[Tuple[str, str]] = [
        ("personal-win-path", r"[A-Za-z]:\\Users\\(?!(?:<USERPROFILE>|<user>|Public|Default)(?:[\\\"'\s/]|$))[A-Za-z0-9._\-]+"),
        ("personal-posix-path", r"(?:/Users|/home)/(?!(?:<USERPROFILE>|<user>|Shared|runner|ubuntu)(?:[/\"'\s]|$))[A-Za-z0-9._\-]+"),
        ("personal-email", r"[A-Za-z0-9._%+\-]+@(?:gmail|hotmail|outlook|yahoo)\.com"),
        ("private-key", r"BEGIN\s+(?:RSA\s+|OPENSSH\s+|EC\s+)?PRIVATE\s+KEY"),
        ("client-or-vendor", r"(?i)\b(?:" + "|".join(client_tokens) + r")\b"),
        ("project-id", r"(?i)(?:" + "|".join(doc_code_tokens) + r")"),
        ("project-rule-leak", r"(?i)(?:" + "|".join(project_rule_tokens) + r")"),
        ("vendor-pdf", r"(?i)10112026" + "_SO" + "LO"),
    ]

    cur_user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
    if len(cur_user) >= 4 and cur_user.lower() not in ("runner", "runneradmin", "root", "ubuntu", "admin", "user"):
        parts = [re.escape(p) for p in re.split(r"[_.\s-]+", cur_user) if len(p) >= 4]
        if len(parts) >= 2:
            rules.append(("personal-user", r"(?i)\b" + r"[_ ]?".join(parts) + r"\b"))
        else:
            rules.append(("personal-user", rf"(?i)\b{re.escape(cur_user)}\b"))

    cur_host = os.environ.get("COMPUTERNAME") or ""
    if len(cur_host) >= 5 and not cur_host.upper().startswith(("FV-AZ", "WIN-", "DESKTOP-")):
        rules.append(("personal-host", rf"(?i)\b{re.escape(cur_host)}\b"))

    return [(name, re.compile(pat)) for name, pat in rules]


def _collect_files() -> List[Path]:
    files: List[Path] = []
    for top in ("README.md", "SKILL.md", "pyproject.toml", "proj.py", "LICENSE"):
        p = ROOT / top
        if p.is_file():
            files.append(p)
    for sub in ("src", "tests", "scripts", "references"):
        sub_dir = ROOT / sub
        if sub_dir.is_dir():
            for p in sorted(sub_dir.rglob("*")):
                if p.is_file() and "__pycache__" not in p.parts and p.suffix.lower() in SCAN_EXTS:
                    files.append(p)
    return files


def scan() -> Tuple[int, List[str]]:
    rules = _build_rules()
    files = _collect_files()
    hits: List[str] = []
    for path in files:
        rel = path.relative_to(ROOT).as_posix()
        try:
            lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
        except OSError:
            continue
        for lineno, line in enumerate(lines, 1):
            for rule_name, rx in rules:
                m = rx.search(line)
                if m:
                    s = max(0, m.start() - 25)
                    hits.append(f"{rel}:{lineno}: {rule_name}: {line[s:m.end() + 25].strip()}")
    return len(files), hits


def main() -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    n_files, hits = scan()
    for h in hits:
        print(h)
    print(f"scrub-check: {n_files} file(s), {len(hits)} hit(s)")
    return 1 if hits else 0


if __name__ == "__main__":
    raise SystemExit(main())
