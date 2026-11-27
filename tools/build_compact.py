#!/usr/bin/env python3
"""Rebuild/check a deliberately separate compact preview from the pinned full BAS."""
from pathlib import Path
import argparse
import hashlib
import json
import re

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "OutlookMailBackup.bas"
ENTRY = ROOT / "development" / "compact_entry.basfrag"
OUTPUT = ROOT / "OutlookMailBackup.Compact.bas"
BASE_SHA256 = "7e8d6ee1db2d0067244fd384d42f3dce1d2f50275a664d713f5789540b1127d8"
PROC = re.compile(r"^(?:Public |Private )?(?:Static )?(?:Sub|Function|Property (?:Get|Let|Set)) ([a-z]\w*)\b[\s\S]*?^End (?:Sub|Function|Property)[ \t]*$", re.I | re.M | re.ASCII)
SCRUB = re.compile(r'"(?:[^"\n]|"")*"|' + r"'[^\n]*")
WORDS = re.compile(r"\b[A-Za-z_]\w*\b", re.ASCII)
PUBLIC = re.compile(r"^Public (?:Sub|Function) ", re.M)
ENTRY_RE = re.compile(r"^Public Sub MB_01_RunBackup\(\)[\s\S]*?^End Sub[ \t]*$", re.M)

def require(condition, message):
    if not condition:
        raise ValueError(message)

def scrub(source):
    return SCRUB.sub("", source)

def procedures(source):
    matches = list(PROC.finditer(source))
    table = {m.group(1).lower(): m.group(0) for m in matches}
    require(len(table) == len(matches), "duplicate procedure name")
    return table

def replace_once(source, old, new):
    require(source.count(old) == 1, "unexpected replacement count: " + old)
    return source.replace(old, new)

def build():
    raw = SOURCE.read_bytes()
    require(hashlib.sha256(raw).hexdigest() == BASE_SHA256,
            "full BAS changed: re-audit before generating a compact candidate")
    full = raw.decode("ascii").replace("\r\n", "\n")
    old = procedures(full)
    require(len(old) == 537, "unexpected baseline procedure count")
    entry = ENTRY.read_text(encoding="ascii").rstrip("\n")
    require(len(list(ENTRY_RE.finditer(full))) == 1, "expected one public entry")
    modified = ENTRY_RE.sub(lambda m: entry, full)
    modified = replace_once(modified, 'Private Const MB_VERSION As String = "3.5.2"',
                            'Private Const MB_VERSION As String = "3.5.2-compact.1"')
    modified = replace_once(modified, "Outlook Mail Backup 3.5.2 - one standard module",
                            "Outlook Mail Backup 3.5.2-compact.1 - one standard module")
    modified = replace_once(modified, "Use MB_CancelBackup.",
                            "Run MB_01_RunBackup again to request cancellation.")
    table = procedures(modified)
    require(len(table) == len(old), "entry rewrite altered procedure count")
    require(not re.search(r"\b(?:CallByName|AddressOf|Application\.Run)\b", scrub(modified), re.I),
            "dynamic invocation requires explicit review")
    pending = ["mb_01_runbackup"]
    keep = set()
    while pending:
        name = pending.pop()
        if name in keep:
            continue
        keep.add(name)
        pending.extend(w.lower() for w in WORDS.findall(scrub(table[name]))
                       if w.lower() in table and w.lower() not in keep)
    removed = set(table) - keep
    result = PROC.sub(lambda m: m.group(0) if m.group(1).lower() in keep else "", modified)
    clean = scrub(result)
    require(not any(re.search(r"\b" + re.escape(n) + r"\b", clean, re.I) for n in removed),
            "removed procedure is still referenced")
    actual = procedures(result)
    require(set(actual) == keep, "output procedure inventory mismatch")
    changed = {n for n in actual if actual[n] != old[n]}
    require(changed == {"mb_01_runbackup", "mb_run"}, "unexpected retained-code change")
    require(len(PUBLIC.findall(result)) == 1, "not exactly one public macro")
    require(len(actual) == 481 and len(removed) == 56, "unexpected compact procedure inventory")
    require(result.startswith('Attribute VB_Name = "OutlookMailBackup"\nOption Explicit\n'),
            "module identity changed")
    data = result.replace("\n", "\r\n").encode("ascii")
    return data, {"full_bytes": len(raw), "compact_bytes": len(data),
                  "full_lines": len(full.splitlines()), "compact_lines": len(result.splitlines()),
                  "retained_procedures": len(actual), "removed_procedures": sorted(removed),
                  "changed_procedures": sorted(changed),
                  "sha256": hashlib.sha256(data).hexdigest()}

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true")
    args = parser.parse_args()
    data, stats = build()
    if args.check:
        require(OUTPUT.read_bytes() == data, "compact BAS differs from deterministic build")
    else:
        OUTPUT.write_bytes(data)
    print(json.dumps(stats, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
