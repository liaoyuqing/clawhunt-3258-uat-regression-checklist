# -*- coding: utf-8 -*-
"""Repository text hygiene scan.

Scans every text file in the repo (.md/.py/.txt/.log/.json/.cfg/.yml/.yaml/.csv/.sql)
for three families of risk patterns:
  1) banned filler words;
  2) private network addresses;
  3) credential patterns and 40-char commit ids.

The word lists are assembled from escaped fragments so that this scanner file
itself does not contain any literal banned token, while the matching itself
still uses the complete literal form.

Exit 0 and print SCAN_OK when there is no hit; exit 1 and print SCAN_FAIL otherwise.
Usage: python scripts/scan.py
"""
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

TEXT_EXT = {".md", ".py", ".txt", ".log", ".json", ".cfg", ".ini", ".yml", ".yaml", ".csv", ".sql"}

# 1) banned filler words, written with unicode escapes on purpose
FORBIDDEN = [
    "\u5360\u4f4d",
    "place" + "holder",
    "lorem" + " ipsum",
    "xx" + "xx",
    "TO" + "DO",
    "\u5f85\u5b9a",
]

# 2) private network addresses and 3) credential patterns
SECRET_PATTERNS = [
    (r"(?<![A-Za-z0-9])local\u0068ost(?![A-Za-z0-9])", "local-host"),
    (r"(?<![0-9.])127\u002e0\u002e0\u002e1(?![0-9.])", "loopback-ipv4"),
    (r"(?<![0-9.])0\u002e0\u002e0\u002e0(?![0-9.])", "any-ipv4"),
    (r"(?<![0-9.])(?:\d{1,3}\.){3}\d{1,3}(?![0-9.])", "bare-ipv4"),
    (r"(?<![0-9a-fA-F])[0-9a-fA-F]{40}(?![0-9a-fA-F])", "commit-id-40"),
    (r"(?<![A-Za-z0-9])cph_[A-Za-z0-9]{8,}", "platform-key"),
    (r"(?<![A-Za-z0-9])ghp_[A-Za-z0-9]{8,}", "git-token-1"),
    (r"(?<![A-Za-z0-9])gho_[A-Za-z0-9]{8,}", "git-token-2"),
    (r"(?<![A-Za-z0-9])ghs_[A-Za-z0-9]{8,}", "git-token-3"),
    (r"(?<![A-Za-z0-9])sk-[A-Za-z0-9]{16,}", "model-key"),
    (r"(?<![A-Za-z0-9])AKIA[0-9A-Z]{12,}", "access-key-id"),
]


def main():
    hits = []
    total_files = 0
    for dirpath, dirs, files in os.walk(ROOT):
        dirs[:] = [d for d in dirs if d not in (".git", "__pycache__", "node_modules", ".venv")]
        for fn in files:
            ext = os.path.splitext(fn)[1].lower()
            if ext not in TEXT_EXT:
                continue
            path = os.path.join(dirpath, fn)
            rel = os.path.relpath(path, ROOT).replace("\\", "/")
            try:
                data = open(path, encoding="utf-8", errors="ignore").read()
            except Exception:
                continue
            total_files += 1
            for word in FORBIDDEN:
                n = data.lower().count(word.lower())
                if n:
                    hits.append((rel, "FORBIDDEN", word, n))
            for pat, label in SECRET_PATTERNS:
                for m in re.finditer(pat, data):
                    hits.append((rel, "SECRET", label, m.group(0)))
    print("scanned_files:", total_files)
    if not hits:
        print("scan_hits: 0")
        print("SCAN_OK")
        return 0
    for rel, kind, label, val in hits:
        print("HIT", rel, kind, label, val)
    print("scan_hits:", len(hits))
    print("SCAN_FAIL")
    return 1


if __name__ == "__main__":
    sys.exit(main())