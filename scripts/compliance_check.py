"""包合规扫描：文件数、体积、二进制、符号链接、凭证、frontmatter 六项。

用法：
    python scripts/compliance_check.py --root . [--exclude work --exclude output]
返回：
    stdout 一行 JSON {ok, files, bytes, problems}
退出码：
    0 通过；1 存在问题
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path

CRED_PATTERNS = [
    re.compile(r"\bAKIA[0-9A-Z]{16}\b"),
    re.compile(r"\bgh[pousr]_[A-Za-z0-9]{20,}"),
    re.compile(r"\bsk-[A-Za-z0-9]{20,}"),
    re.compile(r"-----BEGIN [A-Z ]*PRIVATE KEY-----"),
    re.compile(r"(?i)(api[_-]?key|secret|password|token)\s*[:=]\s*['\"][A-Za-z0-9\-_/+=]{16,}['\"]"),
]

MAX_FILES = 50
MAX_FILE_BYTES = 500 * 1024
MAX_TOTAL_BYTES = 2 * 1024 * 1024
MAX_SKILL_BYTES = 8 * 1024

DEFAULT_SKIP_DIRS = {".git", "__pycache__", "work", "output", "node_modules", ".pytest_cache"}
DEFAULT_SKIP_SUFFIX = {".pyc", ".pptx", ".pdf", ".png", ".jpg", ".jpeg", ".zip"}


def is_symlink(path):
    if os.path.islink(path):
        return True
    if sys.platform == "win32":
        try:
            attrs = os.lstat(path).st_file_attributes
            return bool(attrs & 0x400)
        except (AttributeError, OSError):
            return False
    return False


def frontmatter(text):
    if not text.startswith("---"):
        return None, "SKILL.md 缺少 frontmatter"
    end = text.find("\n---", 3)
    if end < 0:
        return None, "SKILL.md frontmatter 未闭合"
    block = text[3:end].strip("\n")
    keys = []
    for line in block.splitlines():
        if not line.strip() or line.strip().startswith("#"):
            continue
        if ":" not in line:
            return None, "frontmatter 行格式错误：%r" % line
        keys.append(line.split(":", 1)[0].strip())
    if sorted(keys) != ["description", "name"]:
        return keys, "frontmatter 只允许 name 与 description，实际 %r" % keys
    return keys, None


def scan(root, excludes):
    root = Path(root).resolve()
    problems = []
    files = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in DEFAULT_SKIP_DIRS and d not in excludes]
        for name in filenames:
            path = Path(dirpath) / name
            rel = path.relative_to(root).as_posix()
            if any(rel == e or rel.startswith(e.rstrip("/") + "/") for e in excludes):
                continue
            if path.suffix.lower() in DEFAULT_SKIP_SUFFIX:
                continue
            files.append(path)
            if is_symlink(path):
                problems.append({"code": "SYMLINK", "file": rel})
            size = path.stat().st_size
            if size > MAX_FILE_BYTES:
                problems.append({"code": "FILE_TOO_LARGE", "file": rel, "bytes": size})
            try:
                text = path.read_text(encoding="utf-8")
            except UnicodeDecodeError:
                problems.append({"code": "BINARY_OR_NON_UTF8", "file": rel})
                continue
            if "\x00" in text:
                problems.append({"code": "BINARY_NUL", "file": rel})
            for pat in CRED_PATTERNS:
                m = pat.search(text)
                if m:
                    problems.append({"code": "CREDENTIAL", "file": rel, "pattern": pat.pattern[:24]})
                    break

    total = sum(f.stat().st_size for f in files)
    if len(files) > MAX_FILES:
        problems.append({"code": "TOO_MANY_FILES", "files": len(files), "limit": MAX_FILES})
    if total > MAX_TOTAL_BYTES:
        problems.append({"code": "TOTAL_TOO_LARGE", "bytes": total, "limit": MAX_TOTAL_BYTES})

    skill = root / "SKILL.md"
    if not skill.exists():
        problems.append({"code": "SKILL_MISSING", "file": "SKILL.md"})
    else:
        text = skill.read_text(encoding="utf-8")
        keys, err = frontmatter(text)
        if err:
            problems.append({"code": "FRONTMATTER", "detail": err})
        if len(text.encode("utf-8")) > MAX_SKILL_BYTES:
            problems.append({"code": "SKILL_TOO_LARGE", "bytes": len(text.encode("utf-8")), "limit": MAX_SKILL_BYTES})

    return {
        "ok": not problems,
        "files": len(files),
        "bytes": total,
        "largest": max([(f.stat().st_size, f.relative_to(root).as_posix()) for f in files], default=(0, "")),
        "problems": problems,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=".")
    ap.add_argument("--exclude", action="append", default=[])
    args = ap.parse_args()
    report = scan(args.root, set(args.exclude))
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())