"""测试用 office-renderer 替身：把参数转给本机 soffice。"""

from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path


def main():
    args = sys.argv[1:]
    if "--input" in args:
        src = args[args.index("--input") + 1]
        dst = args[args.index("--output") + 1]
    elif len(args) >= 2:
        src, dst = args[0], args[1]
    else:
        return 2
    soffice = shutil.which("soffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"
    outdir = Path(dst).parent
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), src], check=True)
    produced = outdir / (Path(src).stem + ".pdf")
    if produced != Path(dst):
        produced.replace(dst)
    return 0


if __name__ == "__main__":
    sys.exit(main())