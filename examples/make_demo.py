"""生成 examples/ 下的纯代码夹具，不随包分发 PPTX/PDF。

用法（包根目录）：
    python examples/make_demo.py --out examples/_fixtures

产物：
    _fixtures/template.pptx
    _fixtures/starting_deck/bad_deck_12p.pptx
    _fixtures/starting_deck/bad_deck_1p.pptx
    _fixtures/cases/case_starting_deck_12p.json
    _fixtures/cases/case_starting_deck_1p.json
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path

from pptx import Presentation


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="examples/_fixtures")
    args = ap.parse_args()
    root = Path(__file__).resolve().parents[1]
    out = (root / args.out).resolve()
    subprocess.run([sys.executable, str(root / "selftest" / "make_fixtures.py"), "--out", str(out)], check=True)

    decks = {}
    for name in ("bad_deck_12p.pptx", "bad_deck_1p.pptx"):
        path = out / "starting_deck" / name
        decks[name] = {"path": str(path), "pages": len(Presentation(str(path)).slides)}
    result = {
        "out": str(out),
        "template": str(out / "template.pptx"),
        "decks": decks,
        "case_12p": str(out / "cases" / "case_starting_deck_12p.json"),
        "case_1p": str(out / "cases" / "case_starting_deck_1p.json"),
    }
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())