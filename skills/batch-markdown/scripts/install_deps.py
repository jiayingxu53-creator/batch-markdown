#!/usr/bin/env python3
"""Commercial-safe dependency installer embedded in batch-markdown v3.

All installed packages use strictly permissive open-source licenses
(MIT, BSD-2/3-Clause, Apache-2.0, HPND/MIT-CMU, PSF-2.0) with zero GPL/AGPL/LGPL code.

Usage:
  python install_deps.py                     # Install standard commercial-safe deps (incl. pypdf + rapidocr-onnxruntime)
  python install_deps.py --profile full      # Also install IBM Docling (MIT) for deep-learning PDF layout parsing
  python install_deps.py --vendor-pypdf      # Vendor pure-Python pypdf (BSD-3-Clause) directly into scripts/vendor/
"""

from __future__ import annotations

import argparse
from pathlib import Path
import subprocess
import sys

SKILL_DIR = Path(__file__).resolve().parent.parent
REQ_FILE = SKILL_DIR / "requirements-commercial.txt"
VENDOR_DIR = Path(__file__).resolve().parent / "vendor"


def _run_pip(args: list[str]) -> int:
    cmd = [sys.executable, "-m", "pip", *args]
    print(f"[RUN] {' '.join(cmd)}")
    proc = subprocess.run(cmd, check=False)
    return proc.returncode


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Install commercial-safe (MIT/BSD/Apache-2.0) dependencies for batch-markdown v3."
    )
    parser.add_argument(
        "--profile",
        choices=["standard", "full", "vendor-only"],
        default="standard",
        help="standard: core + pypdf + rapidocr-onnxruntime; full: + docling (MIT); vendor-only: only vendor pypdf",
    )
    parser.add_argument(
        "--vendor-pypdf",
        action="store_true",
        help="Embed pure-Python pypdf (BSD-3-Clause) directly into scripts/vendor/ for zero-install portability",
    )
    args = parser.parse_args(argv)

    if args.vendor_pypdf or args.profile == "vendor-only":
        VENDOR_DIR.mkdir(parents=True, exist_ok=True)
        rc = _run_pip([
            "install",
            "--upgrade",
            "--no-deps",
            "--target",
            str(VENDOR_DIR),
            "pypdf>=5.0.0",
        ])
        if rc != 0:
            return rc
        print(f"[OK] Vendored pypdf (BSD-3-Clause) into {VENDOR_DIR}")
        if args.profile == "vendor-only":
            return 0

    if not REQ_FILE.exists():
        print(f"Error: missing {REQ_FILE}", file=sys.stderr)
        return 1

    rc = _run_pip(["install", "-r", str(REQ_FILE)])
    if rc != 0:
        return rc

    if args.profile == "full":
        print("[INFO] Installing IBM Docling (MIT License) for deep-learning PDF layout/table parsing...")
        rc = _run_pip(["install", "docling"])
        if rc != 0:
            return rc

    print("\n[DONE] Commercial-safe dependencies installed successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
