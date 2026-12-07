"""Run Phase 2 against output/docling with five cosine threshold pairs."""

import argparse
from pathlib import Path
import subprocess
import sys


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--limit", type=int, help="Number of documents per variant")
    parser.add_argument("--dry-run", action="store_true", help="Print commands without running them")
    args = parser.parse_args()
    if args.limit is not None and args.limit < 1:
        parser.error("--limit must be positive")

    root = Path(__file__).resolve().parent
    # Change one threshold at a time relative to the default pair.
    variants = [("0.50", "0.80"), ("0.40", "0.80"), ("0.60", "0.80"),
                ("0.50", "0.70"), ("0.50", "0.90")]
    failed = []
    for index, (split, merge) in enumerate(variants, 1):
        output = f"semantic_chunks_{index:02d}_cosine_split_{split}_merge_{merge}.json"
        command = [
            sys.executable, str(root / "semantic_chunking.py"), "--input", str(root / "output" / "docling"),
            "--split-threshold", split, "--merge-threshold", merge, "--output-name", output,
        ]
        if args.limit is not None:
            command.extend(["--limit", str(args.limit)])
        print(f"[{index:02d}/{len(variants):02d}] {output}", flush=True)
        if args.dry_run:
            print(subprocess.list2cmdline(command))
        elif subprocess.run(command, check=False).returncode:
            failed.append(f"{index:02d}")

    if failed:
        print("Failed variants " + ", ".join(failed), file=sys.stderr)
    return int(bool(failed))


if __name__ == "__main__":
    raise SystemExit(main())
