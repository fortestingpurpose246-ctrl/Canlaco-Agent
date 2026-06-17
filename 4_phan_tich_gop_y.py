from __future__ import annotations

import argparse
from pathlib import Path

from comment_insights import (
    apply_local_explanations,
    build_comment_chat_summary,
    extract_comment_insights,
    write_comment_csv,
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Doc comments trong file DOCX tong hop, giai thich theo context paragraph va xuat CSV.",
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        help="Mot hoac nhieu file DOCX da tong hop.",
    )
    parser.add_argument(
        "--output",
        default="phan_tich_gop_y.csv",
        help="File CSV output. Default: phan_tich_gop_y.csv",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    records = []
    for item in args.inputs:
        records.extend(extract_comment_insights(Path(item).resolve()))

    apply_local_explanations(records)
    write_comment_csv(records, Path(args.output).resolve())

    print(build_comment_chat_summary(records))
    print(f"CSV output: {Path(args.output).resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

