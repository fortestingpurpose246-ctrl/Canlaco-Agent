"""
Classify edited DOCX files by author count and remove duplicate edits.

Default rules implemented:
1. Group A: files with changes from more than one author.
2. Group B: files with changes from exactly one author.
3. A Group-B file is skipped when 100% of its author's change content is
   already present in any Group-A file for the same author.
4. If the same author's edits appear in multiple Group-A files with the same
   content, only the first author edit record is kept; the rest are reported as
   duplicates.

Usage example:
    python phan_loai_loc_chinh_sua.py --original file_goc_output.docx

    python phan_loai_loc_chinh_sua.py \
        --original file_goc_output.docx \
        --edited "File1_Chingo.docx" "File1_Nhi.docx" "File2  -Nghita.docx" \
        --report ket_qua_phan_loai.json

Notes:
    - The script prefers Word tracked changes (w:ins / w:del).
    - If a file has no tracked changes and --original is provided, it falls
      back to a text diff against the original and uses document metadata or
      the file name as the author.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import unicodedata
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path
from typing import Iterable

from lxml import etree


NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
NS_DC = "http://purl.org/dc/elements/1.1/"
W = f"{{{NS_W}}}"

TRACKED_CHANGE_KINDS = {
    "ins": "ins",
    "del": "del",
    "moveTo": "ins",
    "moveFrom": "del",
}


@dataclass(frozen=True)
class Change:
    kind: str
    text: str
    location: str = ""


@dataclass
class FileAnalysis:
    path: Path
    fallback_author: str
    has_tracked_changes: bool
    changes_by_author: dict[str, list[Change]] = field(default_factory=dict)

    @property
    def authors(self) -> list[str]:
        return sorted(a for a, changes in self.changes_by_author.items() if changes)

    @property
    def group(self) -> str:
        count = len(self.authors)
        if count > 1:
            return "A"
        if count == 1:
            return "B"
        return "EMPTY"


def local_name(tag: str) -> str:
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag


def normalize_text(text: str, *, ignore_case: bool = False) -> str:
    value = unicodedata.normalize("NFC", text)
    value = re.sub(r"\s+", " ", value).strip()
    if ignore_case:
        value = value.casefold()
    return value


def is_docx(path: Path) -> bool:
    if not path.is_file() or path.suffix.lower() != ".docx":
        return False
    try:
        with zipfile.ZipFile(path) as zf:
            return "word/document.xml" in zf.namelist()
    except zipfile.BadZipFile:
        return False


def read_zip_part(path: Path, part_name: str) -> bytes | None:
    try:
        with zipfile.ZipFile(path) as zf:
            if part_name not in zf.namelist():
                return None
            return zf.read(part_name)
    except (OSError, zipfile.BadZipFile):
        return None


def parse_xml_part(path: Path, part_name: str) -> etree._Element | None:
    data = read_zip_part(path, part_name)
    if data is None:
        return None
    return etree.fromstring(data)


def read_document_author(path: Path) -> str:
    root = parse_xml_part(path, "docProps/core.xml")
    if root is not None:
        for tag in (
            f"{{{NS_CP}}}lastModifiedBy",
            f"{{{NS_DC}}}creator",
        ):
            element = root.find(tag)
            if element is not None and element.text and element.text.strip():
                return element.text.strip()
    return path.stem


def visible_text(node: etree._Element, *, accepted: bool = True) -> str:
    """Read visible text from a node.

    accepted=True means text after accepting revisions:
        keep normal text and insertions, skip deletions.
    accepted=False means text before accepting revisions:
        keep normal text and deletions, skip insertions.
    """
    parts: list[str] = []
    for child in node.iter():
        inside_ins = any(local_name(a.tag) in {"ins", "moveTo"} for a in child.iterancestors())
        inside_del = any(local_name(a.tag) in {"del", "moveFrom"} for a in child.iterancestors())
        if child.tag == f"{W}t" and child.text:
            if accepted and not inside_del:
                parts.append(child.text)
            elif not accepted and not inside_ins:
                parts.append(child.text)
        elif child.tag == f"{W}delText" and child.text and not accepted:
            parts.append(child.text)
    return normalize_text("".join(parts))


def change_text(element: etree._Element, kind: str) -> str:
    # Word can nest revisions. Example: Author A inserts text, then Author B
    # deletes part of that inserted text. In XML, Author A's w:ins may contain
    # w:delText under Author B's nested w:del, so read both text carriers.
    parts: list[str] = []
    wanted_tags = {f"{W}t", f"{W}delText"}
    for child in element.iter():
        if child.tag in wanted_tags and child.text:
            parts.append(child.text)
    return normalize_text("".join(parts))


def paragraph_locations(root: etree._Element) -> dict[etree._Element, str]:
    result: dict[etree._Element, str] = {}
    body = root.find(f"{W}body")
    if body is None:
        return result

    para_index = 0
    table_index = 0
    for block in body:
        if block.tag == f"{W}p":
            para_index += 1
            result[block] = f"p:{para_index}"
        elif block.tag == f"{W}tbl":
            table_index += 1
            row_index = 0
            for row in block.iter(f"{W}tr"):
                row_index += 1
                cell_index = 0
                for cell in row.iter(f"{W}tc"):
                    cell_index += 1
                    cell_para_index = 0
                    for para in cell.iter(f"{W}p"):
                        cell_para_index += 1
                        result[para] = (
                            f"tbl:{table_index}/row:{row_index}/"
                            f"cell:{cell_index}/p:{cell_para_index}"
                        )
    return result


def nearest_paragraph_location(
    element: etree._Element,
    locations: dict[etree._Element, str],
) -> str:
    for ancestor in element.iterancestors():
        if ancestor.tag == f"{W}p" and ancestor in locations:
            return locations[ancestor]
    return ""


def extract_tracked_changes(path: Path, *, min_text_length: int) -> tuple[bool, dict[str, list[Change]]]:
    root = parse_xml_part(path, "word/document.xml")
    if root is None:
        return False, {}

    locations = paragraph_locations(root)
    changes_by_author: dict[str, list[Change]] = {}
    saw_tracked_change = False

    for element in root.iter():
        kind = TRACKED_CHANGE_KINDS.get(local_name(element.tag))
        if kind is None:
            continue
        saw_tracked_change = True
        text = change_text(element, kind)
        if len(text) < min_text_length:
            continue
        author = (element.get(f"{W}author") or "").strip() or read_document_author(path)
        location = nearest_paragraph_location(element, locations)
        changes_by_author.setdefault(author, []).append(Change(kind=kind, text=text, location=location))

    return saw_tracked_change, changes_by_author


def document_blocks(path: Path, *, accepted: bool = True) -> list[str]:
    root = parse_xml_part(path, "word/document.xml")
    if root is None:
        return []
    body = root.find(f"{W}body")
    if body is None:
        return []

    blocks: list[str] = []
    for para in body.iter(f"{W}p"):
        text = visible_text(para, accepted=accepted)
        if text:
            blocks.append(text)
    return blocks


def fallback_diff_changes(
    original_path: Path,
    edited_path: Path,
    *,
    author: str,
    min_text_length: int,
) -> dict[str, list[Change]]:
    original_blocks = document_blocks(original_path, accepted=True)
    edited_blocks = document_blocks(edited_path, accepted=True)
    matcher = SequenceMatcher(a=original_blocks, b=edited_blocks, autojunk=False)

    changes: list[Change] = []
    for opcode, i1, i2, j1, j2 in matcher.get_opcodes():
        if opcode == "equal":
            continue
        if opcode in {"replace", "delete"}:
            deleted = normalize_text(" ".join(original_blocks[i1:i2]))
            if len(deleted) >= min_text_length:
                changes.append(Change(kind="del", text=deleted, location=f"block:{i1 + 1}"))
        if opcode in {"replace", "insert"}:
            inserted = normalize_text(" ".join(edited_blocks[j1:j2]))
            if len(inserted) >= min_text_length:
                changes.append(Change(kind="ins", text=inserted, location=f"block:{j1 + 1}"))

    return {author: changes} if changes else {}


def analyze_file(path: Path, original_path: Path | None, *, min_text_length: int) -> FileAnalysis:
    fallback_author = read_document_author(path)
    has_tracked_changes, changes_by_author = extract_tracked_changes(
        path,
        min_text_length=min_text_length,
    )
    if not changes_by_author and original_path is not None and path.resolve() != original_path.resolve():
        changes_by_author = fallback_diff_changes(
            original_path,
            path,
            author=fallback_author,
            min_text_length=min_text_length,
        )

    return FileAnalysis(
        path=path,
        fallback_author=fallback_author,
        has_tracked_changes=has_tracked_changes,
        changes_by_author=changes_by_author,
    )


def author_signature(
    changes: Iterable[Change],
    *,
    ignore_case: bool = False,
    ignore_kind: bool = False,
) -> Counter[str]:
    tokens: list[str] = []
    for change in changes:
        text = normalize_text(change.text, ignore_case=ignore_case)
        if not text:
            continue
        token = text if ignore_kind else f"{change.kind}:{text}"
        tokens.append(token)
    return Counter(tokens)


def coverage_ratio(needle: Counter[str], haystack: Counter[str]) -> float:
    total = sum(needle.values())
    if total == 0:
        return 0.0
    matched = sum(min(count, haystack.get(token, 0)) for token, count in needle.items())
    return matched / total


def signature_id(signature: Counter[str]) -> str:
    import hashlib

    payload = json.dumps(sorted(signature.items()), ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha1(payload.encode("utf-8")).hexdigest()[:12]


def sample_changes(changes: list[Change], *, limit: int = 5, max_chars: int = 120) -> list[dict[str, str]]:
    samples = []
    for change in changes[:limit]:
        text = change.text
        if len(text) > max_chars:
            text = text[: max_chars - 3] + "..."
        samples.append({"kind": change.kind, "text": text, "location": change.location})
    return samples


def file_summary(item: FileAnalysis) -> dict[str, object]:
    return {
        "file": str(item.path),
        "group": item.group,
        "authors": item.authors,
        "author_count": len(item.authors),
        "has_tracked_changes": item.has_tracked_changes,
        "change_count": sum(len(changes) for changes in item.changes_by_author.values()),
    }


def build_report(
    analyses: list[FileAnalysis],
    *,
    coverage_threshold: float,
    ignore_case: bool,
    ignore_kind: bool,
) -> dict[str, object]:
    group_a = [item for item in analyses if item.group == "A"]
    group_b = [item for item in analyses if item.group == "B"]
    empty = [item for item in analyses if item.group == "EMPTY"]

    signatures: dict[tuple[Path, str], Counter[str]] = {}
    for item in analyses:
        for author, changes in item.changes_by_author.items():
            signatures[(item.path, author)] = author_signature(
                changes,
                ignore_case=ignore_case,
                ignore_kind=ignore_kind,
            )

    skipped_b: list[dict[str, object]] = []
    kept_b: list[FileAnalysis] = []

    for b_file in group_b:
        author = b_file.authors[0]
        b_sig = signatures[(b_file.path, author)]
        matches: list[dict[str, object]] = []
        for a_file in group_a:
            if author not in a_file.changes_by_author:
                continue
            a_sig = signatures[(a_file.path, author)]
            ratio = coverage_ratio(b_sig, a_sig)
            if ratio >= coverage_threshold:
                matches.append(
                    {
                        "file": str(a_file.path),
                        "author": author,
                        "coverage": round(ratio, 6),
                        "signature_id": signature_id(a_sig),
                    }
                )
        if matches:
            skipped_b.append(
                {
                    "file": str(b_file.path),
                    "author": author,
                    "reason": "group_b_author_changes_are_already_in_group_a",
                    "signature_id": signature_id(b_sig),
                    "matched_group_a": matches,
                    "sample_changes": sample_changes(b_file.changes_by_author[author]),
                }
            )
        else:
            kept_b.append(b_file)

    unique_records: list[dict[str, object]] = []
    duplicate_records: list[dict[str, object]] = []
    seen: dict[tuple[str, tuple[tuple[str, int], ...]], int] = {}

    def add_unique_record(item: FileAnalysis, author: str, source_group: str) -> None:
        sig = signatures[(item.path, author)]
        key = (author, tuple(sorted(sig.items())))
        duplicate_of_index = seen.get(key)
        if duplicate_of_index is not None:
            original = unique_records[duplicate_of_index]
            duplicate = {
                "file": str(item.path),
                "author": author,
                "source_group": source_group,
                "duplicate_of_file": original["file"],
                "signature_id": signature_id(sig),
                "change_count": len(item.changes_by_author[author]),
            }
            duplicate_records.append(duplicate)
            original.setdefault("duplicates", []).append(duplicate)
            return

        seen[key] = len(unique_records)
        unique_records.append(
            {
                "file": str(item.path),
                "author": author,
                "source_group": source_group,
                "signature_id": signature_id(sig),
                "change_count": len(item.changes_by_author[author]),
                "sample_changes": sample_changes(item.changes_by_author[author]),
                "duplicates": [],
            }
        )

    for item in group_a:
        for author in item.authors:
            add_unique_record(item, author, "A")

    for item in kept_b:
        author = item.authors[0]
        add_unique_record(item, author, "B")

    selected_files = sorted({str(item.path) for item in group_a + kept_b})

    return {
        "summary": {
            "total_files": len(analyses),
            "group_a_files": len(group_a),
            "group_b_files": len(group_b),
            "empty_files": len(empty),
            "skipped_group_b_files": len(skipped_b),
            "kept_group_b_files": len(kept_b),
            "selected_files": len(selected_files),
            "unique_edit_records": len(unique_records),
            "duplicate_edit_records": len(duplicate_records),
            "coverage_threshold": coverage_threshold,
            "ignore_case": ignore_case,
            "ignore_kind": ignore_kind,
        },
        "group_a": [file_summary(item) for item in group_a],
        "group_b": [file_summary(item) for item in group_b],
        "empty": [file_summary(item) for item in empty],
        "skipped_group_b": skipped_b,
        "kept_group_b": [file_summary(item) for item in kept_b],
        "selected_files": selected_files,
        "unique_edit_records": unique_records,
        "duplicate_edit_records": duplicate_records,
    }


def resolve_edited_files(args: argparse.Namespace) -> list[Path]:
    input_dir = Path(args.input_dir).resolve()
    original = Path(args.original).resolve() if args.original else None

    if args.edited:
        files = [Path(value).resolve() for value in args.edited]
    else:
        files = sorted(path.resolve() for path in input_dir.glob("*.docx"))

    result: list[Path] = []
    for path in files:
        if original is not None and path == original:
            continue
        if not is_docx(path):
            print(f"Skip non-DOCX file: {path}", file=sys.stderr)
            continue
        result.append(path)
    return result


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Classify DOCX files by edit authors and filter duplicate author edits.",
    )
    parser.add_argument(
        "--input-dir",
        default=".",
        help="Folder used when --edited is not provided. Default: current folder.",
    )
    parser.add_argument(
        "--original",
        help="Original/base DOCX. Used only as fallback when edited files have no tracked changes.",
    )
    parser.add_argument(
        "--edited",
        nargs="*",
        help="Edited DOCX files. If omitted, all DOCX files in --input-dir are used except --original.",
    )
    parser.add_argument(
        "--report",
        default="ket_qua_phan_loai.json",
        help="Output JSON report path. Default: ket_qua_phan_loai.json.",
    )
    parser.add_argument(
        "--coverage-threshold",
        type=float,
        default=1.0,
        help="Required coverage for skipping Group-B files. Use 1.0 for exact 100%% coverage.",
    )
    parser.add_argument(
        "--ignore-case",
        action="store_true",
        help="Ignore text case when comparing author change content.",
    )
    parser.add_argument(
        "--ignore-kind",
        action="store_true",
        help="Compare text only, ignoring whether a change is insertion or deletion.",
    )
    parser.add_argument(
        "--min-text-length",
        type=int,
        default=1,
        help="Ignore tracked change snippets shorter than this length. Default: 1.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    if not 0 < args.coverage_threshold <= 1:
        raise SystemExit("--coverage-threshold must be > 0 and <= 1")

    original_path = Path(args.original).resolve() if args.original else None
    if original_path is not None and not is_docx(original_path):
        raise SystemExit(f"--original is not a valid DOCX: {original_path}")

    edited_files = resolve_edited_files(args)
    if not edited_files:
        raise SystemExit("No edited DOCX files found.")

    analyses = [
        analyze_file(path, original_path, min_text_length=args.min_text_length)
        for path in edited_files
    ]
    report = build_report(
        analyses,
        coverage_threshold=args.coverage_threshold,
        ignore_case=args.ignore_case,
        ignore_kind=args.ignore_kind,
    )

    report_path = Path(args.report).resolve()
    report_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    summary = report["summary"]
    print("Done.")
    print(f"Group A files: {summary['group_a_files']}")
    print(f"Group B files: {summary['group_b_files']}")
    print(f"Skipped Group B files: {summary['skipped_group_b_files']}")
    print(f"Selected files: {summary['selected_files']}")
    print(f"Unique edit records: {summary['unique_edit_records']}")
    print(f"Report: {report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
