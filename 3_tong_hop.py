"""
Merge selected DOCX edits into one output file.

Conflict handling:
  - Keep the original/base paragraph or table-cell paragraph in the output.
  - Add a Word comment at that exact location.
  - The comment shows original content and author changes, sorted by
    tracked-change timestamp.

Default usage in cmd:
    python tong_hop_chinh_sua.py --original file_goc_output.docx

Explicit usage:
    python tong_hop_chinh_sua.py ^
      --original file_goc_output.docx ^
      --report ket_qua_phan_loai.json ^
      --output file_tong_hop_chinh_sua.docx
"""

from __future__ import annotations

import argparse
import copy
import json
import os
import re
import shutil
import sys
import tempfile
import unicodedata
import zipfile
from collections import Counter
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path

from lxml import etree


NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
W = f"{{{NS_W}}}"
W14 = f"{{{NS_W14}}}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
CT_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"

REVISION_NAMES = {"ins", "del", "moveTo", "moveFrom"}
COMMENT_MARKERS = {"commentRangeStart", "commentRangeEnd", "commentReference"}


@dataclass
class RevisionChange:
    author: str
    timestamp: datetime
    kind: str
    text: str


@dataclass
class RevisionOption:
    key: str
    source_file: Path
    element: etree._Element
    authors: list[str]
    timestamp: datetime
    original_text: str
    edited_text: str
    signature: Counter[str]
    changes: list[RevisionChange]


@dataclass
class CommentRun:
    text: str
    bold: bool = False
    underline: bool = False
    strike: bool = False


def lname(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def norm(text: str) -> str:
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", text)).strip()


def parse_ts(value: str | None) -> datetime:
    if not value:
        return datetime.max.replace(tzinfo=timezone.utc)
    value = value.strip()
    for fmt in ("%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%dT%H:%M:%S"):
        try:
            return datetime.strptime(value, fmt).replace(tzinfo=timezone.utc)
        except ValueError:
            pass
    try:
        return datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return datetime.max.replace(tzinfo=timezone.utc)


def fmt_ts(value: datetime) -> str:
    if value == datetime.max.replace(tzinfo=timezone.utc):
        return "không rõ thời gian"
    return value.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")


def fmt_comment_ts(value: datetime) -> str:
    if value == datetime.max.replace(tzinfo=timezone.utc):
        return "không rõ thời gian"
    return value.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M")


def safe_print(text: str) -> None:
    try:
        print(text)
    except UnicodeEncodeError:
        sys.stdout.buffer.write((text + "\n").encode("utf-8", errors="replace"))


def is_docx(path: Path) -> bool:
    if not path.is_file() or path.suffix.lower() != ".docx":
        return False
    try:
        with zipfile.ZipFile(path) as zf:
            return "word/document.xml" in zf.namelist()
    except zipfile.BadZipFile:
        return False


def read_doc_root(path: Path) -> etree._Element:
    with zipfile.ZipFile(path) as zf:
        return etree.fromstring(zf.read("word/document.xml"))


def direct_rows(tbl: etree._Element) -> list[etree._Element]:
    return [child for child in tbl if child.tag == f"{W}tr"]


def direct_cells(row: etree._Element) -> list[etree._Element]:
    return [child for child in row if child.tag == f"{W}tc"]


def para_locations(root: etree._Element) -> dict[str, etree._Element]:
    body = root.find(f"{W}body")
    if body is None:
        return {}

    out: dict[str, etree._Element] = {}
    p_idx = 0
    tbl_idx = 0
    for block in body:
        if block.tag == f"{W}p":
            p_idx += 1
            out[f"p:{p_idx}"] = block
        elif block.tag == f"{W}tbl":
            tbl_idx += 1
            for r_idx, row in enumerate(direct_rows(block), 1):
                for c_idx, cell in enumerate(direct_cells(row), 1):
                    for cp_idx, para in enumerate(cell.iter(f"{W}p"), 1):
                        out[f"tbl:{tbl_idx}/row:{r_idx}/cell:{c_idx}/p:{cp_idx}"] = para
    return out


def has_revision(para: etree._Element) -> bool:
    return any(lname(node.tag) in REVISION_NAMES for node in para.iter())


def text_from_revision_node(node: etree._Element) -> str:
    parts: list[str] = []
    for child in node.iter():
        if child.tag in {f"{W}t", f"{W}delText"} and child.text:
            parts.append(child.text)
    return norm("".join(parts))


def visible_text(node: etree._Element, *, accepted: bool) -> str:
    parts: list[str] = []
    for child in node.iter():
        inside_ins = any(lname(a.tag) in {"ins", "moveTo"} for a in child.iterancestors())
        inside_del = any(lname(a.tag) in {"del", "moveFrom"} for a in child.iterancestors())
        if child.tag == f"{W}t" and child.text:
            if accepted and not inside_del:
                parts.append(child.text)
            elif not accepted and not inside_ins:
                parts.append(child.text)
        elif child.tag == f"{W}delText" and child.text and not accepted:
            parts.append(child.text)
    return norm("".join(parts))


def option_authors(para: etree._Element) -> list[str]:
    authors = {
        (node.get(f"{W}author") or "").strip()
        for node in para.iter()
        if lname(node.tag) in REVISION_NAMES
    }
    return sorted(a for a in authors if a)


def option_timestamp(para: etree._Element) -> datetime:
    timestamps = [
        parse_ts(node.get(f"{W}date"))
        for node in para.iter()
        if lname(node.tag) in REVISION_NAMES
    ]
    return min(timestamps) if timestamps else datetime.max.replace(tzinfo=timezone.utc)


def option_signature(para: etree._Element) -> Counter[str]:
    values: list[str] = []
    for node in para.iter():
        name = lname(node.tag)
        if name not in REVISION_NAMES:
            continue
        kind = "ins" if name in {"ins", "moveTo"} else "del"
        author = (node.get(f"{W}author") or "").strip()
        ts = node.get(f"{W}date") or ""
        text = text_from_revision_node(node)
        if text:
            values.append(f"{author}|{ts}|{kind}|{text}")
    return Counter(values)


def option_changes(para: etree._Element) -> list[RevisionChange]:
    changes: list[RevisionChange] = []
    for node in para.iter():
        name = lname(node.tag)
        if name not in REVISION_NAMES:
            continue
        kind = "ins" if name in {"ins", "moveTo"} else "del"
        text = text_from_revision_node(node)
        if not text:
            continue
        changes.append(
            RevisionChange(
                author=(node.get(f"{W}author") or "").strip() or "(khong ro author)",
                timestamp=parse_ts(node.get(f"{W}date")),
                kind=kind,
                text=text,
            )
        )
    return changes


def collect_options(path: Path, original_locations: dict[str, etree._Element]) -> dict[str, RevisionOption]:
    root = read_doc_root(path)
    locations = para_locations(root)
    out: dict[str, RevisionOption] = {}
    for key, para in locations.items():
        if not has_revision(para):
            continue
        original_para = original_locations.get(key)
        original_text = visible_text(original_para, accepted=True) if original_para is not None else ""
        out[key] = RevisionOption(
            key=key,
            source_file=path,
            element=para,
            authors=option_authors(para),
            timestamp=option_timestamp(para),
            original_text=original_text,
            edited_text=visible_text(para, accepted=True),
            signature=option_signature(para),
            changes=option_changes(para),
        )
    return out


def same_revision(a: RevisionOption, b: RevisionOption) -> bool:
    return a.signature == b.signature or a.edited_text == b.edited_text


def strip_comment_markers(element: etree._Element) -> None:
    for node in list(element.iter()):
        if lname(node.tag) in COMMENT_MARKERS:
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)


def max_w_id(*roots: etree._Element) -> int:
    max_id = 0
    for root in roots:
        for node in root.iter():
            value = node.get(f"{W}id")
            if value and value.isdigit():
                max_id = max(max_id, int(value))
    return max_id


def renumber_revisions(element: etree._Element, next_id: int) -> int:
    for node in element.iter():
        if lname(node.tag) in REVISION_NAMES:
            node.set(f"{W}id", str(next_id))
            next_id += 1
    return next_id


def replace_para(dst_para: etree._Element, src_para: etree._Element, next_revision_id: int) -> tuple[etree._Element, int]:
    new_para = copy.deepcopy(src_para)
    strip_comment_markers(new_para)
    next_revision_id = renumber_revisions(new_para, next_revision_id)

    parent = dst_para.getparent()
    if parent is None:
        raise ValueError("Cannot replace paragraph without parent")
    idx = parent.index(dst_para)
    parent.remove(dst_para)
    parent.insert(idx, new_para)
    return new_para, next_revision_id


def ensure_comments_root(tmp_dir: Path) -> etree._Element:
    comments_path = tmp_dir / "word" / "comments.xml"
    if comments_path.exists():
        return etree.parse(str(comments_path)).getroot()
    return etree.fromstring(f'<w:comments xmlns:w="{NS_W}" xmlns:w14="{NS_W14}"/>'.encode("utf-8"))


def update_content_types(tmp_dir: Path) -> None:
    path = tmp_dir / "[Content_Types].xml"
    tree = etree.parse(str(path))
    root = tree.getroot()
    found = any(
        node.get("PartName") == "/word/comments.xml"
        for node in root.iter(f"{{{NS_CT}}}Override")
    )
    if not found:
        node = etree.SubElement(root, f"{{{NS_CT}}}Override")
        node.set("PartName", "/word/comments.xml")
        node.set("ContentType", CT_COMMENTS)
    tree.write(str(path), xml_declaration=True, encoding="UTF-8", standalone=True)


def update_rels(tmp_dir: Path) -> None:
    path = tmp_dir / "word" / "_rels" / "document.xml.rels"
    tree = etree.parse(str(path))
    root = tree.getroot()
    found = any(node.get("Type") == REL_COMMENTS for node in root)
    if not found:
        used = {node.get("Id") for node in root}
        rid = next(f"rId{i}" for i in range(100, 1000) if f"rId{i}" not in used)
        node = etree.SubElement(root, f"{{{NS_REL}}}Relationship")
        node.set("Id", rid)
        node.set("Type", REL_COMMENTS)
        node.set("Target", "comments.xml")
    tree.write(str(path), xml_declaration=True, encoding="UTF-8", standalone=True)


def insert_after_ppr(para: etree._Element, node: etree._Element) -> None:
    idx = 1 if len(para) and para[0].tag == f"{W}pPr" else 0
    para.insert(idx, node)


def add_comment_run(parent: etree._Element, run_data: CommentRun) -> None:
    run = etree.SubElement(parent, f"{W}r")
    if run_data.bold or run_data.underline or run_data.strike:
        rpr = etree.SubElement(run, f"{W}rPr")
        if run_data.bold:
            etree.SubElement(rpr, f"{W}b")
        if run_data.underline:
            underline = etree.SubElement(rpr, f"{W}u")
            underline.set(f"{W}val", "single")
        if run_data.strike:
            etree.SubElement(rpr, f"{W}strike")
    text = etree.SubElement(run, f"{W}t")
    text.set(XML_SPACE, "preserve")
    text.text = run_data.text


def append_comment(
    comments_root: etree._Element,
    para: etree._Element,
    comment_id: int,
    title: str,
    lines: list[list[CommentRun]],
) -> None:
    comment = etree.SubElement(comments_root, f"{W}comment")
    comment.set(f"{W}id", str(comment_id))
    comment.set(f"{W}author", title)
    comment.set(f"{W}date", datetime.now(timezone.utc).isoformat())

    cpara = etree.SubElement(comment, f"{W}p")
    para_id = f"{comment_id:08X}"[-8:]
    cpara.set(f"{W14}paraId", para_id)
    cpara.set(f"{W14}textId", para_id)

    for idx, line in enumerate(lines):
        for run_data in line:
            add_comment_run(cpara, run_data)
        if idx < len(lines) - 1:
            etree.SubElement(cpara, f"{W}br")

    start = etree.Element(f"{W}commentRangeStart")
    start.set(f"{W}id", str(comment_id))
    insert_after_ppr(para, start)

    end = etree.Element(f"{W}commentRangeEnd")
    end.set(f"{W}id", str(comment_id))
    para.append(end)

    ref_run = etree.Element(f"{W}r")
    rpr = etree.SubElement(ref_run, f"{W}rPr")
    style = etree.SubElement(rpr, f"{W}rStyle")
    style.set(f"{W}val", "CommentReference")
    ref = etree.SubElement(ref_run, f"{W}commentReference")
    ref.set(f"{W}id", str(comment_id))
    para.append(ref_run)


def short(text: str, limit: int = 900) -> str:
    text = norm(text)
    if len(text) <= limit:
        return text
    return text[: limit - 3] + "..."


def grouped_changes(options: list[RevisionOption]) -> list[tuple[str, datetime, list[RevisionChange]]]:
    entries: list[tuple[datetime, str, int, RevisionChange]] = []
    order = 0
    for option in options:
        for change in option.changes:
            entries.append((change.timestamp, change.author, order, change))
            order += 1
    entries.sort(key=lambda item: (item[0], item[1], item[2]))

    by_author: dict[str, tuple[datetime, list[tuple[datetime, int, RevisionChange]]]] = {}
    for timestamp, author, original_order, change in entries:
        if author not in by_author:
            by_author[author] = (timestamp, [])
        first_timestamp, changes = by_author[author]
        if timestamp < first_timestamp:
            first_timestamp = timestamp
        changes.append((timestamp, original_order, change))
        by_author[author] = (first_timestamp, changes)

    groups: list[tuple[str, datetime, list[RevisionChange]]] = []
    for author, (first_timestamp, changes) in by_author.items():
        ordered_changes = [
            change
            for _, _, change in sorted(changes, key=lambda item: (item[0], item[1]))
        ]
        groups.append((author, first_timestamp, ordered_changes))
    groups.sort(key=lambda item: (item[1], item[0]))
    return groups


def action_label(kind: str) -> str:
    return "Thêm" if kind == "ins" else "Xóa"


def compact_adjacent_changes(changes: list[RevisionChange]) -> list[RevisionChange]:
    compacted: list[RevisionChange] = []
    for change in changes:
        if (
            compacted
            and compacted[-1].kind == change.kind
            and compacted[-1].timestamp == change.timestamp
        ):
            compacted[-1].text = norm(f"{compacted[-1].text} {change.text}")
        else:
            compacted.append(
                RevisionChange(
                    author=change.author,
                    timestamp=change.timestamp,
                    kind=change.kind,
                    text=change.text,
                )
            )
    return compacted


def group_changes_by_action(changes: list[RevisionChange]) -> list[tuple[str, list[RevisionChange]]]:
    grouped: dict[str, list[RevisionChange]] = {}
    action_order: list[str] = []
    for change in compact_adjacent_changes(changes):
        if change.kind not in grouped:
            grouped[change.kind] = []
            action_order.append(change.kind)
        grouped[change.kind].append(change)
    return [(kind, grouped[kind]) for kind in action_order]


def action_comment_line(kind: str, changes: list[RevisionChange]) -> list[CommentRun]:
    line = [CommentRun(f"   {action_label(kind)}: ")]
    for idx, change in enumerate(changes):
        if idx:
            line.append(CommentRun(" và "))
        line.append(CommentRun("\""))
        line.append(
            CommentRun(
                short(change.text, limit=500),
                underline=kind == "ins",
                strike=kind == "del",
            )
        )
        line.append(CommentRun("\""))
    return line


def revision_comment_lines(
    _title: str,
    original_text: str,
    options: list[RevisionOption],
) -> list[list[CommentRun]]:
    lines: list[list[CommentRun]] = [
        [CommentRun("Nội dung gốc:", bold=True)],
        [CommentRun(f"\"{short(original_text) or '(trống)'}\"")],
        [],
        [CommentRun("Nội dung điều chỉnh:", bold=True)],
    ]

    for group_idx, (author, timestamp, changes) in enumerate(grouped_changes(options), 1):
        lines.append([CommentRun(f"{group_idx}. {author} ({fmt_comment_ts(timestamp)})", bold=True)])
        for kind, action_changes in group_changes_by_action(changes):
            lines.append(action_comment_line(kind, action_changes))
        lines.append([])
    if lines and not lines[-1]:
        lines.pop()
    return lines


def read_selected_files(report_path: Path) -> list[Path]:
    data = json.loads(report_path.read_text(encoding="utf-8"))
    selected = data.get("selected_files")
    if not isinstance(selected, list) or not selected:
        raise ValueError(f"Khong thay selected_files trong report: {report_path}")
    return [Path(item).resolve() for item in selected]


def write_zip_from_dir(tmp_dir: Path, output_path: Path) -> None:
    if output_path.exists():
        output_path.unlink()
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for dirpath, _, filenames in os.walk(tmp_dir):
            for filename in filenames:
                full = Path(dirpath) / filename
                zf.write(full, full.relative_to(tmp_dir))


def merge_docx(original: Path, selected_files: list[Path], output: Path, merge_report: Path) -> dict[str, object]:
    if not is_docx(original):
        raise ValueError(f"File goc khong hop le: {original}")
    for file in selected_files:
        if not is_docx(file):
            raise ValueError(f"File selected khong hop le: {file}")

    original_root_for_scan = read_doc_root(original)
    original_locations_for_scan = para_locations(original_root_for_scan)
    all_options_by_file = [
        collect_options(file, original_locations_for_scan)
        for file in selected_files
    ]

    by_key: dict[str, list[RevisionOption]] = {}
    for options in all_options_by_file:
        for key, option in options.items():
            by_key.setdefault(key, []).append(option)

    output.parent.mkdir(parents=True, exist_ok=True)
    merge_report.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(original, output)

    applied: list[dict[str, object]] = []
    duplicate: list[dict[str, object]] = []
    conflicts: list[dict[str, object]] = []
    histories: list[dict[str, object]] = []
    missing: list[dict[str, object]] = []

    with tempfile.TemporaryDirectory() as tmp_name:
        tmp_dir = Path(tmp_name)
        with zipfile.ZipFile(output) as zf:
            zf.extractall(tmp_dir)

        doc_path = tmp_dir / "word" / "document.xml"
        doc_tree = etree.parse(str(doc_path))
        doc_root = doc_tree.getroot()
        comments_root = ensure_comments_root(tmp_dir)
        out_locations = para_locations(doc_root)

        next_revision_id = max_w_id(doc_root) + 1
        next_comment_id = max_w_id(doc_root, comments_root) + 1

        for key in sorted(by_key.keys()):
            options = sorted(by_key[key], key=lambda x: (x.timestamp, x.source_file.name))
            dst_para = out_locations.get(key)
            if dst_para is None:
                missing.append({"location": key, "files": [str(o.source_file) for o in options]})
                continue

            unique_options: list[RevisionOption] = []
            for option in options:
                if any(same_revision(option, old) for old in unique_options):
                    duplicate.append({
                        "location": key,
                        "file": str(option.source_file),
                        "authors": option.authors,
                    })
                else:
                    unique_options.append(option)

            if len(unique_options) == 1:
                chosen = unique_options[0]
                new_para, next_revision_id = replace_para(dst_para, chosen.element, next_revision_id)
                out_locations[key] = new_para
                history_comment = len(chosen.authors) > 1
                if history_comment:
                    append_comment(
                        comments_root,
                        new_para,
                        next_comment_id,
                        "Lịch sử điều chỉnh.",
                        revision_comment_lines(
                            "Lịch sử điều chỉnh.",
                            chosen.original_text,
                            [chosen],
                        ),
                    )
                    next_comment_id += 1
                    histories.append({
                        "location": key,
                        "file": str(chosen.source_file),
                        "authors": chosen.authors,
                        "timestamp": fmt_ts(chosen.timestamp),
                    })
                applied.append({
                    "location": key,
                    "file": str(chosen.source_file),
                    "authors": chosen.authors,
                    "timestamp": fmt_ts(chosen.timestamp),
                    "history_comment": history_comment,
                })
                continue

            original_text = visible_text(dst_para, accepted=True)
            append_comment(
                comments_root,
                dst_para,
                next_comment_id,
                "Xung đột điều chỉnh.",
                revision_comment_lines(
                    "Xung đột điều chỉnh.",
                    original_text,
                    unique_options,
                ),
            )
            next_comment_id += 1
            conflicts.append({
                "location": key,
                "original_text": original_text,
                "options": [
                    {
                        "file": str(option.source_file),
                        "authors": option.authors,
                        "timestamp": fmt_ts(option.timestamp),
                        "edited_text": option.edited_text,
                    }
                    for option in unique_options
                ],
            })

        (tmp_dir / "word" / "comments.xml").write_bytes(
            etree.tostring(comments_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        )
        doc_tree.write(str(doc_path), xml_declaration=True, encoding="UTF-8", standalone=True)
        update_content_types(tmp_dir)
        update_rels(tmp_dir)
        write_zip_from_dir(tmp_dir, output)

    report = {
        "summary": {
            "original": str(original),
            "output": str(output),
            "selected_files": len(selected_files),
            "changed_locations": len(by_key),
            "applied_locations": len(applied),
            "duplicate_locations": len(duplicate),
            "conflict_locations": len(conflicts),
            "history_comments": len(histories),
            "missing_locations": len(missing),
        },
        "selected_files": [str(file) for file in selected_files],
        "applied": applied,
        "histories": histories,
        "duplicates": duplicate,
        "conflicts": conflicts,
        "missing": missing,
    }
    merge_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Tong hop chinh sua tu cac file DOCX selected.")
    parser.add_argument("--original", required=True, help="File goc/base DOCX.")
    parser.add_argument("--report", default="ket_qua_phan_loai.json", help="Report phan loai co selected_files.")
    parser.add_argument("--selected", nargs="*", help="Danh sach file selected. Neu bo trong se doc tu --report.")
    parser.add_argument("--output", default="file_tong_hop_chinh_sua.docx", help="File DOCX output.")
    parser.add_argument("--merge-report", default="ket_qua_tong_hop.json", help="File JSON report output.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    original = Path(args.original).resolve()
    output = Path(args.output).resolve()
    merge_report = Path(args.merge_report).resolve()
    selected_files = [Path(item).resolve() for item in args.selected] if args.selected else read_selected_files(Path(args.report).resolve())

    report = merge_docx(original, selected_files, output, merge_report)
    summary = report["summary"]
    safe_print("Done.")
    safe_print(f"Applied locations: {summary['applied_locations']}")
    safe_print(f"Conflict locations: {summary['conflict_locations']}")
    safe_print(f"History comments: {summary['history_comments']}")
    safe_print(f"Duplicate skipped: {summary['duplicate_locations']}")
    safe_print(f"Output DOCX: {output}")
    safe_print(f"Report: {merge_report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
