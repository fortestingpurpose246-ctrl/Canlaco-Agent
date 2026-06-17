from __future__ import annotations

import csv
import json
import re
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable

from lxml import etree


NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{NS_W}}}"

CSV_FIELDS = [
    "ten_file",
    "ngay_thang_comment",
    "nguoi_comment",
    "noi_dung_comment",
    "giai_thich_y_nghia_comment",
    "context_paragraph",
    "noi_dung_duoc_gan_comment",
    "vi_tri",
    "comment_id",
]


@dataclass
class CommentInsight:
    record_id: str
    filename: str
    comment_id: str
    comment_date: str
    commenter: str
    comment_text: str
    paragraph_context: str
    anchored_text: str
    location: str
    explanation: str = ""

    def to_csv_row(self) -> dict[str, str]:
        return {
            "ten_file": self.filename,
            "ngay_thang_comment": self.comment_date,
            "nguoi_comment": self.commenter,
            "noi_dung_comment": self.comment_text,
            "giai_thich_y_nghia_comment": self.explanation,
            "context_paragraph": self.paragraph_context,
            "noi_dung_duoc_gan_comment": self.anchored_text,
            "vi_tri": self.location,
            "comment_id": self.comment_id,
        }


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def clip_text(text: str, limit: int = 900) -> str:
    text = normalize_text(text)
    if len(text) <= limit:
        return text
    return text[: limit - 3].rstrip() + "..."


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def read_docx_xml(docx_path: Path, part_name: str) -> etree._Element | None:
    try:
        with zipfile.ZipFile(docx_path) as zf:
            if part_name not in zf.namelist():
                return None
            return etree.fromstring(zf.read(part_name))
    except (OSError, zipfile.BadZipFile, etree.XMLSyntaxError):
        return None


def text_from_element(element: etree._Element) -> str:
    parts: list[str] = []
    for node in element.iter():
        if node.tag in {f"{W}t", f"{W}delText"} and node.text:
            parts.append(node.text)
    return normalize_text("".join(parts))


def paragraph_anchor_contexts(document_root: etree._Element) -> dict[str, dict[str, str]]:
    contexts: dict[str, dict[str, str]] = {}
    paragraphs = list(document_root.iter(f"{W}p"))

    for para_index, paragraph in enumerate(paragraphs, 1):
        paragraph_text = text_from_element(paragraph)
        if not paragraph_text:
            continue

        active_ids: list[str] = []
        seen_ids: set[str] = set()
        selected_text_by_id: dict[str, list[str]] = {}

        for node in paragraph.iter():
            name = local_name(node.tag)
            if name == "commentRangeStart":
                comment_id = node.get(f"{W}id")
                if comment_id:
                    active_ids.append(comment_id)
                    seen_ids.add(comment_id)
                    selected_text_by_id.setdefault(comment_id, [])
                continue

            if name == "commentReference":
                comment_id = node.get(f"{W}id")
                if comment_id:
                    seen_ids.add(comment_id)
                    selected_text_by_id.setdefault(comment_id, [])
                continue

            if node.tag in {f"{W}t", f"{W}delText"} and node.text and active_ids:
                for comment_id in active_ids:
                    selected_text_by_id.setdefault(comment_id, []).append(node.text)
                continue

            if name == "commentRangeEnd":
                comment_id = node.get(f"{W}id")
                if comment_id and comment_id in active_ids:
                    active_ids.remove(comment_id)

        for comment_id in seen_ids:
            contexts.setdefault(
                comment_id,
                {
                    "paragraph_context": paragraph_text,
                    "anchored_text": normalize_text("".join(selected_text_by_id.get(comment_id, []))),
                    "location": f"paragraph:{para_index}",
                },
            )

    return contexts


def extract_comment_insights(docx_path: Path) -> list[CommentInsight]:
    comments_root = read_docx_xml(docx_path, "word/comments.xml")
    document_root = read_docx_xml(docx_path, "word/document.xml")
    if comments_root is None:
        return []

    contexts = paragraph_anchor_contexts(document_root) if document_root is not None else {}
    records: list[CommentInsight] = []

    for index, comment in enumerate(comments_root.findall(f"{W}comment"), 1):
        comment_id = comment.get(f"{W}id") or str(index)
        comment_text = text_from_element(comment)
        if not comment_text:
            continue

        context = contexts.get(comment_id, {})
        record_id = f"{docx_path.name}#{comment_id}#{index}"
        records.append(
            CommentInsight(
                record_id=record_id,
                filename=docx_path.name,
                comment_id=comment_id,
                comment_date=comment.get(f"{W}date") or "",
                commenter=comment.get(f"{W}author") or "(khong ro nguoi comment)",
                comment_text=comment_text,
                paragraph_context=context.get("paragraph_context", ""),
                anchored_text=context.get("anchored_text", ""),
                location=context.get("location", ""),
            )
        )
    return records


def make_local_explanation(record: CommentInsight) -> str:
    target = record.anchored_text or record.paragraph_context
    target = clip_text(target, 220)
    comment = clip_text(record.comment_text, 280)
    if target:
        return (
            f"Comment nay lien quan den doan hop dong: \"{target}\". "
            f"Y kien cua {record.commenter} la: \"{comment}\". "
            "Can doi chieu noi dung gop y voi doan hop dong de xac dinh nguoi comment "
            "dang yeu cau sua cau chu, bo sung dieu kien, lam ro rui ro, hoac thong nhat cach dien dat."
        )
    return (
        f"Y kien cua {record.commenter} la: \"{comment}\". "
        "Khong tim thay paragraph anchor trong document.xml, nen can mo file Word de xem vi tri comment chinh xac."
    )


def apply_local_explanations(records: Iterable[CommentInsight]) -> None:
    for record in records:
        if not record.explanation:
            record.explanation = make_local_explanation(record)


def llm_payload(records: Iterable[CommentInsight]) -> list[dict[str, str]]:
    return [
        {
            "record_id": record.record_id,
            "filename": record.filename,
            "comment_date": record.comment_date,
            "commenter": record.commenter,
            "comment_text": clip_text(record.comment_text, 900),
            "paragraph_context": clip_text(record.paragraph_context, 1200),
            "anchored_text": clip_text(record.anchored_text, 500),
            "location": record.location,
        }
        for record in records
    ]


def parse_llm_explanations(text: str) -> dict[str, str]:
    stripped = text.strip()
    candidates = [stripped]

    fenced = re.search(r"```(?:json)?\s*(.*?)```", stripped, flags=re.DOTALL | re.IGNORECASE)
    if fenced:
        candidates.insert(0, fenced.group(1).strip())

    array_match = re.search(r"\[\s*\{.*\}\s*\]", stripped, flags=re.DOTALL)
    if array_match:
        candidates.insert(0, array_match.group(0))

    object_match = re.search(r"\{\s*\".*\}\s*", stripped, flags=re.DOTALL)
    if object_match:
        candidates.append(object_match.group(0))

    for candidate in candidates:
        try:
            data = json.loads(candidate)
        except json.JSONDecodeError:
            continue

        if isinstance(data, list):
            output: dict[str, str] = {}
            for item in data:
                if not isinstance(item, dict):
                    continue
                record_id = str(item.get("record_id", "")).strip()
                explanation = str(item.get("explanation", "")).strip()
                if record_id and explanation:
                    output[record_id] = explanation
            if output:
                return output

        if isinstance(data, dict):
            if "items" in data and isinstance(data["items"], list):
                nested = parse_llm_explanations(json.dumps(data["items"], ensure_ascii=False))
                if nested:
                    return nested
            output = {
                str(key): str(value).strip()
                for key, value in data.items()
                if isinstance(value, str) and value.strip()
            }
            if output:
                return output

    return {}


def write_comment_csv(records: Iterable[CommentInsight], csv_path: Path) -> None:
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    with csv_path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=CSV_FIELDS)
        writer.writeheader()
        for record in records:
            writer.writerow(record.to_csv_row())


def build_comment_chat_summary(records: list[CommentInsight], *, max_items: int = 8) -> str:
    if not records:
        return "Khong tim thay comment/gop y nao trong file tong hop."

    by_author: dict[str, int] = {}
    for record in records:
        by_author[record.commenter] = by_author.get(record.commenter, 0) + 1

    author_line = ", ".join(f"{author}: {count}" for author, count in sorted(by_author.items()))
    lines = [
        f"Da doc {len(records)} comment/gop y trong file tong hop.",
        f"Nguoi gop y: {author_line}.",
        "",
        "Cac y kien dang chu y:",
    ]

    for record in records[:max_items]:
        context = clip_text(record.anchored_text or record.paragraph_context, 180)
        explanation = clip_text(record.explanation, 360)
        lines.extend(
            [
                f"- {record.commenter} ({record.comment_date or 'khong ro ngay'}):",
                f"  Comment: {clip_text(record.comment_text, 220)}",
                f"  Context: {context or 'khong tim thay paragraph anchor'}",
                f"  Giai thich: {explanation}",
            ]
        )

    if len(records) > max_items:
        lines.append(f"... Con {len(records) - max_items} comment khac da duoc luu trong file CSV.")

    return "\n".join(lines)


def records_to_dicts(records: Iterable[CommentInsight]) -> list[dict[str, str]]:
    return [asdict(record) for record in records]

