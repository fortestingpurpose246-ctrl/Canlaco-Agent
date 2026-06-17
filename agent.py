from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterable, Sequence

from comment_insights import (
    CommentInsight,
    apply_local_explanations,
    build_comment_chat_summary,
    extract_comment_insights,
    llm_payload,
    parse_llm_explanations,
    records_to_dicts,
    write_comment_csv,
)


DEFAULT_BASE_URL = "https://maas-llm-aiplatform-hcm.api.vngcloud.vn/v1"
DEFAULT_MODEL = "qwen/qwen3-5-27b"
INTENT_AGGREGATE = "aggregate"
INTENT_METRICS = "metrics"
INTENT_ANALYSIS = "analysis"
INTENT_CHAT = "chat"

BASE_DIR = Path(__file__).resolve().parent


def load_agent_config() -> dict[str, object]:
    config_path = BASE_DIR / "agent.json"
    if not config_path.exists():
        return {}
    try:
        return json.loads(config_path.read_text(encoding="utf-8"))
    except Exception:
        return {}


AGENT_CONFIG = load_agent_config()
DEFAULT_BASE_URL = str(AGENT_CONFIG.get("default_base_url", DEFAULT_BASE_URL))
DEFAULT_MODEL = str(AGENT_CONFIG.get("default_model", DEFAULT_MODEL))


class AgentError(RuntimeError):
    pass


@dataclass(frozen=True)
class UploadedDocument:
    filename: str
    content: bytes


@dataclass
class StepResult:
    name: str
    command: list[str]
    cwd: Path
    returncode: int
    stdout: str
    stderr: str
    seconds: float

    @property
    def ok(self) -> bool:
        return self.returncode == 0

    def short_log(self, limit: int = 1600) -> str:
        text = "\n".join(part for part in (self.stdout, self.stderr) if part).strip()
        if len(text) <= limit:
            return text
        return text[-limit:]


@dataclass
class PipelineArtifact:
    label: str
    path: Path
    mime_type: str


@dataclass
class PipelineResult:
    run_dir: Path
    steps: list[StepResult] = field(default_factory=list)
    artifacts: list[PipelineArtifact] = field(default_factory=list)
    summary: dict[str, object] = field(default_factory=dict)
    assistant_message: str = ""

    def as_dict(self) -> dict[str, object]:
        return {
            "run_dir": str(self.run_dir),
            "artifacts": [
                {"label": item.label, "path": str(item.path), "mime_type": item.mime_type}
                for item in self.artifacts
            ],
            "summary": self.summary,
            "steps": [
                {
                    "name": step.name,
                    "returncode": step.returncode,
                    "seconds": round(step.seconds, 2),
                    "stdout_tail": step.stdout[-1200:],
                    "stderr_tail": step.stderr[-1200:],
                }
                for step in self.steps
            ],
        }


ProgressCallback = Callable[[str], None]


def strip_accents(text: str) -> str:
    normalized = unicodedata.normalize("NFD", text.casefold())
    return "".join(char for char in normalized if unicodedata.category(char) != "Mn")


def classify_user_request(prompt: str) -> str:
    text = strip_accents(prompt)

    analysis_terms = (
        "phan tich",
        "giai thich",
        "y nghia",
        "noi dung gop y",
        "doc context",
        "so sanh voi gop y",
        "xuat file",
        "xuat csv",
        "csv",
    )
    if any(term in text for term in analysis_terms):
        return INTENT_ANALYSIS

    metrics_terms = (
        "hien thi ket qua",
        "ket qua tong hop",
        "bao nhieu",
        "so luong",
        "thong ke",
        "moi nguoi",
        "nguoi gop y",
        "so nguoi",
    )
    if any(term in text for term in metrics_terms):
        return INTENT_METRICS

    aggregate_terms = (
        "tong hop",
        "kiem tra",
        "xu ly",
        "chay",
        "run",
        "pipeline",
        "hop dong",
    )
    if any(term in text for term in aggregate_terms):
        return INTENT_AGGREGATE

    return INTENT_CHAT


def safe_filename(name: str) -> str:
    raw = Path(name).name.strip() or "uploaded.docx"
    raw = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", raw)
    raw = re.sub(r"\s+", " ", raw).strip(" .")
    return raw or "uploaded.docx"


def ensure_unique_path(directory: Path, filename: str) -> Path:
    target = directory / filename
    if not target.exists():
        return target
    stem = target.stem
    suffix = target.suffix
    for idx in range(2, 1000):
        candidate = directory / f"{stem}_{idx}{suffix}"
        if not candidate.exists():
            return candidate
    raise AgentError(f"Qua nhieu file trung ten: {filename}")


def read_json(path: Path) -> dict[str, object]:
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        return {"_error": f"Khong doc duoc JSON {path.name}: {exc}"}


def discover_skill_scripts(root: Path) -> tuple[Path, Path, list[Path]]:
    step1 = sorted(root.glob("1_*.py"))
    step2 = sorted(root.glob("2_*.py"))
    step3 = sorted(root.glob("3_*.py"))
    if len(step1) != 1:
        raise AgentError(f"Can dung 1 file 1_*.py, tim thay {len(step1)}")
    if len(step2) != 1:
        raise AgentError(f"Can dung 1 file 2_*.py, tim thay {len(step2)}")
    if len(step3) != 2:
        raise AgentError(f"Can dung 2 file 3_*.py, tim thay {len(step3)}")
    return step1[0], step2[0], step3


class LocalLLMClient:
    def complete(self, messages: list[dict[str, str]]) -> str:
        user_message = messages[-1]["content"] if messages else ""
        try:
            payload_start = user_message.index("{")
            payload = json.loads(user_message[payload_start:])
        except Exception:
            payload = {}

        if not payload:
            return (
                "Dang o runtime local nen minh khong goi LLM cloud. "
                "Hay tai len file DOCX va yeu cau kiem tra/tong hop de test pipeline."
            )

        summary = payload.get("summary", {}) if isinstance(payload, dict) else {}
        artifacts = payload.get("artifacts", []) if isinstance(payload, dict) else []
        step_summary = summary.get("step_summary", {}) if isinstance(summary, dict) else {}

        lines = [
            "Da chay xong pipeline local.",
            f"- Buoc 1 tao file goc: {step_summary.get('step1', 'done')}",
            f"- Buoc 2 phan loai: {step_summary.get('step2', 'done')}",
            f"- Hai buoc 3 da chay song song: {step_summary.get('step3', 'done')}",
        ]
        if isinstance(artifacts, list) and artifacts:
            names = [str(item.get("label", "")) for item in artifacts if isinstance(item, dict)]
            lines.append("- File ket qua: " + ", ".join(name for name in names if name))
        lines.append("Ban co the tai cac file output ben duoi de kiem tra trong Word.")
        return "\n".join(lines)


class QwenLLMClient:
    def __init__(
        self,
        *,
        api_key: str | None = None,
        base_url: str | None = None,
        model: str | None = None,
        temperature: float | None = None,
        top_p: float | None = None,
        max_tokens: int | None = None,
    ) -> None:
        self.api_key = api_key or os.getenv("AI_PLATFORM_API_KEY") or os.getenv("OPENAI_API_KEY")
        if not self.api_key:
            raise AgentError("Thieu AI_PLATFORM_API_KEY cho runtime container.")
        self.base_url = base_url or os.getenv("AI_PLATFORM_BASE_URL", DEFAULT_BASE_URL)
        self.model = model or os.getenv("AI_PLATFORM_MODEL", DEFAULT_MODEL)
        self.temperature = temperature if temperature is not None else float(AGENT_CONFIG.get("llm_temperature", 0.4))
        self.top_p = top_p if top_p is not None else float(AGENT_CONFIG.get("llm_top_p", 0.95))
        self.max_tokens = max_tokens if max_tokens is not None else int(AGENT_CONFIG.get("llm_max_tokens", 2048))

    def complete(self, messages: list[dict[str, str]]) -> str:
        try:
            from openai import OpenAI
        except ImportError as exc:
            raise AgentError("Chua cai package openai. Hay chay: pip install -r requirements.txt") from exc

        client = OpenAI(base_url=self.base_url, api_key=self.api_key)
        response = client.chat.completions.create(
            model=self.model,
            messages=messages,
            max_tokens=self.max_tokens,
            temperature=self.temperature,
            top_p=self.top_p,
        )
        return response.choices[0].message.content or ""


class DocumentAgent:
    def __init__(
        self,
        *,
        root_dir: str | Path | None = None,
        runs_dir: str | Path | None = None,
        runtime: str | None = None,
    ) -> None:
        self.root_dir = Path(root_dir or Path(__file__).resolve().parent).resolve()
        runs_dir_value = runs_dir or os.getenv("AGENT_RUNS_DIR") or AGENT_CONFIG.get("runs_dir") or self.root_dir / "runs"
        runs_path = Path(runs_dir_value)
        if not runs_path.is_absolute():
            runs_path = self.root_dir / runs_path
        self.runs_dir = runs_path.resolve()
        self.runtime = (runtime or os.getenv("AGENT_RUNTIME") or "auto").lower()
        self.step1_script, self.step2_script, self.step3_scripts = discover_skill_scripts(self.root_dir)
        self.llm = self._build_llm()

    def _build_llm(self) -> LocalLLMClient | QwenLLMClient:
        if self.runtime == "container":
            return QwenLLMClient()
        if self.runtime == "local":
            return LocalLLMClient()
        if os.getenv("AI_PLATFORM_API_KEY") or os.getenv("OPENAI_API_KEY"):
            return QwenLLMClient()
        return LocalLLMClient()

    def chat(self, user_prompt: str) -> str:
        messages = [
            {
                "role": "system",
                "content": str(
                    AGENT_CONFIG.get(
                        "chat_system_prompt",
                        "Ban la tro ly AI cho ung dung tong hop file DOCX. Tra loi ngan gon bang tieng Viet.",
                    )
                ),
            },
            {"role": "user", "content": user_prompt},
        ]
        return self.llm.complete(messages)

    def run_pipeline(
        self,
        *,
        uploaded_files: Sequence[UploadedDocument],
        user_prompt: str,
        response_mode: str = INTENT_AGGREGATE,
        explain_comments: bool = False,
        on_event: ProgressCallback | None = None,
    ) -> PipelineResult:
        callback = on_event or (lambda _message: None)
        docx_uploads = [item for item in uploaded_files if item.filename.lower().endswith(".docx")]
        if len(docx_uploads) < 2:
            raise AgentError("Pipeline can it nhat 2 file .docx de xac dinh file goc.")

        run_id = f"{time.strftime('%Y%m%d-%H%M%S')}-{time.time_ns() % 1_000_000:06d}"
        run_dir = self.runs_dir / run_id
        work_dir = run_dir / "work"
        output_dir = run_dir / "outputs"
        work_dir.mkdir(parents=True, exist_ok=False)
        output_dir.mkdir(parents=True, exist_ok=True)

        result = PipelineResult(run_dir=run_dir)
        saved_files = self._save_uploads(docx_uploads, work_dir)
        callback(f"Da luu {len(saved_files)} file upload vao {work_dir}")

        callback("Buoc 1: tao file goc bang skill 1_*.py")
        step1 = self._run_python("step1_create_original", [str(self.step1_script)], cwd=work_dir)
        result.steps.append(step1)
        self._raise_if_failed(step1)

        original_path = work_dir / "file_goc_output.docx"
        if not original_path.exists():
            raise AgentError("Buoc 1 khong tao ra file_goc_output.docx")

        callback("Buoc 2: phan loai va loc trung bang skill 2_*.py")
        report_path = work_dir / "ket_qua_phan_loai.json"
        step2 = self._run_python(
            "step2_classify",
            [
                str(self.step2_script),
                "--input-dir",
                str(work_dir),
                "--original",
                str(original_path),
                "--report",
                str(report_path),
            ],
            cwd=work_dir,
        )
        result.steps.append(step2)
        self._raise_if_failed(step2)

        callback("Buoc 3: chay song song hai skill 3_*.py")
        step3_results, step3_artifacts = self._run_step3_parallel(
            run_dir=run_dir,
            work_dir=work_dir,
            original_path=original_path,
            report_path=report_path,
            saved_files=saved_files,
            callback=callback,
        )
        result.steps.extend(step3_results)

        callback("Doc thong tin gop y/comment")
        comment_artifacts, comment_analysis = self._analyze_final_comments(
            run_dir=run_dir,
            step3_artifacts=step3_artifacts,
            explain_comments=explain_comments,
        )
        step3_artifacts.extend(comment_artifacts)

        result.artifacts = self._collect_artifacts(
            output_dir=output_dir,
            paths=[
                ("File goc", original_path, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                ("Bao cao phan loai", report_path, "application/json"),
                *step3_artifacts,
            ],
        )
        result.summary = self._build_summary(result, report_path, run_dir, comment_analysis)
        result.assistant_message = self._build_user_response(user_prompt, result, response_mode)
        return result

    def _save_uploads(self, uploaded_files: Sequence[UploadedDocument], work_dir: Path) -> list[Path]:
        saved: list[Path] = []
        for upload in uploaded_files:
            filename = safe_filename(upload.filename)
            target = ensure_unique_path(work_dir, filename)
            target.write_bytes(upload.content)
            saved.append(target)
        return saved

    def _run_step3_parallel(
        self,
        *,
        run_dir: Path,
        work_dir: Path,
        original_path: Path,
        report_path: Path,
        saved_files: Sequence[Path],
        callback: ProgressCallback,
    ) -> tuple[list[StepResult], list[tuple[str, Path, str]]]:
        comments_script = next((path for path in self.step3_scripts if "_cmt" in path.stem.lower()), self.step3_scripts[0])
        merge_script = next((path for path in self.step3_scripts if path != comments_script), self.step3_scripts[-1])

        comments_dir = run_dir / "step3_comments"
        comments_dir.mkdir(parents=True, exist_ok=True)
        for file in saved_files:
            shutil.copy2(file, comments_dir / file.name)
        shutil.copy2(original_path, comments_dir / original_path.name)

        merge_dir = run_dir / "step3_merge"
        merge_dir.mkdir(parents=True, exist_ok=True)
        merge_output = merge_dir / "file_tong_hop_chinh_sua.docx"
        merge_report = merge_dir / "ket_qua_tong_hop.json"

        jobs = {
            "step3_comments": (
                [str(comments_script)],
                comments_dir,
            ),
            "step3_merge_edits": (
                [
                    str(merge_script),
                    "--original",
                    str(original_path),
                    "--report",
                    str(report_path),
                    "--output",
                    str(merge_output),
                    "--merge-report",
                    str(merge_report),
                ],
                merge_dir,
            ),
        }

        step_results: list[StepResult] = []
        with ThreadPoolExecutor(max_workers=2) as executor:
            future_map = {
                executor.submit(self._run_python, name, args, cwd): name
                for name, (args, cwd) in jobs.items()
            }
            for future in as_completed(future_map):
                name = future_map[future]
                step = future.result()
                step_results.append(step)
                callback(f"{name} hoan thanh trong {step.seconds:.1f}s")
                self._raise_if_failed(step)

        artifacts: list[tuple[str, Path, str]] = []
        comments_output = comments_dir / "file tong hop.docx"
        if comments_output.exists():
            artifacts.append(
                (
                    "Tong hop comments",
                    comments_output,
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            )
        if merge_output.exists():
            artifacts.append(
                (
                    "Tong hop chinh sua",
                    merge_output,
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            )
        if merge_report.exists():
            artifacts.append(("Bao cao tong hop", merge_report, "application/json"))
        return step_results, artifacts

    def _analyze_final_comments(
        self,
        *,
        run_dir: Path,
        step3_artifacts: list[tuple[str, Path, str]],
        explain_comments: bool,
    ) -> tuple[list[tuple[str, Path, str]], dict[str, object]]:
        records: list[CommentInsight] = []
        source_artifacts = self._comment_source_artifacts(step3_artifacts)
        for _label, path, mime_type in source_artifacts:
            if mime_type != "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
                continue
            records.extend(extract_comment_insights(path))

        csv_path = ""
        artifacts: list[tuple[str, Path, str]] = []
        if explain_comments:
            if isinstance(self.llm, LocalLLMClient):
                apply_local_explanations(records)
            else:
                self._explain_comment_records_with_llm(records)

            output_csv = run_dir / "comment_analysis" / "phan_tich_gop_y.csv"
            write_comment_csv(records, output_csv)
            csv_path = str(output_csv)
            artifacts.append(("Phan tich gop y CSV", output_csv, "text/csv"))

        author_counts = self._comment_author_counts(records)

        summary = {
            "comment_count": len(records),
            "commenter_count": len(author_counts),
            "author_counts": author_counts,
            "csv_path": csv_path,
            "chat_summary": build_comment_chat_summary(records) if explain_comments else "",
            "records": records_to_dicts(records[:30]),
        }
        return artifacts, summary

    def _comment_source_artifacts(
        self,
        artifacts: list[tuple[str, Path, str]],
    ) -> list[tuple[str, Path, str]]:
        docx_artifacts = [
            item
            for item in artifacts
            if item[2] == "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        ]
        comment_outputs = [item for item in docx_artifacts if "comment" in strip_accents(item[0])]
        return comment_outputs or docx_artifacts

    def _comment_author_counts(self, records: Iterable[CommentInsight]) -> dict[str, int]:
        counts: dict[str, int] = {}
        for record in records:
            counts[record.commenter] = counts.get(record.commenter, 0) + 1
        return dict(sorted(counts.items(), key=lambda item: item[0].casefold()))

    def _explain_comment_records_with_llm(self, records: list[CommentInsight]) -> None:
        chunk_size = 12
        for start in range(0, len(records), chunk_size):
            chunk = records[start : start + chunk_size]
            messages = [
                {
                    "role": "system",
                    "content": (
                        "Ban la chuyen vien phan tich hop dong. "
                        "Nhiem vu: doc paragraph context cua hop dong va comment/gop y cua tung nguoi, "
                        "giai thich y nghia comment va comment dang yeu cau so sanh/sua/lam ro diem nao. "
                        "Chi dua ra nhan dinh dua tren context va comment duoc cung cap. "
                        "Tra ve JSON array, moi phan tu gom record_id va explanation."
                    ),
                },
                {
                    "role": "user",
                    "content": json.dumps(llm_payload(chunk), ensure_ascii=False, indent=2),
                },
            ]
            try:
                response = self.llm.complete(messages)
                explanations = parse_llm_explanations(response)
            except Exception:
                explanations = {}

            for record in chunk:
                record.explanation = explanations.get(record.record_id) or record.explanation
                if not record.explanation:
                    apply_local_explanations([record])

    def analyze_existing_outputs(
        self,
        *,
        artifacts: Sequence[dict[str, str]],
        previous_summary: dict[str, object] | None = None,
    ) -> tuple[str, list[dict[str, str]], dict[str, object]]:
        run_dir = self._summary_run_dir(previous_summary)
        step3_artifacts = [
            (
                str(item.get("label", "")),
                Path(str(item.get("path", ""))).resolve(),
                str(item.get("mime_type", "")),
            )
            for item in artifacts
            if item.get("path")
        ]

        new_artifacts, comment_analysis = self._analyze_final_comments(
            run_dir=run_dir,
            step3_artifacts=step3_artifacts,
            explain_comments=True,
        )
        output_dir = run_dir / "outputs"
        collected = self._collect_artifacts(output_dir=output_dir, paths=new_artifacts)
        artifact_dicts = [
            {"label": item.label, "path": str(item.path), "mime_type": item.mime_type}
            for item in collected
        ]

        message = self.format_comment_analysis_message(comment_analysis)
        return message, artifact_dicts, comment_analysis

    def _summary_run_dir(self, summary: dict[str, object] | None) -> Path:
        if summary:
            value = summary.get("run_dir")
            if isinstance(value, str) and value.strip():
                return Path(value).resolve()
        run_id = f"{time.strftime('%Y%m%d-%H%M%S')}-{time.time_ns() % 1_000_000:06d}"
        return self.runs_dir / run_id

    def format_metrics_message(self, summary: dict[str, object] | None) -> str:
        if not summary:
            return (
                "Chua co ket qua tong hop nao trong phien nay. "
                "Hay upload file hop dong va yeu cau tong hop truoc."
            )

        merge = summary.get("merge", {}) if isinstance(summary.get("merge"), dict) else {}
        classification = (
            summary.get("classification", {})
            if isinstance(summary.get("classification"), dict)
            else {}
        )
        comment_analysis = (
            summary.get("comment_analysis", {})
            if isinstance(summary.get("comment_analysis"), dict)
            else {}
        )
        author_counts = (
            comment_analysis.get("author_counts", {})
            if isinstance(comment_analysis.get("author_counts"), dict)
            else {}
        )

        changed_locations = merge.get("changed_locations", 0)
        applied_locations = merge.get("applied_locations", 0)
        conflict_locations = merge.get("conflict_locations", 0)
        duplicate_locations = merge.get("duplicate_locations", 0)
        selected_files = classification.get("selected_files", merge.get("selected_files", 0))
        comment_count = comment_analysis.get("comment_count", 0)
        commenter_count = comment_analysis.get("commenter_count", len(author_counts))

        lines = [
            "Ket qua tong hop hien co:",
            f"- So file chinh sua duoc chon: {selected_files}",
            f"- So vi tri sua doi: {changed_locations}",
            f"- Da ap dung truc tiep: {applied_locations}",
            f"- Vi tri xung dot can xem lai: {conflict_locations}",
            f"- Sua doi trung lap bi bo qua: {duplicate_locations}",
            f"- So gop y/comment: {comment_count}",
            f"- So nguoi gop y: {commenter_count}",
        ]

        if author_counts:
            lines.append("- So luong gop y cua moi nguoi:")
            for author, count in author_counts.items():
                lines.append(f"  - {author}: {count}")
        else:
            lines.append("- Chua tim thay thong tin nguoi gop y trong file comment output.")

        return "\n".join(lines)

    def format_comment_analysis_message(self, comment_analysis: dict[str, object] | None) -> str:
        if not comment_analysis:
            return (
                "Chua co du lieu comment de phan tich. "
                "Hay chay tong hop truoc hoac upload file hop dong roi yeu cau phan tich."
            )
        chat_summary = comment_analysis.get("chat_summary")
        if isinstance(chat_summary, str) and chat_summary.strip():
            csv_path = comment_analysis.get("csv_path")
            suffix = f"\n\nDa xuat CSV: {csv_path}" if csv_path else ""
            return chat_summary + suffix
        return self.format_metrics_message({"comment_analysis": comment_analysis})

    def _run_python(self, name: str, args: list[str], cwd: Path) -> StepResult:
        command = [sys.executable, *args]
        env = os.environ.copy()
        env.setdefault("PYTHONIOENCODING", "utf-8")
        started = time.perf_counter()
        completed = subprocess.run(
            command,
            cwd=str(cwd),
            text=True,
            encoding="utf-8",
            errors="replace",
            capture_output=True,
            env=env,
        )
        seconds = time.perf_counter() - started
        return StepResult(
            name=name,
            command=command,
            cwd=cwd,
            returncode=completed.returncode,
            stdout=completed.stdout,
            stderr=completed.stderr,
            seconds=seconds,
        )

    def _raise_if_failed(self, step: StepResult) -> None:
        if step.ok:
            return
        log = step.short_log()
        raise AgentError(f"{step.name} that bai voi ma {step.returncode}.\n{log}")

    def _collect_artifacts(
        self,
        *,
        output_dir: Path,
        paths: Iterable[tuple[str, Path, str]],
    ) -> list[PipelineArtifact]:
        output_dir.mkdir(parents=True, exist_ok=True)
        artifacts: list[PipelineArtifact] = []
        for label, path, mime_type in paths:
            if not path.exists():
                continue
            target = ensure_unique_path(output_dir, path.name)
            if path.resolve() != target.resolve():
                shutil.copy2(path, target)
            artifacts.append(PipelineArtifact(label=label, path=target, mime_type=mime_type))
        return artifacts

    def _build_summary(
        self,
        result: PipelineResult,
        report_path: Path,
        run_dir: Path,
        comment_analysis: dict[str, object] | None = None,
    ) -> dict[str, object]:
        classify_report = read_json(report_path)
        merge_report = read_json(run_dir / "step3_merge" / "ket_qua_tong_hop.json")
        return {
            "run_dir": str(run_dir),
            "runtime": self.runtime,
            "step_summary": {
                "step1": "ok",
                "step2": "ok",
                "step3": "ok",
            },
            "classification": classify_report.get("summary", {}),
            "merge": merge_report.get("summary", {}),
            "comment_analysis": comment_analysis or {},
            "artifacts": [
                {"label": item.label, "path": str(item.path)}
                for item in result.artifacts
            ],
        }

    def _build_user_response(self, user_prompt: str, result: PipelineResult, response_mode: str) -> str:
        if response_mode == INTENT_METRICS:
            return self.format_metrics_message(result.summary)
        if response_mode == INTENT_ANALYSIS:
            comment_analysis = (
                result.summary.get("comment_analysis", {})
                if isinstance(result.summary.get("comment_analysis"), dict)
                else {}
            )
            return self.format_comment_analysis_message(comment_analysis)
        return self._summarize_with_llm(user_prompt, result)

    def _summarize_with_llm(self, user_prompt: str, result: PipelineResult) -> str:
        payload = {
            "user_prompt": user_prompt,
            "summary": result.summary,
            "artifacts": [
                {"label": item.label, "filename": item.path.name}
                for item in result.artifacts
            ],
            "step_logs": [
                {
                    "name": step.name,
                    "ok": step.ok,
                    "seconds": round(step.seconds, 2),
                    "log_tail": step.short_log(900),
                }
                for step in result.steps
            ],
        }
        messages = [
            {
                "role": "system",
                "content": str(
                    AGENT_CONFIG.get(
                        "summary_system_prompt",
                        (
                            "Ban la AI agent dieu phoi pipeline DOCX. "
                            "Hay tra loi bang tieng Viet, ngan gon, neu ro cac file output va so lieu quan trong. "
                            "Neu nguoi dung chua yeu cau phan tich gop y, chi thong bao da tong hop thanh cong; "
                            "khong dien giai chi tiet comment. "
                            "Khong bia them ket qua ngoai JSON/log duoc cung cap."
                        ),
                    )
                ),
            },
            {
                "role": "user",
                "content": (
                    "Hay tong hop ket qua pipeline sau cho nguoi dung.\n"
                    + json.dumps(payload, ensure_ascii=False, indent=2)
                ),
            },
        ]
        return self.llm.complete(messages)


def create_agent(runtime: str | None = None) -> DocumentAgent:
    return DocumentAgent(runtime=runtime)
