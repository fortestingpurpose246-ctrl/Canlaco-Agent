from __future__ import annotations

import json
import os
from pathlib import Path

import streamlit as st

from agent import (
    INTENT_AGGREGATE,
    INTENT_ANALYSIS,
    INTENT_CHAT,
    INTENT_METRICS,
    AgentError,
    UploadedDocument,
    classify_user_request,
    create_agent,
)


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_APP_CONFIG = {
    "page_title": "promptthu",
    "app_title": "Can la co",
    "layout": "wide",
    "max_history": 20,
    "upload_header": "Upload tai lieu",
    "upload_label": "Hay upload file docx",
    "runtime_caption_prefix": "Runtime",
    "ready_caption_suffix": "file DOCX san sang",
    "run_button_label": "Tong hop file",
    "chat_placeholder": "Tuc tung yeu cau em lam gi nao?",
    "default_message": {
        "role": "assistant",
        "content": (
            "Chào tục tưng. Hãy upload các hợp đồng vào sidebar bên trái nhé. "
            "Em có thể tổng hợp file và hiển thị kết quả tổng hợp, "
            "hoặc phân tích nội dung góp ý và xuất kết quả ra file CSV."
        ),
    },
}
IMAGE_EXTENSIONS = (".png", ".jpg", ".jpeg", ".webp", ".gif", ".ico")


def load_app_config() -> dict[str, object]:
    config_path = BASE_DIR / "app.json"
    if not config_path.exists():
        return dict(DEFAULT_APP_CONFIG)

    try:
        loaded = json.loads(config_path.read_text(encoding="utf-8"))
    except Exception:
        loaded = {}

    config = {**DEFAULT_APP_CONFIG, **loaded}
    if not isinstance(config.get("default_message"), dict):
        config["default_message"] = DEFAULT_APP_CONFIG["default_message"]
    return config


APP_CONFIG = load_app_config()


def resolve_image_asset(stem: str) -> str | None:
    for extension in IMAGE_EXTENSIONS:
        path = BASE_DIR / f"{stem}{extension}"
        if path.exists():
            return str(path)
    return None


AGENT_AVATAR = resolve_image_asset("agent_ava")
USER_AVATAR = resolve_image_asset("user_ava")
FAVICON = resolve_image_asset("favicon")


def chat_avatar(role: str) -> str | None:
    if role == "assistant":
        return AGENT_AVATAR
    if role == "user":
        return USER_AVATAR
    return None


st.set_page_config(
    page_title=str(APP_CONFIG["page_title"]),
    page_icon=FAVICON,
    layout=str(APP_CONFIG["layout"]),
)


def init_state() -> None:
    default_message = dict(APP_CONFIG["default_message"])
    st.session_state.setdefault("messages", [default_message])
    st.session_state.setdefault("artifacts", [])
    st.session_state.setdefault("last_summary", None)


def uploaded_documents(files) -> list[UploadedDocument]:
    return [
        UploadedDocument(filename=file.name, content=file.getvalue())
        for file in files or []
        if file.name.lower().endswith(".docx")
    ]


def render_messages() -> None:
    for message in st.session_state.messages:
        with st.chat_message(message["role"], avatar=chat_avatar(message["role"])):
            st.markdown(message["content"])


def render_artifacts() -> None:
    artifacts = st.session_state.get("artifacts") or []
    if not artifacts:
        return
    st.subheader("File ket qua")
    cols = st.columns(min(3, len(artifacts)))
    for idx, artifact in enumerate(artifacts):
        path = Path(artifact["path"])
        if not path.exists():
            continue
        with cols[idx % len(cols)]:
            st.download_button(
                label=artifact["label"],
                data=path.read_bytes(),
                file_name=path.name,
                mime=artifact["mime_type"],
                use_container_width=True,
            )


def runtime_value() -> str:
    env_runtime = os.getenv("AGENT_RUNTIME", "auto").lower()
    return env_runtime if env_runtime in {"auto", "local", "container"} else "auto"


def selected_agent(runtime: str):
    return create_agent(runtime=None if runtime == "auto" else runtime)


def save_result(result) -> None:
    st.session_state.artifacts = [
        {"label": item.label, "path": str(item.path), "mime_type": item.mime_type}
        for item in result.artifacts
    ]
    st.session_state.last_summary = result.summary
    st.session_state.messages.append(
        {"role": "assistant", "content": result.assistant_message}
    )


def run_pipeline(
    prompt: str,
    files: list[UploadedDocument],
    runtime: str,
    *,
    response_mode: str,
    explain_comments: bool,
) -> None:
    agent = selected_agent(runtime)
    logs: list[str] = []
    status = st.status("Dang xu ly...", expanded=True)
    log_box = st.empty()

    def on_event(message: str) -> None:
        logs.append(message)
        log_box.code("\n".join(logs), language="text")

    try:
        result = agent.run_pipeline(
            uploaded_files=files,
            user_prompt=prompt,
            response_mode=response_mode,
            explain_comments=explain_comments,
            on_event=on_event,
        )
    except AgentError as exc:
        status.update(label="Xử lý thất bại", state="error", expanded=True)
        raise exc

    status.update(label="Đã xử lý xong", state="complete", expanded=False)
    save_result(result)


def show_metrics(prompt: str, files: list[UploadedDocument], runtime: str) -> None:
    agent = selected_agent(runtime)
    if st.session_state.last_summary:
        message = agent.format_metrics_message(st.session_state.last_summary)
        st.session_state.messages.append({"role": "assistant", "content": message})
        return

    if len(files) >= 2:
        run_pipeline(
            prompt,
            files,
            runtime,
            response_mode=INTENT_METRICS,
            explain_comments=False,
        )
        return

    st.session_state.messages.append(
        {
            "role": "assistant",
            "content": "Chưa có kết quả tổng hợp. Hãy upload ít nhất 2 file DOCX và yêu cầu mình tổng hợp trước.",
        }
    )


def analyze_comments(prompt: str, files: list[UploadedDocument], runtime: str) -> None:
    agent = selected_agent(runtime)
    if st.session_state.last_summary and st.session_state.artifacts:
        status = st.status("Dang phan tich noi dung gop y va tao CSV...", expanded=True)
        try:
            message, new_artifacts, comment_analysis = agent.analyze_existing_outputs(
                artifacts=st.session_state.artifacts,
                previous_summary=st.session_state.last_summary,
            )
        except AgentError as exc:
            status.update(label="Phân tích thất bại", state="error", expanded=True)
            raise exc

        status.update(label="Đã phân tích xong", state="complete", expanded=False)
        existing_paths = {item["path"] for item in st.session_state.artifacts}
        st.session_state.artifacts.extend(
            item for item in new_artifacts if item["path"] not in existing_paths
        )
        st.session_state.last_summary["comment_analysis"] = comment_analysis
        st.session_state.messages.append({"role": "assistant", "content": message})
        return

    if len(files) >= 2:
        run_pipeline(
            prompt,
            files,
            runtime,
            response_mode=INTENT_ANALYSIS,
            explain_comments=True,
        )
        return

    st.session_state.messages.append(
        {
            "role": "assistant",
            "content": "Chưa có file tổng hợp để phân tích. Hãy upload ít nhất 2 file DOCX trước.",
        }
    )


def answer_chat(prompt: str, runtime: str) -> None:
    agent = selected_agent(runtime)
    try:
        answer = agent.chat(prompt)
    except AgentError as exc:
        answer = f"Khong the goi agent: {exc}"
    st.session_state.messages.append({"role": "assistant", "content": answer})


def handle_prompt(prompt: str, files: list[UploadedDocument], runtime: str) -> None:
    intent = classify_user_request(prompt)
    if intent == INTENT_AGGREGATE:
        run_pipeline(
            prompt,
            files,
            runtime,
            response_mode=INTENT_AGGREGATE,
            explain_comments=False,
        )
    elif intent == INTENT_METRICS:
        show_metrics(prompt, files, runtime)
    elif intent == INTENT_ANALYSIS:
        analyze_comments(prompt, files, runtime)
    elif intent == INTENT_CHAT:
        answer_chat(prompt, runtime)


init_state()

with st.sidebar:
    st.header(str(APP_CONFIG["upload_header"]))
    uploads = st.file_uploader(
        str(APP_CONFIG["upload_label"]),
        type=["docx"],
        accept_multiple_files=True,
    )

    runtime_options = ["auto", "local", "container"]
    env_runtime = runtime_value()
    allow_runtime_switch = os.getenv("ALLOW_RUNTIME_SWITCH", "").lower() in {"1", "true", "yes"}
    if allow_runtime_switch:
        runtime = st.selectbox(
            "Runtime",
            options=runtime_options,
            index=runtime_options.index(env_runtime),
        )
    else:
        runtime = env_runtime
        st.caption(f"{APP_CONFIG['runtime_caption_prefix']}: {runtime}")

    files = uploaded_documents(uploads)
    st.caption(f"{len(files)} {APP_CONFIG['ready_caption_suffix']}")
    run_now = st.button(
        str(APP_CONFIG["run_button_label"]),
        disabled=len(files) < 2,
        use_container_width=True,
    )

st.title(str(APP_CONFIG["app_title"]))
render_messages()

if run_now:
    prompt = "Tổng hợp thông tin từ các file hợp đồng đã upload."
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("assistant", avatar=AGENT_AVATAR):
        try:
            handle_prompt(prompt, files, runtime)
        except AgentError as exc:
            st.error(str(exc))
            st.session_state.messages.append({"role": "assistant", "content": f"Xu ly that bai:\n\n{exc}"})
    st.rerun()

prompt = st.chat_input(str(APP_CONFIG["chat_placeholder"]))
if prompt:
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user", avatar=USER_AVATAR):
        st.markdown(prompt)
    with st.chat_message("assistant", avatar=AGENT_AVATAR):
        try:
            handle_prompt(prompt, files, runtime)
            st.markdown(st.session_state.messages[-1]["content"])
        except AgentError as exc:
            st.error(str(exc))
            st.session_state.messages.append({"role": "assistant", "content": f"Xu ly that bai:\n\n{exc}"})
    st.rerun()

render_artifacts()
