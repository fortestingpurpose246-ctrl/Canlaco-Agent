from __future__ import annotations

import argparse
from pathlib import Path

from agent import DocumentAgent, UploadedDocument


def main() -> int:
    parser = argparse.ArgumentParser(description="Run the DOCX agent with Qwen on AI Platform.")
    parser.add_argument("--input-dir", required=True, help="Folder containing DOCX files.")
    parser.add_argument("--prompt", default="Kiem tra file va tong hop.")
    args = parser.parse_args()

    input_dir = Path(args.input_dir).resolve()
    uploads = [
        UploadedDocument(path.name, path.read_bytes())
        for path in sorted(input_dir.glob("*.docx"))
    ]
    agent = DocumentAgent(runtime="container")
    result = agent.run_pipeline(uploaded_files=uploads, user_prompt=args.prompt, on_event=print)
    print(result.assistant_message)
    for artifact in result.artifacts:
        print(f"{artifact.label}: {artifact.path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

