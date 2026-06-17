# DOCX Review Chat

Streamlit webchat dieu phoi 4 skill DOCX co san:

1. Chay `1_*.py` de tao `file_goc_output.docx`.
2. Chay `2_*.py` de tao `ket_qua_phan_loai.json`.
3. Chay song song hai file `3_*.py` trong workspace tach rieng.

## Chay local

```powershell
pip install -r requirements.txt
$env:AGENT_RUNTIME="local"
streamlit run app.py
```

Local runtime khong goi LLM API, dung summary gia lap de test luong upload va pipeline.

## Bien moi truong cho cloud/Linux

Agent container doc API key tu bien moi truong, khong nhap key trong UI:

```bash
export AI_PLATFORM_API_KEY="your-key"
export AGENT_RUNTIME="container"
export AI_PLATFORM_BASE_URL="https://maas-llm-aiplatform-hcm.api.vngcloud.vn/v1"
export AI_PLATFORM_MODEL="qwen/qwen3-5-27b"
```

Trong cloud/container platform, khai bao cac bien tren o phan environment variables/secrets.
UI mac dinh khong hien API key va khong cho doi runtime. Khi dev can dropdown runtime, dat `ALLOW_RUNTIME_SWITCH=1`.

## Chay container/cloud tren Linux

```bash
docker build -t docx-review-chat .
docker run -p 8501:8080 --env PORT=8080 --env AI_PLATFORM_API_KEY --env AGENT_RUNTIME=container docx-review-chat
```

Runtime container goi Qwen OpenAI-compatible API:

- `AI_PLATFORM_API_KEY`: API key bat buoc.
- `AI_PLATFORM_BASE_URL`: mac dinh `https://maas-llm-aiplatform-hcm.api.vngcloud.vn/v1`.
- `AI_PLATFORM_MODEL`: mac dinh `qwen/qwen3-5-27b`.
- `PORT`: port container lang nghe. Mac dinh `8080` de phu hop VNG AI Agent/runtime; neu platform tu inject `PORT` thi khong can set.
- `STREAMLIT_BASE_URL_PATH`: tuy chon, dung khi platform mount app duoi mot path con.

Co the dung Docker Compose:

```bash
cp .env.example .env
docker compose up --build
```

Khi chay bang Docker Compose, app mo o `http://localhost:8501` va container nghe port `8080`.

## CLI test

```powershell
python agent_local.py --input-dir . --prompt "Kiem tra file va tong hop"
python agent_container.py --input-dir . --prompt "Kiem tra file va tong hop"
```

## Phan tich comment/gop y rieng

Sau khi co file Word da tong hop, co the xuat CSV gop y:

```powershell
.\.venv\Scripts\python.exe 4_phan_tich_gop_y.py "file tong hop.docx" "file_tong_hop_chinh_sua.docx" --output phan_tich_gop_y.csv
```

Trong webchat, buoc nay duoc agent tu dong chay sau khi hai file `3_*.py` hoan thanh.

## 3 nhom yeu cau chatbot hieu

1. Tong hop file hop dong:
   - Vi du: `Tong hop thong tin tu cac file hop dong`
   - Agent chay pipeline `1_*.py` -> `2_*.py` -> hai file `3_*.py`.

2. Hien thi ket qua tong hop:
   - Vi du: `Hien thi ket qua tong hop, bao nhieu sua doi va bao nhieu nguoi gop y`
   - Agent tra ve so vi tri sua doi, so conflict, so comment, so nguoi gop y va so comment cua moi nguoi.

3. Phan tich noi dung gop y:
   - Vi du: `Phan tich noi dung gop y cua moi nguoi va xuat CSV`
   - Agent doc paragraph context trong Word, so sanh voi comment, hien thi giai thich tren chat va xuat `phan_tich_gop_y.csv`.
