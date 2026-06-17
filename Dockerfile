FROM python:3.11.15-slim

ENV PYTHONUNBUFFERED=1
ENV PYTHONIOENCODING=utf-8
ENV PYTHONDONTWRITEBYTECODE=1
ENV AGENT_RUNTIME=container
ENV STREAMLIT_SERVER_HEADLESS=true
ENV STREAMLIT_BROWSER_GATHER_USAGE_STATS=false
ENV PORT=8080

WORKDIR /app

COPY requirements.txt .
RUN pip install --default-timeout=180 --retries 10 --no-cache-dir -r requirements.txt

COPY . .

RUN mkdir -p runs && chmod 777 runs && chmod +x start.sh

EXPOSE 8080

CMD ["./start.sh"]
