# 画面とサーバーだけの入れ物。エージェントもスキルも Anthropic の側にあるので、ここには入らない
FROM python:3.12-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY server.py sample.zip ./
COPY static ./static
USER nobody
ENV PORT=8000 PYTHONUNBUFFERED=1
CMD ["python3", "server.py"]
