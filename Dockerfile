FROM mcr.microsoft.com/playwright/python:v1.49.1-noble
ENV TZ=Asia/Seoul PYTHONUNBUFFERED=1
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
RUN mkdir -p data debug
CMD ["python", "scheduler.py"]
