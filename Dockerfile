FROM python:3.13-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
ENV PYTHONUNBUFFERED=1
CMD ["gunicorn", "--workers", "1", "--threads", "4", "--timeout", "3600", "--bind", "0.0.0.0:10000", "app:app"]
