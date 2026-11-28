FROM python:3.12-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    WEB_HOST=0.0.0.0 \
    WEB_PORT=5000

# LibreOffice renders the faithful DOCX -> PDF preview.
RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      libreoffice-writer fonts-liberation fonts-dejavu \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
RUN mkdir -p workspace

EXPOSE 5000
CMD ["python", "app.py"]
