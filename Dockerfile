FROM python:3.12-slim
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 DATASHEET_DATA=/app/workspace
WORKDIR /app
RUN apt-get update && apt-get install -y --no-install-recommends libreoffice-calc fonts-liberation fonts-dejavu-core && rm -rf /var/lib/apt/lists/*
COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt
RUN useradd --create-home --uid 10001 appuser && mkdir -p /app/workspace && chown -R appuser:appuser /app
COPY --chown=appuser:appuser server.py engine.py automap.py storage.py ./
COPY --chown=appuser:appuser static ./static
USER appuser
EXPOSE 10000
CMD ["sh","-c","exec uvicorn server:app --host 0.0.0.0 --port ${PORT:-10000} --workers 1"]
