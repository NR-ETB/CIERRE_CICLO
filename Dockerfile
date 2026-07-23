FROM python:3.12-slim

LABEL org.opencontainers.image.title="Segmentador ETB"
LABEL org.opencontainers.image.description="Segmentación local de órdenes y retenciones"

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1

WORKDIR /app

RUN groupadd --system --gid 10001 segmentador \
    && useradd --system --uid 10001 --gid segmentador --home-dir /app segmentador

COPY --chown=segmentador:segmentador app.py segmenter.py ./
COPY --chown=segmentador:segmentador static ./static

RUN mkdir -p /app/instance/jobs \
    && chown -R segmentador:segmentador /app/instance

USER segmentador

EXPOSE 5000
VOLUME ["/app/instance/jobs"]

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
  CMD ["python", "-c", "import urllib.request; urllib.request.urlopen('http://127.0.0.1:5000/health', timeout=3).read()"]

CMD ["python", "app.py", "--host", "0.0.0.0", "--port", "5000", "--no-browser"]
