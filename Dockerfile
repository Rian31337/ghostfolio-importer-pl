FROM python:3.12-slim
ENV PYTHONUNBUFFERED=1
RUN apt-get update \
 && apt-get install -y --no-install-recommends poppler-utils tzdata \
 && rm -rf /var/lib/apt/lists/*
RUN pip install --no-cache-dir openpyxl requests
COPY app.py xtb.py /app/
WORKDIR /app
USER nobody
EXPOSE 8080
HEALTHCHECK --interval=30s --timeout=3s CMD python3 -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8080/healthz')"
ENTRYPOINT ["python3", "/app/app.py"]
