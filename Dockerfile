FROM python:3.11-slim

WORKDIR /app
COPY . /app

RUN pip install --no-cache-dir openpyxl && \
    mkdir -p /app/data && \
    if [ ! -f /app/data/users.json ] && [ -f /app/users.default.json ]; then cp /app/users.default.json /app/data/users.json; fi

ENV HDDT_SECURE_COOKIE=1
ENV HDDT_TRUST_PROXY=1
ENV HDDT_MAX_MB=50
ENV HDDT_KEEP_HOURS=1
ENV HDDT_SESSION_MIN=60
ENV PORT=8765

EXPOSE 8765
CMD ["sh", "-c", "python3 web_main.py --host 0.0.0.0 --port ${PORT:-8765} --no-browser"]
