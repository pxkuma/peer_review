FROM python:3.11-slim

WORKDIR /app

# System deps (lxml needs libxml2)
RUN apt-get update && apt-get install -y --no-install-recommends \
        libxml2 libxslt1.1 \
    && rm -rf /var/lib/apt/lists/*

# Install all Python deps at image-build time so the bind mount
# doesn't shadow them (they live in site-packages, not /app)
RUN pip install --no-cache-dir \
        "fastapi>=0.110" \
        "uvicorn[standard]>=0.29" \
        "python-multipart>=0.0.9" \
        "python-docx>=0.8.11" \
        "lxml>=4.9.0" \
        "openai>=1.0.0" \
        "pydantic>=2.0.0" \
        "pyyaml>=6.0"

EXPOSE 8000

# --reload watches /app for code changes via the bind mount
CMD ["uvicorn", "server:app", "--host", "0.0.0.0", "--port", "8000", "--reload"]
