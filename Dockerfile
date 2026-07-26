FROM python:3.12-slim

WORKDIR /app
COPY pyproject.toml README.md ./
COPY src ./src
RUN pip install --no-cache-dir .
COPY R ./R

EXPOSE 8000
CMD ["uvicorn", "sensory_rag.api:app", "--host", "0.0.0.0", "--port", "8000"]
