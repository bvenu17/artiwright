# The web app, built once.
FROM node:24-slim AS web
WORKDIR /web
COPY frontend/package.json frontend/package-lock.json ./
RUN npm ci
COPY frontend/ ./
RUN npm run build

# The API and agents. Artiwright brings its own Node.js runtime through pip.
FROM python:3.12-slim
COPY --from=ghcr.io/astral-sh/uv:0.8.13 /uv /usr/local/bin/uv
WORKDIR /code
COPY pyproject.toml README.md ./
COPY app/ app/
COPY data/ data/
RUN uv sync --no-dev && useradd --uid 1000 --create-home appuser && chown -R appuser /code
COPY --from=web /web/dist frontend/dist
USER appuser
ENV ARTIWRIGHT_ROOT=/code/.sessions
EXPOSE 8080
CMD ["uv", "run", "--no-sync", "uvicorn", "app.fast_api_app:app", "--host", "0.0.0.0", "--port", "8080"]
