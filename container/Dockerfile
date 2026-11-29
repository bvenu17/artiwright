# Artiwright images, built from the release's npm tarball and Python wheel. The release workflow
# smoke-tests them and pushes them to GitHub's registry as ghcr.io/<owner>/artiwright-mcp and
# ghcr.io/<owner>/artiwright-python. To build them locally:
#
#   pnpm build && pnpm engine:wasm && pnpm pack:local && pnpm python:vendor
#   (cd python && uv build --wheel)
#   docker build -f container/Dockerfile --target mcp    -t artiwright-mcp:dev .
#   docker build -f container/Dockerfile --target python -t artiwright-python:dev .
#
# mcp:    the MCP server over HTTP on :8765 (sessions in the /data volume), for agent servers.
# python: Python 3.12 + the artiwright package, pre-installed, for ADK or LangGraph code
#         executors and agents that start the server over stdio.

FROM node:26-bookworm-slim AS mcp
LABEL org.opencontainers.image.source="https://github.com/bvenu17/artiwright" \
      org.opencontainers.image.licenses="Apache-2.0" \
      org.opencontainers.image.description="The Artiwright MCP server over HTTP on port 8765, sessions in /data"
ENV NODE_ENV=production \
    ARTIWRIGHT_ROOT=/data/sessions
WORKDIR /opt/artiwright
COPY out/pack/artiwright-*.tgz /tmp/
RUN npm init -y >/dev/null \
 && npm install /tmp/artiwright-*.tgz --omit=dev --no-audit --no-fund \
 && rm /tmp/artiwright-*.tgz \
 && useradd --create-home --uid 10001 artiwright \
 && mkdir -p /data/sessions && chown artiwright /data/sessions
ENV PATH=/opt/artiwright/node_modules/.bin:$PATH
USER artiwright
VOLUME /data
EXPOSE 8765
# Set ARTIWRIGHT_MCP_TOKEN: the server refuses to listen on 0.0.0.0 without one. Agent code runs
# in Artiwright's sandbox inside the container; for untrusted input, also run it without a network,
# read-only, with all capabilities dropped (see SECURITY.md).
ENTRYPOINT ["artiwright"]
CMD ["mcp", "--http", "--host", "0.0.0.0", "--port", "8765", "--root", "/data/sessions"]

FROM python:3.12-slim-bookworm AS python
LABEL org.opencontainers.image.source="https://github.com/bvenu17/artiwright" \
      org.opencontainers.image.licenses="Apache-2.0" \
      org.opencontainers.image.description="Python 3.12 with artiwright[adk,langgraph] installed, for ADK and LangGraph agents"
ENV ARTIWRIGHT_HOME=/opt/artiwright-cache \
    PIP_NO_CACHE_DIR=1
COPY python/dist/artiwright-*.whl /tmp/
# The wheel brings Node (nodejs-wheel-binaries); artiwright-setup installs the JavaScript side now,
# so the image works without network access later.
RUN pip install "$(ls /tmp/artiwright-*.whl | sort -V | tail -n 1)[adk,langgraph]" \
 && artiwright-setup \
 && rm /tmp/artiwright-*.whl \
 && useradd --create-home --uid 10001 artiwright \
 && chmod -R a+rX /opt/artiwright-cache
USER artiwright
WORKDIR /home/artiwright
CMD ["python", "-c", "import artiwright; print('artiwright', artiwright.__version__, artiwright.cli_path())"]
