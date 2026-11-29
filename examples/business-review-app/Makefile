.PHONY: install dev demo backend frontend playground build serve test data docker

install:  ## Python packages (uv) and the web app's packages (npm)
	uv sync
	npm --prefix frontend ci

dev:  ## The API on :8000 and the web app on http://localhost:5173, with your model from .env
	@trap 'kill 0' EXIT; $(MAKE) backend & $(MAKE) frontend & wait

demo:  ## The same, with the scripted model: no API key needed
	@trap 'kill 0' EXIT; MODEL_NAME=demo $(MAKE) backend & $(MAKE) frontend & wait

backend:
	uv run uvicorn app.fast_api_app:app --host 127.0.0.1 --port 8000 --reload --reload-dir app

frontend:
	npm --prefix frontend run dev

playground:  ## The agents in ADK's own developer UI (no web app build needed)
	uv run adk web --port 8501 .

build:  ## Build the web app into frontend/dist, which the API then serves at /
	npm --prefix frontend run build

serve: build  ## Everything on one port: http://localhost:8000
	uv run uvicorn app.fast_api_app:app --host 127.0.0.1 --port 8000

test:  ## The whole app with the scripted model, then the web app's tests
	uv run pytest -q
	npm --prefix frontend test

data:  ## Regenerate the sample data in data/
	uv run python scripts/generate_data.py

docker:  ## The app in a container on http://localhost:8080
	docker build -t business-review-app . && docker run --rm -p 8080:8080 --env-file .env business-review-app
