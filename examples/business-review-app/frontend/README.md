# Brightline assistant: web app

The chat UI for the business review sample. It follows the frontend of Google's
[adk-recipes](https://github.com/google/adk-recipes) `deep-search` recipe: React 19, TypeScript and Vite,
Tailwind CSS v4 (`@tailwindcss/vite`), shadcn/ui-style components (Radix primitives,
class-variance-authority, clsx, tailwind-merge) written into `src/components/ui/`, `lucide-react` icons,
and `react-markdown` with `remark-gfm` for replies. Versions are pinned exactly in `package.json`.

## Run it

Node 24 and the backend (`app/fast_api_app.py`) are needed. From `examples/business-review-app`:

```sh
MODEL_NAME=demo uv run uvicorn app.fast_api_app:app --port 8000   # scripted model, no API key

cd frontend
npm install
npm run dev        # http://localhost:5173, proxied to the backend on :8000
```

If the backend is on another port: `BACKEND_URL=http://127.0.0.1:8010 npm run dev`.

`npm run build` writes `dist/`; restart the backend and it serves the app at `/`.
`npm test` runs the unit tests (vitest) for the logic in `src/lib/`.

## How it talks to the backend

Only ADK's standard API and two small routes the backend adds; in development Vite proxies `/apps`,
`/run_sse` and `/api` to the backend without rewriting paths, and in production it's all one origin.

| Request | Used for |
| --- | --- |
| `POST/GET/DELETE /apps/app/users/{user}/sessions[/{id}]` | Chats: create, list, restore, delete |
| `POST /run_sse` | Send a message; the agents' events stream back as Server-Sent Events |
| `GET /api/data`, `/api/data/{name}` | The datasets the agents read (the Data panel) |
| `GET /api/files/{user}/{session}/{file}[/pages]` | Download a deck or workbook; its pages as images |

The user id is generated once per browser and kept in localStorage, with chat titles (the first
message) and the open chat. `/run_sse` is read with `fetch` and a `ReadableStream`, so Stop can abort it.

Every event goes through one pure reducer, `src/lib/events.ts`, whether it streams in live or comes
back from a saved session after a reload. It turns events into turns: the message, the activity
timeline (hand-offs, tool calls with plain-language labels, consecutive identical calls grouped as "×3",
timing, details, steps that needed a fix), the brief, the replies, and the files from `artifactDelta`.
Its tests replay events captured from the backend running the demo model (`src/lib/fixtures/`).

## Layout

```
src/
  main.tsx, App.tsx          entry; layout (sidebar, header, chat, Data panel)
  index.css                  Tailwind, theme tokens (light and dark), Markdown styles
  hooks/                     useChat (sessions, send, stop, retry, restore), useTheme, useNow, useMediaQuery
  lib/
    api.ts                   typed client, SSE parsing, page-image cache
    events.ts                the reducer from ADK events to turns (+ events.test.ts)
    labels.ts                names for agents, tools and file kinds
    format.ts, csv.ts        clocks, relative times, number cells, CSV parsing
    markdown.ts              rehype plugin: right-aligned numeric table columns
    storage.ts, types.ts, utils.ts
  components/
    Sidebar, ChatView, MessageBubble, Markdown, ActivityTimeline, FileCard, PreviewDialog,
    DataSheet, Composer, WelcomeScreen, ThemeToggle, Logo
    ui/                      button, dialog, sheet, alert-dialog, tooltip, badge, skeleton, alert
```
