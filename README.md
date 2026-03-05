# Excel Copilot Add-in

Excel Copilot is an Excel task pane add-in with an AI backend that can:
- analyze the current selection,
- answer prompts in chat,
- write content back into cells,
- create sheets/tables/reports through structured actions.

## Project Structure

```text
.
├── client/   # Office Add-in (task pane UI, Excel actions, webpack dev server)
└── server/   # Express + LangChain + Gemini analyze API
```

## Prerequisites

- Node.js 18+ (recommended: latest LTS)
- npm
- Microsoft Excel Desktop (Microsoft 365)

## Quick Start

1. Install dependencies:

```bash
cd client && npm install
cd ../server && npm install
```

2. Configure backend env in `server/.env`:

```env
GEMINI_API_KEY=your_gemini_api_key
PORT=5001
# Optional:
# GEMINI_MODEL=gemini-2.0-flash
```

3. Start backend:

```bash
cd server
npm run dev
```

4. Start add-in client (new terminal):

```bash
cd client
npm start
```

The client runs on `https://localhost:3000` and proxies `/analyze` to `http://localhost:5001` by default.

## Client Scripts (`client/package.json`)

- `npm start` - sideload and debug the Excel add-in
- `npm run stop` - stop debugging/sideload
- `npm run build` - production bundle
- `npm run build:dev` - dev bundle
- `npm run dev-server` - run webpack dev server only
- `npm run lint` / `npm run lint:fix` - linting
- `npm run validate` - validate add-in manifest

## Server API

- `POST /analyze`
- Request body:
  - `data`: 2D array from selected Excel range
  - `prompt`: user instruction
  - `systemPrompt` (optional): extra model instructions
- Response:
  - `analysis`: assistant text for chat
  - `actions`: structured worksheet actions (write lines, create sheet, write table, create report sheet)

## How It Works

1. Task pane reads selected Excel range.
2. Client sends range + prompt to `POST /analyze`.
3. Server prompts Gemini and sanitizes structured action output.
4. Client applies allowed actions in Excel (with edit guardrails).

## Configuration Notes

- To point the client to a different backend, set `AI_SERVER_URL` before starting the client:

```bash
AI_SERVER_URL=http://localhost:5001 npm start
```

- Default backend port is `5001` (`PORT` in `server/.env`).
- Manifest and dev server defaults are configured for `https://localhost:3000`.

## Troubleshooting

- `GEMINI_API_KEY is not configured`: add/update key in `server/.env`.
- `Server request failed... /analyze`: verify backend is running and reachable on the configured port.
- Model not found errors: set a valid `GEMINI_MODEL` in `server/.env`.
- Add-in not loading: trust local Office add-in dev certs and ensure Excel Desktop is used.

## Security

- Keep `server/.env` out of version control.
- Rotate API keys if they are ever exposed.
