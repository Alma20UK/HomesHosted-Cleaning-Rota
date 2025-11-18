# Cleaning Rota Generator

Small Express app that lets the Homes Hosted team download a colour‑coded cleaning calendar for the next 30 days. It fetches live reservation data from the Smoobu API, arranges each property’s checkout window, and produces an Excel workbook that cleaners can follow.
Software created for the Homes Hosted property management team to turn the channel manager’s (Smoobu) reservation data into monthly cleaning rotas.

## How it works
- `src/rota.js` calls `https://login.smoobu.com/api/reservations`, filters the apartments you manage, and places their departure windows into a matrix of dates versus properties.
- `ExcelJS` formats the workbook with frozen headers, colour bands per property, and weekend shading, then streams the XLSX buffer back to the client.
- `src/server.js` serves the static UI in `public/`, protects every request with HTTP basic auth, and exposes `POST /generate` to trigger a download.

## Local development
1. Install dependencies: `npm install`
2. Copy `env.sample` to `.env` and fill in your secrets:
   - `SMOOBU_API_KEY` – API key from the Smoobu dashboard
   - `BASIC_USER` / `BASIC_PASS` – credentials required to access the UI
   - `PORT` – optional, defaults to `8080`
3. Start the server: `npm start`
4. Visit `http://localhost:8080`, enter the basic-auth credentials when prompted, pick a month, and download the generated rota.

## Deployment notes
- Never commit `.env` or any real keys. This repo ignores `.env*`, but double-check before pushing.
- If you deploy to Cloud Run or another managed platform, inject the environment variables through the platform’s secret manager or config rather than baking them into the image.
- Rotate the Smoobu API key periodically and keep the basic-auth password strong; all routes are protected by that gatekeeper.

## Repository housekeeping
- Generated Excel files and the `rotas/` directory stay untracked to avoid leaking guest data.
- `env.sample` documents every required secret—update it whenever the server needs new configuration.
- Use `npm audit` occasionally to keep dependencies (`axios`, `dayjs`, `exceljs`, `express`) patched.
