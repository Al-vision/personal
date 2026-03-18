# Project Open Points Dashboard
### Live Excel sync via Node.js proxy — March 2026

---

## Why a proxy server?

Browsers block direct requests to SharePoint/OneDrive (CORS policy).
The Node.js proxy fetches your Excel file **server-side** where CORS doesn't apply,
parses it, and serves clean JSON to your dashboard.

---

## Folder Structure

```
open-points/
├── server/
│   ├── server.js          ← Node.js proxy server
│   ├── package.json
│   ├── .env.example       ← copy this to .env
│   └── .env               ← your config (create this)
└── public/
    └── index.html         ← the dashboard (served by the proxy)
```

---

## Setup — Step by Step

### 1. Install Node.js
Download from https://nodejs.org (LTS version recommended, v18+)

### 2. Install dependencies
Open a terminal/command prompt inside the `server/` folder:
```bash
cd server
npm install
```

### 3. Configure your Excel URL
Copy the example config file:
```bash
# Windows
copy .env.example .env

# Mac / Linux
cp .env.example .env
```

Open `.env` in any text editor and set your SharePoint share link:
```
EXCEL_URL=https://company.sharepoint.com/:x:/s/YourSite/YourFile?e=XXXXXX
PORT=3000
ALLOWED_ORIGIN=*
CACHE_SECONDS=300
```

**How to get your SharePoint share link:**
1. Open your Excel file in SharePoint or OneDrive
2. Click **Share** (top right)
3. Set permission to **"Anyone with the link can view"**
4. Click **Copy Link**
5. Paste it as the `EXCEL_URL` value in `.env`

### 4. Start the proxy server
```bash
npm start
```

You should see:
```
╔══════════════════════════════════════════════╗
║   Open Points Proxy Server                   ║
║   Running on  http://localhost:3000          ║
╚══════════════════════════════════════════════╝
```

### 5. Open the dashboard
Open your browser and go to:
```
http://localhost:3000
```

The dashboard loads automatically. If it asks for the proxy URL, enter:
- **Proxy URL:** `http://localhost:3000`
- **Excel URL:** *(leave blank if already set in .env, or paste it again)*

---

## Your Excel columns

Make sure **Row 1** in your Excel file has exactly these headers
(column order doesn't matter, spelling must match):

| Column Header       | Notes                              |
|---------------------|------------------------------------|
| Sr. No              | Row number                         |
| Project Name        | Module name (Export, Transport…)   |
| Stakeholder HoD     | Stakeholder name                   |
| Discussion Points   | The open point title               |
| Responsibility      | Assigned person                    |
| Approval            | Approval level (L3 etc.)           |
| QA                  | QA reviewer                        |
| Gap / Action Point  | Description of the action needed   |
| Target Date         | Due date                           |
| Status              | Green / Yellow / Red / Not Required|
| Review              | Review date if done                |
| Remarks             | Any notes                          |
| Priority            | Critical / High / Medium / Low     |

---

## Running on a shared server (so the whole team can access it)

If you want **everyone in your team** to see the live dashboard:

1. Deploy the `server/` folder to any server (e.g. a Windows/Linux PC on your network, or a cloud VM)
2. Run `npm start` on that machine
3. Share the URL — e.g. `http://192.168.1.50:3000` — with your team
4. Everyone opens that URL in their browser

For internet access, deploy to:
- **Railway** (free tier): https://railway.app
- **Render** (free tier): https://render.com
- **Any VPS / cloud server**

---

## API Endpoints

| Endpoint              | Description                              |
|-----------------------|------------------------------------------|
| `GET /`               | Opens the dashboard                      |
| `GET /api/data`       | Returns all rows as JSON (uses cache)    |
| `GET /api/data?refresh=1` | Force-fetches fresh data from Excel  |
| `GET /api/data?url=…` | Override Excel URL per-request           |
| `GET /health`         | Server status + cache info               |

---

## Troubleshooting

| Error | Fix |
|-------|-----|
| `Failed to fetch` / `ERR_CONNECTION_REFUSED` | Proxy server is not running — do `npm start` |
| `Received HTML page` | Share link requires login — set to "Anyone with link can view" |
| `No data rows found` | Check column headers in Excel match the table above |
| `HTTP 403` | SharePoint permission denied — re-generate the share link |
| Data not updating | Click **Sync Excel** button or wait 5 min for auto-refresh |

---

## Auto-refresh

The dashboard auto-refreshes data every **5 minutes** while the browser tab is open.
The server caches the Excel data for `CACHE_SECONDS` (default 300s = 5 min)
to avoid hammering SharePoint with repeated requests.
