# Cognit OrderFlow — by Cognit AI

Multi-tenant B2B ordering SaaS that turns WhatsApp-driven order collection into clean, 4-column Excel exports (`Date`, `Client Name`, `Product Name`, `Quantity`) + an automatic Pick List.

Pre-loaded with **Sunetra Exim** (31 CP frozen food products) as the pilot workspace.

## Run Locally (Windows)

```powershell
cd C:\Users\Admin\.gemini\antigravity\scratch\cognit-orderflow
.\.venv\Scripts\python.exe app.py
```

Open `http://localhost:5000` in your browser.

### Pre-seeded Pilot Login (Sunetra Exim)
- **Email:** `admin@sunetraexim.com`
- **Password:** `sunetra123`
- **Sample Client Portal:** `http://localhost:5000/o/sunetra-exim/marina-demo`

## Deploy Online (Render / Railway / PythonAnywhere)

1. Push this folder to a GitHub repository.
2. Set environment variables:
   - `SECRET_KEY` — a long random string
   - `DATABASE_PATH` — path on a persistent disk/volume (e.g., `/data/orderflow.db`)
3. Start command: `gunicorn app:app --bind 0.0.0.0:$PORT`
