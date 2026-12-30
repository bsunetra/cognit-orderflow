# Cognit OrderFlow — Technical Architecture & Reusable SaaS Playbook

**Prepared for:** Cognit AI  
**Pilot Deployment:** Sunetra Exim (`https://cognit-orderflow-8212.onrender.com`)  
**Repository:** https://github.com/bsunetra/cognit-orderflow  

---

## 1. Complete Technology Stack

| Layer | Technology | Role in Cognit OrderFlow | Why We Chose It |
|---|---|---|---|
| **Language** | **Python 3.12** | Core application runtime | Broad library support for Excel, PDF, OCR, and PostgreSQL |
| **Web Framework** | **Flask 3.x** | Multi-tenant routing, Jinja2 templates, sessions, file downloads | Lightweight, fast, zero boilerplate, easy to maintain |
| **Production Server** | **Gunicorn** (`--workers 1 --threads 4 --timeout 120`) | Production WSGI HTTP server | Handles concurrent requests within 512 MB RAM |
| **Frontend UI** | **HTML5, Custom CSS3, Vanilla JS** | Mobile-first WhatsApp-catalog UI, admin dashboard, modals, `localStorage` auto-fill | Zero build step, instant loads, no heavy JS framework overhead |
| **Cloud Database** | **Neon PostgreSQL** (`AWS ap-southeast-1`, Singapore) | Permanent multi-tenant storage (businesses, products, clients, orders, items) | 100% free tier that never expires; serverless scaling |
| **Local Database** | **SQLite** (dual-adapter in `db.py`) | Automatic zero-config local database when `DATABASE_URL` is unset | Instant offline development and testing |
| **DB Driver & Pool** | **`psycopg[binary]` + `psycopg-pool`** | Warm PostgreSQL connection pool with transparent SSL auto-reconnect | Cuts repeated TLS handshakes (~600ms saved per click) |
| **Excel Exports** | **`openpyxl`** | 4-column Orders export, Pick List sheet, Date-Wise Stock Out Report | Formula-injection-safe `.xlsx` generation in memory |
| **PDF Table Parsing** | **`PyMuPDF` (`pymupdf`) + `pypdf`** | Structured table extraction (`find_tables()`) & visual Y-row grouping | Accurately reads multi-column supplier invoices |
| **OCR Engine** | **`OCR.space API` (cloud) + `RapidOCR` (local)** | Reads scanned PDFs & photos of stock sheets | Zero RAM usage on Render's 512 MB free tier; offline fallback locally |
| **Image Processing** | **`Pillow` (`PIL`)** | Square center-cropping & JPEG compression for product photos | Stores lightweight ~12 KB Base64 photos permanently in Postgres |
| **QR Codes** | **`segno`** | Pure-Python PNG QR code generation for the shared ordering link | Zero external system binaries, instant rendering |
| **Hosting & Container** | **Docker + Render (`Singapore`, Free Tier)** | Cloud hosting with automatic HTTPS & GitHub CI/CD | Full Python backend support with 120s timeout for PDF/OCR |
| **Source Control / CI-CD** | **Git + GitHub** | Version control & automatic deploys on `git push origin main` | 1-command production releases |
| **Uptime / Keep-Alive** | **UptimeRobot (Free) + `/ping` route** | Sends HTTP GET to `/ping` every 5–10 minutes | Keeps Render Free Tier awake 24/7 (eliminates 50s cold starts for $0) |
| **Security** | **`werkzeug.security` + `ProxyFix`** | Salted password hashing, 30-day session cookies, HTTPS proxy headers | Protects admin & client credentials and ensures `https://` links |

---

## 2. Production Environment Variables

- `DATABASE_URL` — Neon PostgreSQL **Pooled** connection string (`ap-southeast-1` Singapore)
- `SECRET_KEY` — Long random secret for Flask session cookies
- `PYTHON_VERSION` — `3.12.8` (also pinned in `Dockerfile` and `.python-version`)
- `OCR_SPACE_API_KEY` — *(Optional)* Free personal key from https://ocr.space/ocrapi (25,000 OCR requests/month)

---

## 3. Uptime & Zero-Sleep Setup ($0/month)

1. Expose a lightweight `/ping` route returning `("ok", 200)` with no DB query.
2. Create a free HTTP monitor on **https://uptimerobot.com** targeting `https://<your-app>.onrender.com/ping` every **5–10 minutes**.
3. Keeps Render Free Tier awake 24/7 with zero 50-second spin-up delays.

---

## 4. Reusable Engineering Playbook for Future Cognit AI Projects

1. **Co-locate Hosting & Database Regions:** Keep Render and Neon in the same region (Singapore for India).
2. **Pool Connections & Batch SQL Writes:** Use `psycopg_pool.ConnectionPool` + single batched SQL updates instead of loops.
3. **Run Column Migrations Before Indexes:** Always `ALTER TABLE ... ADD COLUMN IF NOT EXISTS` before `CREATE INDEX IF NOT EXISTS`.
4. **Offload Heavy ML/OCR on 512 MB Servers:** Use cloud OCR/Vision APIs instead of heavy local ONNX models on free tiers.
5. **Cache-Bust Static Assets:** Append `?v=<version>` to CSS/JS URLs when long browser caching is enabled.
