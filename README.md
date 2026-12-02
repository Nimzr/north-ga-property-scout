# North Georgia Property Scout

Automated real estate scout for **Northern Georgia (north of Cumming, GA)** built in zero-dependency Windows PowerShell.

## Criteria (`config.json`)
- **Area:** Georgia, north of Cumming (`latitude >= 34.21° N` to the TN/NC border)
- **Budget:** $420,000 – $725,000
- **Land:** 5+ acres required (10+ acres receives a **+35** bonus)
- **Home:** 2+ bedrooms (excludes vacant land/lots)
- **Bonus Highlights (from full listing descriptions & MLS features):**
  - **Fiber Internet (+35 pts):** Detects fiber optic / gigabit / North GA rural fiber providers (ETC / Ellijay Telephone, BRMEMC, Trailwave / Habersham EMC, Kinetic / Windstream fiber, Amicalola, RTC, NGN) while ignoring false positives like "fiberglass".
  - **Barn / Workshop (+30 pts):** Detects barn, pole barn, workshop, woodshop, outbuilding, detached shop/garage, metal/steel building, tractor/equipment shed, etc.

## Quick Setup (2 minutes)

1. Sign up (or log in) at [RapidAPI](https://rapidapi.com/) and get your API key (`X-RapidAPI-Key`).
2. Subscribe to the **FREE Basic plans** for both APIs (same RapidAPI key works for both):
   - **Realty in US** (by Api Dojo) — `realty-in-us.p.rapidapi.com` (~500 free calls/month)
   - **Real-Time Real Estate Data** (by OpenWeb Ninja) — `real-time-real-estate-data.p.rapidapi.com` (~100 free calls/month)
3. Copy `.env.example` to `.env` in this folder and paste your key:
   ```env
   RAPIDAPI_KEY=your_actual_rapidapi_key
   ```
4. Run your first live search:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scout.ps1 -ForceZillow
   ```

## Usage & Outputs

- **Live run (default):** `powershell -ExecutionPolicy Bypass -File .\scout.ps1`
- **Preview with sample North GA data (no API key needed):** `powershell -ExecutionPolicy Bypass -File .\scout.ps1 -Demo`
- **Force Zillow on an evening run:** `powershell -ExecutionPolicy Bypass -File .\scout.ps1 -ForceZillow`
- **Outputs:**
  - `reports/latest_report.md` — Concise Markdown summary of new matches, price drops, and top-scored listings.
  - `reports/dashboard.html` — Interactive dashboard (double-click to open in your browser; supports filtering by 10+ acres, Fiber, Barn/Workshop, County, Favorites, and Dismissed).
  - `data/listings_db.json` — Local history & description cache (prevents duplicate API calls and detects price drops).
  - `data/api_usage.json` — Monthly API call counter with built-in free-tier safety caps.
