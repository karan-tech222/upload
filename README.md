# RocketReach Contact Export

Automate **Search → Get contact info → Save to Excel** using your RocketReach Premium API.

- **Search** people by job title (e.g. "software engineer") or other filters  
- **Look up** full contact info for each person (uses 1 Person Export per lookup)  
- **Export** to Excel with columns: **name**, **Personal Email**, **Linkedin**

---

## Workflow (GitHub → Render → Google Sheet)

1. **Push the code to GitHub** — Your repo holds the app and config.
2. **Service runs on Render** — You deploy the repo as a Web Service on Render; the API is live at `https://your-service.onrender.com`.
3. **Search for people** — You (or your app) call the API with roles/countries; the service uses RocketReach to search and get contact info.
4. **Save to your personal Google Sheet** — With `GOOGLE_DRIVE_FOLDER_ID` and `GOOGLE_DRIVE_CREDENTIALS_JSON` set on Render, a **Google Sheet** with the contact data (name, Personal Email, LinkedIn) is created in **your** Google Drive folder. You open it in Drive; no manual download needed.

So: **GitHub → Render runs the service → API runs RocketReach search → data is saved to your personal Google Sheet.**

## Setup

1. **Python 3.8+** and pip.

2. **Install dependencies:**

   ```bash
   pip install -r requirements.txt
   ```

3. **API key:**  
   Get your key from **RocketReach → My Account → API Usage & Settings** (the same key shown in your API Usage & Settings page).

4. **Configure the key** (one of these):

   - Copy `.env.example` to `.env` and set:
     ```env
     ROCKETREACH_API_KEY=your_api_key_here
     ```
   - Or pass it when running:
     ```bash
     python rocketreach_export.py "software engineer" -k YOUR_API_KEY
     ```

## Usage

**Multiple roles + countries, 1000–2000 results (recommended for your use case):**

```bash
python rocketreach_export.py --roles-csv "Senior Software Engineer, Full Stack Engineer, Full Stack Developer, Software Developer" --country-csv "Canada, Japan" -n 1500 -o canada_japan_engineers.xlsx
```

- **Roles** — Any of: Senior Software Engineer, Full Stack Engineer, Full Stack Developer, Software Developer (OR).  
- **Countries** — Canada or Japan (OR).  
- **-n 1500** — Save 1500 contacts (with personal email) to Excel. The script keeps looking up until 1500 rows are saved (use 1000–2000 for large runs). Each lookup uses **1 Person Export**; saving 1500 rows may require many lookups.  
- Progress is saved every 100 lookups so you don’t lose data if the run is interrupted.

**Same with repeated flags:**

```bash
python rocketreach_export.py -r "Senior Software Engineer" -r "Full Stack Engineer" -r "Full Stack Developer" -r "Software Developer" -c Canada -c Japan -n 2000 -o engineers.xlsx
```

**Single job title (legacy):**

```bash
python rocketreach_export.py "software engineer" -n 25 -o contacts.xlsx
```

**All options:**

```text
python rocketreach_export.py [-r ROLE ...] [--roles-csv ROLE1,ROLE2,...] [-c COUNTRY ...] [--country-csv C1,C2,...] [-n N] [-o FILE] [-k API_KEY] [--save-every N] [query]
```

- **-r, --roles** — Job title(s) to search (OR). Can be repeated.  
- **--roles-csv** — Comma-separated job titles (e.g. `"Senior Software Engineer, Full Stack Engineer"`).  
- **-c, --country** — Country/countries to filter (OR). Can be repeated.  
- **--country-csv** — Comma-separated countries (e.g. `"Canada, Japan"`).  
- **-n, --max-results** — Number of contacts (with personal email) to save to Excel. The script keeps searching and looking up until this many rows are saved (default 1500). Use 1000–2000 for large runs.  
- **-o, --output** — Output Excel path.  
- **-k, --api-key** — API key (overrides `.env`).  
- **--save-every N** — Save Excel every N lookups (default 100 for runs ≥200). Set to 0 to save only at the end.  
- **--drive-folder-id ID** — Optional. Google Drive folder ID where a Google Sheet with the contact data will be created.  
- **--drive-credentials PATH** — Optional. Path to Google service account JSON, or use env vars (see Save to Google Sheet).  
- **query** — (Legacy) Single job title if you don’t use -r/--roles-csv.

## Output

Excel file with three columns, matching your desired format:

| name           | Personal Email        | Linkedin                          |
|----------------|------------------------|-----------------------------------|
| Aaron Vasquez  | aaronvasquez1@gmail.com | https://www.linkedin.com/in/...   |

- **name** — full name from RocketReach.  
- **Personal Email** — personal email (e.g. Gmail).  
- **Linkedin** — LinkedIn profile URL.

Only contacts where a **personal email was found** are saved. People without a personal email are skipped and not written to Excel.

---

## Save to Google Sheet

You can create a **Google Sheet** with the contact data in your Google Drive folder after each export (locally or on Render).

**1. Google Cloud setup**

1. Go to [Google Cloud Console](https://console.cloud.google.com/) → create or select a project (e.g. "rocketreach").  
2. **APIs & Services** → click **"+ Enable APIs and services"** → search **"Google Drive API"** → open it → **Enable**. Then go back to the Library, search **"Google Sheets API"** → open it → **Enable**.  
3. **Credentials** → Create credentials → **Service account** → Create. Then open the service account → **Keys** → Add key → **Create new key** → **JSON** → Download.  
4. In **Google Drive**, create a folder for the contact sheets. Open it; the URL is `https://drive.google.com/drive/folders/FOLDER_ID`. Copy **FOLDER_ID**.  
5. **Share that folder** with the service account: open the JSON key file, copy the `client_email`, and in Drive share the folder with that email as **Editor**.

**2. Local (CLI)**

- In `.env`: `GOOGLE_DRIVE_FOLDER_ID=FOLDER_ID` and `GOOGLE_APPLICATION_CREDENTIALS=path/to/your-key.json`.  
- Or pass: `--drive-folder-id FOLDER_ID --drive-credentials path/to/your-key.json`.  
- After export, the script creates a Google Sheet in that folder and prints the Sheet link.

**3. Render**

- Add env vars: `GOOGLE_DRIVE_FOLDER_ID` and `GOOGLE_DRIVE_CREDENTIALS_JSON` (paste the full JSON key as one line).  
- When both are set, POST `/api/export` creates a Google Sheet in that folder and returns JSON: `{ "link": "https://docs.google.com/spreadsheets/d/.../edit", "saved": N }`.

## Quota

- **Lookups:** Effectively unlimited on your plan.  
- **Person Exports:** Each lookup uses **1 Person Export**. To save 15 rows you may need 50+ lookups (only contacts with personal email are saved). To save 1500 rows you may need many more lookups.

## Troubleshooting

- **"ROCKETREACH_API_KEY not set"** — Set it in `.env` or pass `-k YOUR_KEY`.  
- **Search returns 0** — Try a different query; if you use `-c Canada -c Japan`, try without country first to confirm roles work (API location/country facet name may vary).  
- **429 / rate limit** — The script uses a 1s delay between lookups for runs ≥500; if you still hit limits, reduce `-n` or run in smaller batches (e.g. two runs of 1000).  
- **Large runs (1000–2000)** — Progress is saved every 100 rows; if the script stops, your Excel file already has the rows collected so far.  
- **Permission denied / file locked** — Close the Excel file in Excel (or any other program) before running, or use a different `-o` filename. If the script can't write to the requested file (e.g. it's open), it will save to a fallback file like `canada_japan_engineers_20250129_143022.xlsx` so you don't lose data.

---

## Deploy to Render (backend)

Render is a good fit for this as a **backend web service**: longer timeouts, always-on or on-demand, and no serverless cold starts.

**Steps:**

1. Push the repo to GitHub (or GitLab / Bitbucket).
2. Go to [Render Dashboard](https://dashboard.render.com/) → **New** → **Web Service**.
3. Connect your repository. Render will detect `render.yaml` if present, or set:
   - **Build command:** `pip install -r requirements.txt`
   - **Start command:** `gunicorn app:app --bind 0.0.0.0:$PORT`
4. In **Environment**, add:
   - `ROCKETREACH_API_KEY` = your RocketReach API key  
   - Optional: `GOOGLE_DRIVE_FOLDER_ID`, `GOOGLE_DRIVE_CREDENTIALS_JSON` (for saving to Drive).
5. Deploy. Your API will be at `https://your-service-name.onrender.com`.

**API:**

- **GET** `/` or **GET** `/api/export` — Usage info.
- **POST** `/api/export` with JSON: `{ "roles": ["Software Engineer"], "countries": ["Canada"], "max_results": 25 }`.  
  Response: Excel file (binary), or JSON `{ "link": "https://docs.google.com/spreadsheets/d/.../edit", "saved": N }` if Google Sheet is configured (link opens the Sheet in your Drive).

**Limits on Render:**  
- Per request the app allows up to **500 saved rows** (configurable in `app.py`).  
- Request timeout depends on your Render plan; for long runs (e.g. 500 rows) use a paid plan or increase timeout in the Render dashboard.
