# Workbook Risk Mitigator

A FastAPI backend that scans Excel workbooks for supply chain and data integrity risks.

## Features

Scans for:
- 🔒 Hidden sheets, rows, and columns
- 📐 Merged cells that break filtering/sorting
- 🔗 External workbook links that break easily
- ❌ Formula errors (#REF!, #DIV/0!, #N/A, etc.)
- 🔍 VLOOKUP formulas and approximate match risks
- 🔢 Hardcoded constants in formulas
- ⚠️ Inconsistent formulas in columns
- 📭 Blank cells in important columns (SKU, Supplier, Price, etc.)
- 🔁 Duplicate values in key columns

## Quick Start (Local Development)

### 1. Create virtual environment

```bash
cd workbook-risk-mitigator
python3 -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Run the server

```bash
uvicorn app.main:app --reload --port 8000
```

The API will be available at `http://localhost:8000`

---

## 🚀 Deploy to Railway (Step-by-Step)

### Prerequisites
- GitHub account
- Railway account (free tier works)

### Step 1: Push to GitHub

```bash
cd workbook-risk-mitigator
git init
git add .
git commit -m "Initial commit - Workbook Risk Mitigator API"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/workbook-risk-mitigator.git
git push -u origin main
```

### Step 2: Deploy on Railway

1. **Go to [railway.app](https://railway.app)** and sign in with GitHub

2. **Click "New Project"** (top right)

3. **Select "Deploy from GitHub repo"**

4. **Find and select** `workbook-risk-mitigator` from your repos
   - If you don't see it, click "Configure GitHub App" to grant access

5. **Railway auto-detects Python** and starts deploying

6. **Wait for build** (~1-2 minutes) - you'll see logs streaming

7. **Generate a public URL:**
   - Click on your deployed service
   - Go to **Settings** tab
   - Scroll to **Networking**
   - Click **"Generate Domain"**
   - You'll get something like: `workbook-risk-mitigator-production.up.railway.app`

### Step 3: Verify Deployment

Test the health endpoint:
```bash
curl https://YOUR-APP.up.railway.app/health
```

Expected response:
```json
{"status": "healthy", "service": "workbook-risk-mitigator", "version": "1.0.0"}
```

### Step 4: Test the /scan Endpoint

```bash
curl -X POST "https://YOUR-APP.up.railway.app/scan" \
  -H "accept: application/json" \
  -F "file=@your-spreadsheet.xlsx"
```

Or use the Swagger UI at: `https://YOUR-APP.up.railway.app/docs`

---

## API Endpoints

### `GET /`
Health check. Returns `{"status": "ok"}`.

### `GET /health`
Health check for Railway. Returns:
```json
{"status": "healthy", "service": "workbook-risk-mitigator", "version": "1.0.0"}
```

### `POST /scan`
Upload a spreadsheet and receive a risk report.

**Request:**
- Method: `POST`
- Content-Type: `multipart/form-data`
- Body: `file` (the spreadsheet to scan)

**Limits:**
- Maximum file size: **10MB**
- Supported formats: `.xlsx` (full support), `.xls` and `.csv` (coming soon)

**Supported formats:**
- ✅ `.xlsx` (fully supported)
- 🚧 `.xls` (coming soon)
- 🚧 `.csv` (coming soon)

**Example Response:**
```json
{
  "overall_score": 72,
  "risk_level": "Medium",
  "category_scores": {
    "Data Integrity Risk": 78,
    "Formula Risk": 64,
    "Lookup Risk": 58,
    "Inventory Risk": 80,
    "Supplier Risk": 76,
    "Planning Risk": 74,
    "Financial Risk": 70,
    "Process Control Risk": 82
  },
  "findings": [
    {
      "severity": "High",
      "category": "Lookup Risk",
      "issue": "Duplicate SKU values detected",
      "sheet_location": "Inventory Data, Column A",
      "business_risk": "Duplicate SKU values cause VLOOKUP...",
      "recommended_fix": "Remove duplicate SKU entries..."
    }
  ]
}
```

**Error Responses:**
```json
{
  "detail": {
    "error": "file_too_large",
    "message": "File too large (15MB). Maximum size is 10MB.",
    "max_size_mb": 10,
    "file_size_mb": 15
  }
}
```

---

## Risk Scoring

- Start score: **100**
- High severity finding: **-8 points**
- Medium severity finding: **-4 points**
- Low severity finding: **-2 points**
- Minimum score: **0**

### Risk Levels

| Score | Level |
|-------|-------|
| 85-100 | Low |
| 70-84 | Medium |
| 50-69 | High |
| 0-49 | Critical |

---

## Connecting Your Lovable Frontend

CORS is enabled for all origins. To call from your frontend:

```javascript
const scanWorkbook = async (file) => {
  const formData = new FormData();
  formData.append('file', file);
  
  const response = await fetch('https://YOUR-APP.up.railway.app/scan', {
    method: 'POST',
    body: formData,
  });
  
  if (!response.ok) {
    const error = await response.json();
    throw new Error(error.detail?.message || 'Scan failed');
  }
  
  return response.json();
};
```

---

## Environment Variables (Optional)

| Variable | Description | Default |
|----------|-------------|---------|
| `PORT` | Server port (set by Railway) | 8000 |
| `CORS_ORIGINS` | Comma-separated allowed origins | `*` (all) |

---

## Project Structure

```
workbook-risk-mitigator/
├── app/
│   ├── __init__.py
│   ├── main.py          # FastAPI app and endpoints
│   ├── models.py        # Pydantic response models
│   ├── scanners.py      # Risk detection logic
│   └── scoring.py       # Score calculation
├── Procfile             # Railway/Heroku start command
├── railway.json         # Railway config
├── runtime.txt          # Python version
├── requirements.txt
└── README.md
```

---

## Future Enhancements

- [ ] Support .xls files (legacy Excel)
- [ ] Support .csv files
- [ ] Add more risk categories
- [ ] Configurable risk weights
- [ ] Async scanning for large files
- [ ] PDF report generation
