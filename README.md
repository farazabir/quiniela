# Quiniela Fetcher v2

Desktop app to fetch **escrutinios + probabilidades** from the Quiniela API and export a formatted Excel file.

---

## 🖥️ For the Client (Windows)

Just download and run `QuinielaFetcher.exe` — no Python needed.

### How to use
1. Enter **Jornada** (e.g. `38`)
2. Enter **Temporada** (e.g. `2026`)
3. Enter **Timestamp UTS** in milliseconds
4. Choose where to save the Excel file (or leave default)
5. Click **▶ Fetch & Export Excel**

The app will download the data and create an Excel file with these sheets:
- `Resultados` — match results + prize table
- `Prob_Tecnicos` — technical probabilities
- `Prob_Quinielista` — quinielista probabilities
- `Prob_LAE` — LAE probabilities
- `Prob_Real` — real probabilities

---

## 🐧 For the Developer (Linux) — Build the EXE

### Option A: GitHub Actions (Recommended)

1. Push this repo to GitHub
2. Go to **Actions** tab
3. Run the **Build Windows EXE** workflow
4. Download `QuinielaFetcher.exe` from the Artifacts section

### Option B: Run the Python script directly

```bash
pip install -r requirements.txt
python quiniela_app.py
```

---

## 📁 Project Structure

```
├── quiniela_app.py          # Main application (GUI + logic)
├── requirements.txt         # Python dependencies
├── .github/
│   └── workflows/
│       └── build.yml        # GitHub Actions build workflow
└── README.md
```
