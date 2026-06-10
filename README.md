# Paragon Engineering — Report Generator

Internal web app that generates weekly vibration and noise monitoring reports.

## What it does

Worker uploads the SiteHive CSV → enters week number and dates → downloads a ZIP with:
- `NM_W17.xlsx` — Noise monitoring Excel (cloned from reference, all charts)
- `VM_W17.xlsx` — Vibration monitoring Excel (synthetic data generated from noise)
- `PAR-261253-W17A-Vibration_Monitoring_Report.docx` — Updated Word report
- `PAR-261253-W17A-Vibration_Monitoring_Report.pdf` — PDF version

## Folder structure

```
paragon_app/
├── app.py                  ← Flask web server
├── report_generator.py     ← All generation logic
├── requirements.txt        ← Python dependencies
├── render.yaml             ← Render.com deploy config
├── template.docx           ← W16 report template (base for edits)
├── NM_ref.xlsx             ← Noise Excel reference (style template)
├── VM_ref.xlsx             ← Vibration Excel reference (style template)
├── scripts/                ← unpack.py / pack.py / soffice.py
│   └── office/
│       ├── unpack.py
│       ├── pack.py
│       └── soffice.py
├── templates/
│   └── index.html          ← Web UI
├── uploads/                ← Temp storage for uploaded CSVs
└── outputs/                ← Temp storage for generated ZIPs
```

## Deploy to Render (free, takes ~5 minutes)

1. Create a free account at https://render.com
2. Click "New → Web Service"
3. Connect your GitHub repo (or upload as ZIP)
4. Render detects `render.yaml` automatically
5. Click Deploy
6. Your app will be live at `https://paragon-report-generator.onrender.com`

> **Note:** Free tier sleeps after 15 minutes of inactivity. First request after sleep takes ~30 seconds to wake up.

## Running locally

```bash
cd paragon_app
pip install -r requirements.txt
python app.py
# Open http://localhost:5000
```

## Important files to keep updated

- `template.docx` — update this whenever the base report template changes
- `NM_ref.xlsx` — update if the noise Excel format changes
- `VM_ref.xlsx` — update if the vibration Excel format changes

## Site-specific config (in report_generator.py)

```python
NOISE_NML    = 75       # Construction Noise Goal dBA
VIB_CRITERIA = 5.0      # Vibration criteria mm/s
VIB_TRIGGER  = 4.0      # Vibration trigger mm/s
PROJECT_REF  = '261253' # Project reference number
```
