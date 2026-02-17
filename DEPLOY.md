# Deploy Polymarket Accounting Web App

## Local test

```bash
python3 -m pip install --user -r requirements.txt
streamlit run app.py
```

Open: `http://localhost:8501`

## Deploy to Render

## 1. Push this folder to GitHub

Required files already included:
- `app.py`
- `build_polymarket_accounting.py`
- `requirements.txt`
- `render.yaml`
- `runtime.txt`

## 2. Create the web service

1. Go to Render dashboard
2. `New` -> `Blueprint`
3. Connect your GitHub repo
4. Select this repo and branch
5. Render will detect `render.yaml`
6. Click `Apply`

Render will build and deploy automatically.

## 3. Verify

After deploy completes:
1. Open the Render URL
2. Upload a PTL `.xlsx` file
3. Choose sheet/cutoff/wallet
4. Click `Generate workbook`
5. Download output `.xlsx`

## Notes

- Free Render instances may sleep when idle.
- If upload size becomes an issue, increase instance plan/resources.
- The app processes files in temporary server storage and does not persist uploads.
