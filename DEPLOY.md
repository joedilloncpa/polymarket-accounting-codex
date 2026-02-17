# Deploy Polymarket Accounting Web App (Free)

This project is set up for **Streamlit Community Cloud**.

## Local run

```bash
python3 -m pip install --user -r requirements.txt
streamlit run app.py
```

Open: `http://localhost:8501`

## Deploy to Streamlit Community Cloud

1. Push this repo to GitHub.
2. Go to https://share.streamlit.io/
3. Click **New app**.
4. Select your repo: `joedilloncpa/polymarket-accounting-codex`
5. Branch: `main`
6. Main file path: `app.py`
7. Click **Deploy**.

## Required repo files

- `app.py`
- `build_polymarket_accounting.py`
- `requirements.txt`

## Verify after deploy

1. Open your Streamlit app URL.
2. Upload a PTL `.xlsx` file.
3. Pick sheet/cutoff/wallet.
4. Click **Generate workbook**.
5. Download generated `.xlsx` output.

## Notes

- Streamlit Cloud apps can sleep when idle.
- Processing is done in temporary server storage; uploads are not persisted by this app.
