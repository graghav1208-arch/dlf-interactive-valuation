# DLF Interactive Valuation

Interactive Streamlit companion to the DLF SOTP and development-business DCF workbook.

## Run locally

```bash
python -m pip install -r requirements.txt
streamlit run app.py
```

The app reads `DLF_Valuation_Model_LinkedIn_Edition.xlsx` at startup. Keep the workbook in the same folder as `app.py`.

## Public deployment

Upload this folder to a GitHub repository, then deploy `app.py` through Streamlit Community Cloud. No credentials or private data are required.
