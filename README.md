# electrical_energy
NEXUS V2 – Electrical Energy Monitoring System
A Streamlit dashboard that stores daily multi-meter energy data in one Excel workbook in GitHub, and archives the original CSV files in GitHub.
1. Expected CSV format
Each daily CSV must contain all three meters (Meter values 1, 2, and 3) and these columns:
`Meter, DT, L1(A), L2(A), L3(A), L1(V), L2(V), L3(V), L12(V), L23(V), L31(V), Freq, L1(W), L2(W), L3(W), PFAvg, Energy(kWH)`
The date is read from the filename. Example:
`MSB\\\_20261130.csv`
The filename must contain a valid date in `YYYYMMDD` format.
2. GitHub repository setup
Create a GitHub repository (private is recommended, subject to your organization's data policy).
Upload `app.py` and `requirements.txt` to the repository root.
Create a GitHub Personal Access Token (fine-grained token) with access only to this repository and Contents: Read and write permission.
Do not put the token in `app.py`, commit it, or share it in chat.
The app creates these paths automatically when the first upload is saved:
`data/NEXUS\\\_Energy.xlsx` – one master Excel workbook
`data/Raw\\\_Data/YYYYMM/MSB\\\_YYYYMMDD.csv` – original daily CSV backup
The Excel workbook uses monthly sheets for each meter, for example:
`MSB1\\\_202611`
`MSB2\\\_202611`
`MSB3\\\_202611`
This keeps each worksheet below Excel's row limit more effectively than placing all readings on one sheet.
3. Streamlit Community Cloud setup
Sign in to Streamlit Community Cloud and deploy the GitHub repository.
Set the app's main file path to `app.py`.
Open the app's Settings → Secrets and add the following TOML, replacing the example values:
```toml
\\\[github]
token = "github\\\_pat\\\_REPLACE\\\_WITH\\\_YOUR\\\_TOKEN"
owner = "YOUR\\\_GITHUB\\\_USERNAME\\\_OR\\\_ORG"
repo = "YOUR\\\_REPOSITORY\\\_NAME"
branch = "main"
workbook\\\_path = "data/NEXUS\\\_Energy.xlsx"
raw\\\_folder = "data/Raw\\\_Data"
```
Save secrets and reboot the app.
4. Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```
For local use, create `.streamlit/secrets.toml` with the same TOML configuration. Do not commit this file.
5. Upload process
Upload one or more daily CSV files.
The app extracts the date from each filename.
It appends new samples to the corresponding month/meter sheets.
It ignores repeated date + meter + timestamp samples.
It archives the original CSV in GitHub.
Meter 2 with all-zero readings is shown as `NO SIGNAL`, not treated as a valid operating reading.
Important operational notes
The dashboard currently displays `Energy(kWH)` as the raw source register. It does not calculate daily energy consumption from register differences. Confirm the meter's register/scaling before using values for official reporting.
This starter version uses the GitHub Contents API and rewrites the Excel workbook on each upload. As the workbook grows, uploads and dashboard loading may become slower. For high-volume long-term production use, a database/object-storage design is more suitable.
Excel worksheet limit is 1,048,576 rows. Monthly per-meter sheets reduce the risk, but very high sampling rates or continuous 24/7 logging should be monitored.
GitHub repository privacy does not automatically make a deployed Streamlit dashboard private. Confirm your organization's approval before uploading operational or confidential data.
Avoid uploading credentials, customer information, or other sensitive records.
