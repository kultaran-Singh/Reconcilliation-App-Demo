# RTGS Reconciliation Demo

A Streamlit app that reconciles RTGS transactions across three sources: SMFS messages, NG-RTGS inflow/outflow reports and a GL (General Ledger) extract. It runs inside a consolidated reconciliation dashboard with a custom CSS theme.

The RTGS module is functional. UPI, NEFT and Mastercard appear in the menu as placeholders.

## How It Works

1. **Upload** the five input files (CSV, XLS or XLSX).
2. **Process** each file: strip report headers and footers, extract the UTR, build a match key and split records by message or payment type.
3. **Map** incoming with inflow, and outgoing with outflow, then match both against the GL.
4. **Download** a ZIP of six Excel reports.

### Matching Logic

- Customer payments (pacs.008), interbank payments (pacs.009) and returns (pacs.004) are matched to NG-RTGS records by transaction ID and to the GL by UTR.
- camt.059 records are matched to the GL using a key made of the first 4 and last 6 characters of the UTR. Outgoing customer and interbank payments also get this key check.
- Incoming items are checked against GL debits (camt.059 against credits). Outgoing items are checked against GL credits (camt.059 against debits).
- A blank `Reference` or `UTR_GL` cell in a report means no match was found.

## Input Files

Sample input files are included in the `sample_data/` folder.

| Upload field | Header row | Footer rows skipped | Required columns |
|---|---|---|---|
| GL Extract | 2 (data from row 7) | 2 | TRANSACTION PARTICULAR, Credit, Debit, Balance |
| SMFS Incoming | 10 (data from row 13) | 8 | Message Type, Transaction Id, Rel/Original Transaction Id, Settlement Date (YYYY/MM/DD) |
| SMFS Outgoing | 10 | 9 | Message Type, Transaction Id, Rel Transaction Id |
| NG-RTGS Inflow | 1 | 0 | Reference, Type, Amount, Business Date |
| NG-RTGS Outflow | 1 | 1 | Reference, Type, Amount, Business Date |

`Amount` must be stored as text, for example `1,250.00`.

## Getting Started

```bash
git clone https://github.com/kultaran-Singh/Reconcilliation-App-Demo
cd <your-repo-folder>
pip install -r requirements.txt
streamlit run main.py
```

Choose **RTGS**, then **RTGS Reconciliation**, and launch. On the Processing step, run **Process Incoming** before **Process GL Extract**.

## Project Structure

| File | Purpose |
|---|---|
| `main.py` | Dashboard and navigation |
| `rtgs.py` | RTGS reconciliation module |
| `dummy_modules.py` | Logger and placeholder modules |
| `style.css` | Theme |

## Tech Stack

Python, Pandas, NumPy, Streamlit, HTML, CSS

## Author

Kultaran Singh Gambhir
[GitHub](https://github.com/kultaran-Singh) | [LinkedIn](https://www.linkedin.com/in/kultaran-singh)
