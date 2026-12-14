# LexTaxIndia GST Reconciliation Assistant

A local starter application to compare a purchase register with GSTR-2B Excel data.

## What version 0.1 does
- Accepts two Excel workbooks.
- Lets the user select the relevant worksheet and map column names.
- Matches invoices using supplier GSTIN + invoice number.
- Aggregates duplicate rows for the same invoice.
- Compares taxable value, IGST, CGST, SGST and cess.
- Produces matched, value-mismatch, missing-in-2B and missing-in-books lists.
- Exports an Excel reconciliation report.

## Important limitations
This is an early MVP, not a GST compliance opinion or filing utility.
- It does not determine legal eligibility of ITC under the CGST Act/Rules.
- It does not handle every GSTR-2B workbook layout automatically.
- It does not yet reconcile amendments, credit/debit notes, reverse charge, imports, ISD, POS/place-of-supply issues, section 16(4), Rule 42/43, or period-wise timing differences.
- Invoice matching and amount tolerances must be reviewed by a tax professional.
- Test with anonymised/sample data first. Do not commit client data to GitHub.

## Run locally (Windows)
1. Install Python 3.11 or newer from https://www.python.org/downloads/
2. During installation, enable **Add Python to PATH**.
3. Extract this ZIP to a folder.
4. Open Command Prompt in that folder.
5. Run:

```bash
py -m venv .venv
.venv\Scripts\activate
py -m pip install -r requirements.txt
streamlit run app.py
```

The app opens in your browser, usually at http://localhost:8501.

## Suggested first test
Create two small Excel files with columns:
- Supplier GSTIN
- Invoice Number
- Taxable Value
- IGST
- CGST
- SGST
- Cess

Put a few invoices in both files, then add one invoice only to one file and change one tax amount to test the mismatch categories.

## GitHub publication
Before publishing:
- Remove all client data and confidential documents.
- Check that no passwords, API keys, tokens, or personal data are included.
- Add a licence after deciding how you want others to reuse the code.
- Add tests and document supported workbook formats.
