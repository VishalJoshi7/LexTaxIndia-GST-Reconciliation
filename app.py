import re
from io import BytesIO
from datetime import date

import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="LexTaxIndia GST Reconciliation",
    page_icon="📊",
    layout="wide",
)

st.title("LexTaxIndia | GST Reconciliation Assistant")
st.caption("Version 0.2 • Purchase Register vs GSTR-2B • Local processing")

st.warning(
    "Use anonymised/sample data while testing. This tool performs invoice-level data matching only. "
    "It does not determine ITC eligibility or replace verification under the CGST Act and Rules."
)

AMOUNT_FIELDS = {
    "taxable": "Taxable Value",
    "igst": "IGST",
    "cgst": "CGST",
    "sgst": "SGST",
    "cess": "Cess",
}
GSTIN_PATTERN = re.compile(r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z]Z[0-9A-Z]$")


def clean_heading(value):
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def suggest_column(columns, candidates):
    normalized = {clean_heading(c): c for c in columns}
    for candidate in candidates:
        key = clean_heading(candidate)
        if key in normalized:
            return normalized[key]
    for col in columns:
        key = clean_heading(col)
        if any(clean_heading(candidate) in key for candidate in candidates):
            return col
    return "(Not available)"


def normalise_gstin(value):
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", "", str(value)).upper().strip()


def normalise_invoice(value):
    if pd.isna(value):
        return ""
    # Keep a normalised matching key but retain the original invoice number in the output.
    return re.sub(r"[^A-Z0-9]", "", str(value).upper().strip())


def to_number(value):
    if pd.isna(value) or str(value).strip() == "":
        return 0.0
    try:
        return float(str(value).replace(",", "").replace("₹", "").strip())
    except (ValueError, TypeError):
        return 0.0


def read_workbook(upload):
    xls = pd.ExcelFile(upload)
    sheet = st.selectbox(
        f"Worksheet in {upload.name}",
        xls.sheet_names,
        key=f"sheet_{upload.name}",
    )
    return pd.read_excel(upload, sheet_name=sheet)


def mapping_ui(df, label, prefix):
    cols = ["(Not available)"] + list(df.columns)
    gstin_guess = suggest_column(
        df.columns,
        ["Supplier GSTIN", "GSTIN of Supplier", "GSTIN", "Supplier GSTIN/UIN"],
    )
    invoice_guess = suggest_column(
        df.columns,
        ["Invoice Number", "Invoice No", "Document Number", "Doc No", "Bill No"],
    )
    guesses = {
        "gstin": gstin_guess,
        "invoice": invoice_guess,
        "taxable": suggest_column(
            df.columns, ["Taxable Value", "Taxable Amount", "Total Taxable Value"]
        ),
        "igst": suggest_column(df.columns, ["IGST", "Integrated Tax", "Integrated Tax Amount"]),
        "cgst": suggest_column(df.columns, ["CGST", "Central Tax", "Central Tax Amount"]),
        "sgst": suggest_column(
            df.columns, ["SGST", "UTGST", "State Tax", "State/UT Tax", "State Tax Amount"]
        ),
        "cess": suggest_column(df.columns, ["Cess", "Cess Amount"]),
    }

    st.subheader(label)
    st.caption("Columns are detected automatically where possible. Check each selection before running.")
    c1, c2 = st.columns(2)
    with c1:
        gstin = st.selectbox(
            f"{label}: Supplier GSTIN",
            cols,
            index=cols.index(gstin_guess),
            key=f"{prefix}_gstin",
        )
        invoice = st.selectbox(
            f"{label}: Invoice number",
            cols,
            index=cols.index(invoice_guess),
            key=f"{prefix}_invoice",
        )
        taxable = st.selectbox(
            f"{label}: Taxable value",
            cols,
            index=cols.index(guesses["taxable"]),
            key=f"{prefix}_taxable",
        )
        igst = st.selectbox(
            f"{label}: IGST",
            cols,
            index=cols.index(guesses["igst"]),
            key=f"{prefix}_igst",
        )
    with c2:
        cgst = st.selectbox(
            f"{label}: CGST",
            cols,
            index=cols.index(guesses["cgst"]),
            key=f"{prefix}_cgst",
        )
        sgst = st.selectbox(
            f"{label}: SGST",
            cols,
            index=cols.index(guesses["sgst"]),
            key=f"{prefix}_sgst",
        )
        cess = st.selectbox(
            f"{label}: Cess (optional)",
            cols,
            index=cols.index(guesses["cess"]),
            key=f"{prefix}_cess",
        )
    return {
        "gstin": gstin,
        "invoice": invoice,
        "taxable": taxable,
        "igst": igst,
        "cgst": cgst,
        "sgst": sgst,
        "cess": cess,
    }


def prepare_data(df, mapping, source):
    if mapping["gstin"] == "(Not available)" or mapping["invoice"] == "(Not available)":
        raise ValueError(
            f"{source}: Supplier GSTIN and Invoice number must be mapped. "
            "Select the correct columns in section 2."
        )

    out = pd.DataFrame(index=df.index)
    out["Supplier GSTIN"] = df[mapping["gstin"]].map(normalise_gstin)
    out["Invoice Number (Original)"] = df[mapping["invoice"]].astype("string").fillna("").str.strip()
    out["Invoice Number (Match Key)"] = out["Invoice Number (Original)"].map(normalise_invoice)

    for key, title in AMOUNT_FIELDS.items():
        col = mapping[key]
        out[title] = df[col].map(to_number) if col != "(Not available)" else 0.0

    out["Source Row"] = df.index + 2
    out["Source"] = source
    out["GSTIN Format Status"] = out["Supplier GSTIN"].apply(
        lambda x: "Blank" if not x else ("Valid format" if GSTIN_PATTERN.fullmatch(x) else "Check format")
    )
    out = out[
        (out["Supplier GSTIN"] != "") | (out["Invoice Number (Match Key)"] != "")
    ].copy()
    out["Match Key"] = (
        out["Supplier GSTIN"] + "|" + out["Invoice Number (Match Key)"]
    )
    return out


def repeated_invoice_keys(df, source_name):
    counts = (
        df.groupby(["Supplier GSTIN", "Invoice Number (Match Key)"], dropna=False)
        .size()
        .reset_index(name="Rows with same invoice key")
    )
    counts = counts[counts["Rows with same invoice key"] > 1].copy()
    if not counts.empty:
        counts.insert(0, "Source", source_name)
        counts["Review note"] = (
            "Repeated invoice key. May be invoice line items or a duplicate; verify source document."
        )
    return counts


def aggregate_source(df):
    # Repeated rows can represent line items. Aggregate values for matching, but separately report them.
    fields = list(AMOUNT_FIELDS.values())
    grouped = (
        df.groupby(
            ["Match Key", "Supplier GSTIN", "Invoice Number (Match Key)"],
            as_index=False,
            dropna=False,
        )[fields]
        .sum()
    )
    originals = (
        df.groupby("Match Key")["Invoice Number (Original)"]
        .agg(lambda x: " | ".join(sorted(set(str(v) for v in x if str(v).strip()))))
        .reset_index()
    )
    return grouped.merge(originals, on="Match Key", how="left")


def reconcile(books, gstr, tolerance):
    b = aggregate_source(books)
    g = aggregate_source(gstr)
    fields = list(AMOUNT_FIELDS.values())
    merged = b.merge(
        g,
        on=["Match Key", "Supplier GSTIN", "Invoice Number (Match Key)"],
        how="outer",
        suffixes=("_Books", "_2B"),
        indicator=True,
    )
    for field in fields:
        left = merged[f"{field}_Books"].fillna(0)
        right = merged[f"{field}_2B"].fillna(0)
        merged[f"{field} Difference (Books - 2B)"] = (left - right).round(2)

    def classify(row):
        if row["_merge"] == "left_only":
            return "Missing in GSTR-2B"
        if row["_merge"] == "right_only":
            return "Missing in Purchase Register"
        differences = [abs(row[f"{f} Difference (Books - 2B)"]) for f in fields]
        return "Matched" if all(v <= tolerance for v in differences) else "Value Mismatch"

    merged["Reconciliation Status"] = merged.apply(classify, axis=1)
    merged["Review Note"] = merged["Reconciliation Status"].map(
        {
            "Matched": "Amounts match within the selected tolerance. Verify underlying documents and ITC conditions separately.",
            "Value Mismatch": "Compare the field-wise differences with the original invoice and GSTR-2B.",
            "Missing in GSTR-2B": "Invoice appears in the Purchase Register but was not matched in the uploaded GSTR-2B.",
            "Missing in Purchase Register": "Invoice appears in GSTR-2B but was not matched in the uploaded Purchase Register.",
        }
    )
    return merged.drop(columns=["_merge", "Match Key"])


def build_excel_report(result, repeated, gstin_checks, client_name, gstin, period, tolerance):
    output = BytesIO()
    summary = (
        result["Reconciliation Status"].value_counts()
        .reindex(
            [
                "Matched",
                "Value Mismatch",
                "Missing in GSTR-2B",
                "Missing in Purchase Register",
            ],
            fill_value=0,
        )
        .rename_axis("Reconciliation Status")
        .reset_index(name="Invoice Count")
    )
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(
            {
                "Report Particulars": [
                    "Project",
                    "Client / Taxpayer",
                    "GSTIN",
                    "Tax Period / FY",
                    "Report Date",
                    "Amount Tolerance (₹)",
                    "Important note",
                ],
                "Details": [
                    "LexTaxIndia GST Reconciliation Assistant",
                    client_name or "Not provided",
                    gstin or "Not provided",
                    period or "Not provided",
                    date.today().isoformat(),
                    tolerance,
                    "Matching output is not an ITC eligibility determination. Professional verification is required.",
                ],
            }
        ).to_excel(writer, index=False, sheet_name="Report Details")
        summary.to_excel(writer, index=False, sheet_name="Summary")
        result.to_excel(writer, index=False, sheet_name="All Reconciliation")
        for status, sheet in [
            ("Matched", "Matched"),
            ("Value Mismatch", "Value Mismatches"),
            ("Missing in GSTR-2B", "Missing in 2B"),
            ("Missing in Purchase Register", "Missing in Books"),
        ]:
            result[result["Reconciliation Status"] == status].to_excel(
                writer, index=False, sheet_name=sheet
            )
        repeated.to_excel(writer, index=False, sheet_name="Repeated Invoice Keys")
        gstin_checks.to_excel(writer, index=False, sheet_name="GSTIN Format Review")
    output.seek(0)
    return output


st.markdown("### 1. Report details")
d1, d2, d3 = st.columns(3)
with d1:
    client_name = st.text_input("Client / Taxpayer name (optional)")
with d2:
    taxpayer_gstin = st.text_input("Taxpayer GSTIN (optional)")
with d3:
    tax_period = st.text_input("Tax period / FY (optional)", placeholder="e.g. Apr-2026 or FY 2026-27")

st.markdown("### 2. Upload source files")
u1, u2 = st.columns(2)
with u1:
    books_file = st.file_uploader("Purchase Register (Excel)", type=["xlsx", "xls"], key="books")
with u2:
    gstr_file = st.file_uploader("GSTR-2B (Excel)", type=["xlsx", "xls"], key="gstr")

if books_file is not None and gstr_file is not None:
    try:
        books_df = read_workbook(books_file)
        gstr_df = read_workbook(gstr_file)

        with st.expander("Preview uploaded worksheets", expanded=False):
            st.write("Purchase Register")
            st.dataframe(books_df.head(10), use_container_width=True)
            st.write("GSTR-2B")
            st.dataframe(gstr_df.head(10), use_container_width=True)

        st.markdown("### 3. Confirm column mapping")
        books_map = mapping_ui(books_df, "Purchase Register", "books")
        gstr_map = mapping_ui(gstr_df, "GSTR-2B", "gstr")

        st.markdown("### 4. Reconciliation settings")
        tolerance = st.number_input(
            "Amount tolerance (₹)",
            min_value=0.0,
            value=1.0,
            step=0.5,
            help="Differences within this amount are treated as matched for each amount field.",
        )

        if st.button("Run reconciliation", type="primary"):
            try:
                books = prepare_data(books_df, books_map, "Purchase Register")
                gstr = prepare_data(gstr_df, gstr_map, "GSTR-2B")
                result = reconcile(books, gstr, tolerance)

                rep_books = repeated_invoice_keys(books, "Purchase Register")
                rep_gstr = repeated_invoice_keys(gstr, "GSTR-2B")
                repeated = pd.concat([rep_books, rep_gstr], ignore_index=True)

                gstin_checks = pd.concat(
                    [
                        books[["Source", "Source Row", "Supplier GSTIN", "GSTIN Format Status"]],
                        gstr[["Source", "Source Row", "Supplier GSTIN", "GSTIN Format Status"]],
                    ],
                    ignore_index=True,
                )
                gstin_checks = gstin_checks[gstin_checks["GSTIN Format Status"] != "Valid format"]

                st.session_state["v02_result"] = result
                st.session_state["v02_repeated"] = repeated
                st.session_state["v02_gstin_checks"] = gstin_checks
                st.session_state["v02_details"] = {
                    "client_name": client_name,
                    "gstin": taxpayer_gstin,
                    "period": tax_period,
                    "tolerance": tolerance,
                }
                st.success("Reconciliation completed.")
            except Exception as exc:
                st.error(f"Could not complete reconciliation: {exc}")

        result = st.session_state.get("v02_result")
        if result is not None:
            repeated = st.session_state.get("v02_repeated", pd.DataFrame())
            gstin_checks = st.session_state.get("v02_gstin_checks", pd.DataFrame())
            details = st.session_state.get("v02_details", {})

            st.markdown("### 5. Results")
            counts = result["Reconciliation Status"].value_counts()
            a, b, c, d = st.columns(4)
            a.metric("Matched", int(counts.get("Matched", 0)))
            b.metric("Value mismatches", int(counts.get("Value Mismatch", 0)))
            c.metric("Missing in 2B", int(counts.get("Missing in GSTR-2B", 0)))
            d.metric("Missing in books", int(counts.get("Missing in Purchase Register", 0)))

            st.dataframe(result, use_container_width=True)

            st.markdown("### 6. Data-quality review")
            r1, r2 = st.columns(2)
            with r1:
                st.write("Repeated invoice keys")
                st.caption(
                    "Repeated keys may be legitimate invoice line items or duplicate entries. "
                    "Review the source documents before treating them as duplicates."
                )
                st.dataframe(repeated, use_container_width=True)
            with r2:
                st.write("GSTIN format review")
                st.caption("This is a format check only. It does not verify GST registration status.")
                st.dataframe(gstin_checks, use_container_width=True)

            st.download_button(
                "Download professional reconciliation report (Excel)",
                data=build_excel_report(
                    result,
                    repeated,
                    gstin_checks,
                    details.get("client_name", ""),
                    details.get("gstin", ""),
                    details.get("period", ""),
                    details.get("tolerance", 1.0),
                ),
                file_name="LexTaxIndia_GST_Reconciliation_v0.2.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    except Exception as exc:
        st.error(f"Could not read the uploaded workbook: {exc}")
else:
    st.info("Upload both Excel files to begin. This starter version processes uploaded files locally.")

st.divider()
st.caption(
    "LexTaxIndia GST Reconciliation Assistant • Version 0.2 • "
    "Invoice matching uses supplier GSTIN + normalised invoice number. "
    "Repeated invoice keys are flagged for review; line-item aggregation is used for matching."
)
