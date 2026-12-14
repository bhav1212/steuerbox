import os
from decimal import Decimal

import streamlit as st
from dotenv import load_dotenv

from steuerbox import Ledger, example_pdf, exports, possible_duplicates, propose, rules

load_dotenv()
conf = rules(os.getenv("RULES_FILE", "config/2026.json"))
ledger = Ledger(os.getenv("WORK_HOME", ".work"))
st.set_page_config(page_title="Steuerbox | Belegbuch")
st.title("Steuerbox Belegbuch")
st.write(
    f"Prepare your {conf['year']} receipt ledger. Only reviewed amounts enter the year-end summary."
)
st.caption(
    "Local by default. Not tax advice. Gross expenditure is not the same as a deductible amount."
)
files = st.file_uploader(
    "Receipts (PDF or image)",
    type=["pdf", "png", "jpg", "jpeg"],
    accept_multiple_files=True,
)
with st.expander("Optional classification"):
    model = st.checkbox("Ask the configured model only when no single rule matches")
    consent = st.checkbox("Allow sending receipt text to a configured hosted model")
if st.button("Import receipts" if files else "Run example", type="primary"):
    try:
        added = sum(
            ledger.add(propose(data, conf, model, consent))
            for data in ([f.getvalue() for f in files] if files else [example_pdf()])
        )
        st.info(f"Added {added} new receipt(s). Identical files are not counted twice.")
    except ValueError as exc:
        st.error(str(exc))
rows = ledger.rows()
flagged = set()
if st.checkbox("Check for receipts with the same date and gross amount"):
    flagged = possible_duplicates(rows)
    st.caption(
        f"{len(flagged)} matching receipts. This check leaves all entries and totals unchanged."
    )
for r in rows:
    with st.expander(
        ("Possible duplicate / " if r["id"] in flagged else "")
        + ("Reviewed" if r["confirmed"] else "Needs review")
        + ": "
        + r["category"]
        + " / "
        + r["id"][:8],
        expanded=not r["confirmed"],
    ):
        st.caption(r["reason"])
        with st.form(r["id"]):
            d = st.text_input("Receipt date (YYYY-MM-DD)", r["day"])
            amount = st.text_input(
                "Gross EUR (German format)",
                f"{r['cents'] / Decimal(100):.2f}".replace(".", ",")
                if r["cents"] is not None
                else "",
            )
            options = ["Unclassified", *conf["categories"]]
            cat = st.selectbox(
                "Category",
                options,
                index=options.index(r["category"]) if r["category"] in options else 0,
            )
            if cat in conf["categories"]:
                st.caption(conf["categories"][cat]["check"])
            proof = st.checkbox(
                "I have checked the supporting evidence", value=bool(r["proof"])
            )
            if st.form_submit_button("Confirm receipt"):
                try:
                    ledger.confirm(r["id"], d, amount, cat, proof, conf)
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))
st.subheader("Year-end workpapers")
csv_data, excel, md = exports(ledger.rows(), conf)
st.text(md)
a, b, c = st.columns(3)
a.download_button("CSV", csv_data, "totals.csv")
b.download_button("Excel", excel, "workpapers.xlsx")
c.download_button("Markdown", md, "summary.md")
