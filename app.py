import calendar
import tempfile
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

from pipelines import run_step1, run_step2

st.set_page_config(page_title="Data Cleaning UI", layout="wide")

MONTHS = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
]


def end_of_month(year: int, month_num: int) -> pd.Timestamp:
    last_day = calendar.monthrange(year, month_num)[1]
    return pd.Timestamp(date(year, month_num, last_day))


def _save_upload(uploaded_file, folder: Path) -> Path:
    out_path = folder / uploaded_file.name
    with open(out_path, "wb") as f:
        f.write(uploaded_file.getbuffer())
    return out_path


def _download_button_from_path(label: str, path: Path, mime: str):
    data = path.read_bytes()
    st.download_button(
        label=label,
        data=data,
        file_name=path.name,
        mime=mime,
        use_container_width=True
    )


st.title("Data Cleaning Runner")

tab1, tab2 = st.tabs(["Level 1", "Level 2"])

# -------------------------
# LEVEL 1
# -------------------------
with tab1:
    st.subheader("Level 1 — Upload 8 files")

    colA, colB = st.columns(2, gap="large")

    with colA:
        f_syn_tsys = st.file_uploader("Synoptic — TSYS", type=["csv", "xlsx", "xls"], key="l1_syn_tsys")
        f_syn_fiserv = st.file_uploader("Synoptic — Fiserv", type=["csv", "xlsx", "xls"], key="l1_syn_fiserv")
        f_zoho_fees = st.file_uploader("Zoho — All Fees (Zoho_report)", type=["xlsx", "xls"], key="l1_zoho_fees")
        f_zoho_wire = st.file_uploader("Zoho — Wireless (Wireless report)", type=["xlsx", "xls"], key="l1_zoho_wire")

    with colB:
        f_mex = st.file_uploader("MEX file", type=["xlsx", "xls", "csv"], key="l1_mex")
        f_paso1 = st.file_uploader("PASO S1", type=["csv", "xlsx", "xls"], key="l1_paso1")
        f_paso2 = st.file_uploader("PASO S2", type=["csv", "xlsx", "xls"], key="l1_paso2")
        f_valor = st.file_uploader("Valor (ISO Report)", type=["xlsx", "xls"], key="l1_valor")

    st.markdown("---")
    st.subheader("Select Month & Year")

    now_year = pd.Timestamp.today().year
    c1, c2 = st.columns(2)
    with c1:
        month = st.selectbox("Month", MONTHS, index=MONTHS.index("October") if "October" in MONTHS else 0)
    with c2:
        year = st.number_input("Year", min_value=2020, max_value=2100, value=int(now_year), step=1)

    month_num = MONTHS.index(month) + 1
    cutoff = end_of_month(int(year), month_num)
    six_months_before = (cutoff - pd.DateOffset(months=6))  # notebook-style 6-month window

    st.caption(f"Cutoff date (end of month): {cutoff.date()} | Six months before: {six_months_before.date()}")

    required_l1 = [f_syn_tsys, f_syn_fiserv, f_zoho_fees, f_zoho_wire, f_mex, f_paso1, f_paso2, f_valor]
    l1_ready = all(x is not None for x in required_l1)

    proceed1 = st.button("Proceed — Run Level 1", type="primary", disabled=not l1_ready)

    if proceed1:
        try:
            with st.spinner("Running Level 1 pipeline..."):
                with tempfile.TemporaryDirectory() as td:
                    in_dir = Path(td) / "inputs"
                    out_dir = Path(td) / "outputs"
                    in_dir.mkdir(parents=True, exist_ok=True)
                    out_dir.mkdir(parents=True, exist_ok=True)

                    input_paths = {
                        "synoptic_tsys": _save_upload(f_syn_tsys, in_dir),
                        "synoptic_fiserv": _save_upload(f_syn_fiserv, in_dir),
                        "zoho_report": _save_upload(f_zoho_fees, in_dir),
                        "wireless_report": _save_upload(f_zoho_wire, in_dir),
                        "mex": _save_upload(f_mex, in_dir),
                        "paso_s1": _save_upload(f_paso1, in_dir),
                        "paso_s2": _save_upload(f_paso2, in_dir),
                        "valor": _save_upload(f_valor, in_dir),
                    }

                    outputs = run_step1(
                        input_paths=input_paths,
                        selected_month=month,
                        selected_year=int(year),
                        cutoff_date=cutoff,
                        six_months_before=six_months_before,
                        output_dir=out_dir
                    )

                    st.success("Level 1 completed. Download outputs below:")

                    d1, d2 = st.columns(2)
                    with d1:
                        _download_button_from_path("Download: kept_mex_77.csv", outputs["mex_csv"], "text/csv")
                        _download_button_from_path("Download: PASO.csv", outputs["paso_csv"], "text/csv")

                    with d2:
                        _download_button_from_path(
                            "Download: Monthyly min and anual PCI without Step1.xlsx",
                            outputs["monthly_min_no_step1_xlsx"],
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                        _download_button_from_path(
                            "Download: Valor_1ST_level_Output.xlsx",
                            outputs["valor_level1_xlsx"],
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

        except Exception as e:
            st.error(f"Level 1 failed: {e}")


# -------------------------
# LEVEL 2
# -------------------------
with tab2:
    st.subheader("Level 2 — Upload 2 files")

    f_mm_step1 = st.file_uploader("Monthly Min — Step 1", type=["xlsx", "xls"], key="l2_mm_step1")
    f_val_step1 = st.file_uploader("Valor — Step 1", type=["xlsx", "xls"], key="l2_val_step1")

    required_l2 = [f_mm_step1, f_val_step1]
    l2_ready = all(x is not None for x in required_l2)

    proceed2 = st.button("Proceed — Run Level 2", type="primary", disabled=not l2_ready)

    if proceed2:
        try:
            with st.spinner("Running Level 2 pipeline..."):
                with tempfile.TemporaryDirectory() as td:
                    in_dir = Path(td) / "inputs"
                    out_dir = Path(td) / "outputs"
                    in_dir.mkdir(parents=True, exist_ok=True)
                    out_dir.mkdir(parents=True, exist_ok=True)

                    input_paths = {
                        "monthly_min_step1": _save_upload(f_mm_step1, in_dir),
                        "valor_step1": _save_upload(f_val_step1, in_dir),
                    }

                    outputs = run_step2(
                        input_paths=input_paths,
                        output_dir=out_dir
                    )

                    st.success("Level 2 completed. Download outputs below:")

                    d1, d2 = st.columns(2)
                    with d1:
                        _download_button_from_path(
                            "Download: Mu.xlsx",
                            outputs["mu_xlsx"],
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    with d2:
                        _download_button_from_path(
                            "Download: Valor_Final.xlsx",
                            outputs["valor_final_xlsx"],
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

        except Exception as e:
            st.error(f"Level 2 failed: {e}")
