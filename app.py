import time
from pathlib import Path

import pandas as pd
import streamlit as st

from pipelines import run_step1, run_step2, MONTH_LIST

st.set_page_config(page_title="HW Residuals", layout="wide")


# ---------------------------
# Persistent run folders (Windows-safe)
# ---------------------------
BASE_RUNS_DIR = Path("runs")
BASE_RUNS_DIR.mkdir(exist_ok=True)


def new_run_dir() -> Path:
    run_id = time.strftime("%Y%m%d_%H%M%S")
    d = BASE_RUNS_DIR / run_id
    (d / "inputs").mkdir(parents=True, exist_ok=True)
    (d / "outputs").mkdir(parents=True, exist_ok=True)
    return d


def save_upload(uploaded_file, folder: Path) -> Path:
    p = folder / uploaded_file.name
    with open(p, "wb") as f:
        f.write(uploaded_file.getbuffer())
    return p


def download_button(label: str, path: Path, mime: str):
    st.download_button(
        label=label,
        data=path.read_bytes(),
        file_name=path.name,
        mime=mime,
        use_container_width=True,
    )


# ---------------------------
# NEW: persistent download renderers
# ---------------------------
def render_step1_downloads():
    if "step1_outputs" not in st.session_state:
        return

    outputs = {k: Path(v) for k, v in st.session_state["step1_outputs"].items()}

    st.success("Step 1 completed. Download outputs:")

    left, right = st.columns(2)
    with left:
        download_button("Download PASO_Output.csv", outputs["PASO_Output.csv"], "text/csv")
        download_button("Download MEX_Output.csv", outputs["MEX_Output.csv"], "text/csv")

    with right:
        download_button(
            "Download Monthyly min and anual PCI without Step1 Output.xlsx",
            outputs["Monthyly min and anual PCI without Step1 Output.xlsx"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        download_button(
            "Download Valor_1ST_level_Output.xlsx",
            outputs["Valor_1ST_level_Output.xlsx"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    if "last_run_dir" in st.session_state:
        st.info(f"Saved run folder: {st.session_state['last_run_dir']}")


def render_step2_downloads():
    if "step2_outputs" not in st.session_state:
        return

    outputs2 = {k: Path(v) for k, v in st.session_state["step2_outputs"].items()}

    st.success("Step 2 completed. Download outputs:")

    c1, c2 = st.columns(2)
    with c1:
        download_button(
            "Download Monthly Min and annual PCI with Step1.xlsx",
            outputs2["Monthly Min and annual PCI with Step1.xlsx"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with c2:
        download_button(
            "Download Valor_Final.xlsx",
            outputs2["Valor_Final.xlsx"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    if "last_run_dir" in st.session_state:
        st.info(f"Saved Step 2 outputs folder: {Path(st.session_state['last_run_dir']) / 'outputs_step2'}")


st.title("Final Notebook Runner (Streamlit UI)")
st.caption("Same logic as your notebook. Uses persistent folders to avoid Windows file-lock issues.")

tab1, tab2 = st.tabs(["First Level Output (Step 1)", "Second Level Output (Step 2)"])


# ---------------------------
# STEP 1
# ---------------------------
with tab1:
    st.subheader("Step 1 Inputs")

    c1, c2 = st.columns(2)

    with c1:
        syn_tsys = st.file_uploader("Synoptic_Tsys.csv", type=["csv"], key="syn_tsys")
        syn_fiserv = st.file_uploader("Synoptic_Fiserv.csv (skiprows=1)", type=["csv"], key="syn_fiserv")
        zoho_report = st.file_uploader("Zoho_report.xlsx (skiprows=6)", type=["xlsx", "xls"], key="zoho_report")
        mex_09 = st.file_uploader("MEX_09.xlsx", type=["xlsx", "xls"], key="mex_09")

    with c2:
        paso_s1 = st.file_uploader("S1_09_3900.csv (skiprows=1)", type=["csv"], key="paso_s1")
        paso_s2 = st.file_uploader("S2_09_1800.csv", type=["csv"], key="paso_s2")
        valor_step1 = st.file_uploader("Valor Step1 October.xlsx", type=["xlsx", "xls"], key="valor_step1")
        wireless = st.file_uploader("Wireless Report - New (IRIS).xlsx (skiprows=6)", type=["xlsx", "xls"], key="wireless")

    st.markdown("---")
    st.subheader("Month / Year")

    default_year = int(pd.Timestamp.today().year)
    mcol, ycol = st.columns(2)
    with mcol:
        selected_month = st.selectbox("Month", MONTH_LIST, index=pd.Timestamp.today().month - 1)
    with ycol:
        selected_year = st.number_input("Year", min_value=2020, max_value=2100, value=default_year, step=1)

    required = [syn_tsys, syn_fiserv, zoho_report, mex_09, paso_s1, paso_s2, valor_step1, wireless]
    can_run = all(x is not None for x in required)

    run1 = st.button("Run Step 1", type="primary", disabled=not can_run)

    if run1:
        run_dir = new_run_dir()
        in_dir = run_dir / "inputs"
        out_dir = run_dir / "outputs"

        input_paths = {
            "synoptic_tsys": save_upload(syn_tsys, in_dir),
            "synoptic_fiserv": save_upload(syn_fiserv, in_dir),
            "zoho_report": save_upload(zoho_report, in_dir),
            "mex_09": save_upload(mex_09, in_dir),
            "paso_s1": save_upload(paso_s1, in_dir),
            "paso_s2": save_upload(paso_s2, in_dir),
            "valor_step1": save_upload(valor_step1, in_dir),
            "wireless_report": save_upload(wireless, in_dir),
        }

        try:
            with st.spinner("Running Step 1 logic..."):
                outputs, state = run_step1(
                    input_paths=input_paths,
                    selected_month=selected_month,
                    selected_year=int(selected_year),
                    output_dir=out_dir
                )

            # Persist outputs so download clicks don't wipe the UI
            st.session_state["step1_state"] = state
            st.session_state["step1_outputs"] = {k: str(v) for k, v in outputs.items()}
            st.session_state["last_run_dir"] = str(run_dir)

        except Exception as e:
            st.error(f"Step 1 failed: {e}")

    # ALWAYS show downloads if step1 ran before (even after rerun)
    render_step1_downloads()


# ---------------------------
# STEP 2
# ---------------------------
with tab2:
    st.subheader("Step 2 Inputs")

    if "step1_state" not in st.session_state:
        st.warning("Run Step 1 first (Step 2 depends on Step 1 dataframes).")

    mm_step1_source = st.file_uploader(
        "Monthly_Minimum_and_PCI_with_Step1.xlsx (source file for ACA lookup)",
        type=["xlsx", "xls"],
        key="mm_step1_source"
    )
    valor_residuals = st.file_uploader(
        "Residuals - Valor for Step 1.xlsx (skiprows=3)",
        type=["xlsx", "xls"],
        key="valor_residuals"
    )

    can_run2 = ("step1_state" in st.session_state) and (mm_step1_source is not None) and (valor_residuals is not None)
    run2 = st.button("Run Step 2", type="primary", disabled=not can_run2)

    if run2:
        run_dir = Path(st.session_state.get("last_run_dir", str(new_run_dir())))
        in_dir = run_dir / "inputs_step2"
        out_dir = run_dir / "outputs_step2"
        in_dir.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)

        input_paths = {
            "monthly_min_with_step1_source": save_upload(mm_step1_source, in_dir),
            "valor_residuals": save_upload(valor_residuals, in_dir),
        }

        try:
            with st.spinner("Running Step 2 logic..."):
                outputs2 = run_step2(
                    input_paths=input_paths,
                    step1_state=st.session_state["step1_state"],
                    output_dir=out_dir
                )

            # Persist outputs so download clicks don't wipe the UI
            st.session_state["step2_outputs"] = {k: str(v) for k, v in outputs2.items()}

        except Exception as e:
            st.error(f"Step 2 failed: {e}")

    # ALWAYS show downloads if step2 ran before
    render_step2_downloads()


# Optional cleanup UI (manual)
st.markdown("---")
with st.expander("🧹 Optional: Clear old run folders"):
    st.write("If runs folder grows too big, delete older subfolders inside `runs/`.")
