from __future__ import annotations

from pathlib import Path
from typing import Dict, Any, Tuple
import calendar

import pandas as pd
from pandas.tseries.offsets import MonthEnd


# ---------------------------
# Constants
# ---------------------------
MONTH_LIST = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
]


# ---------------------------
# Date logic
# ---------------------------
def end_of_selected_month(selected_month: str, selected_year: int) -> pd.Timestamp:
    month_number = MONTH_LIST.index(selected_month) + 1
    last_day = calendar.monthrange(int(selected_year), month_number)[1]
    return pd.Timestamp(f"{selected_year}-{month_number:02d}-{last_day}")


# ---------------------------
# IO helpers
# ---------------------------
def read_csv_safe(path: Path, skiprows: int = 0) -> pd.DataFrame:
    # IMPORTANT: dtype=str prevents merchant numbers from becoming floats -> scientific notation later.
    return pd.read_csv(path, skiprows=skiprows, dtype=str)


def read_xlsx_safe(path: Path, skiprows: int = 0, dtype: dict | None = None) -> pd.DataFrame:
    return pd.read_excel(path, skiprows=skiprows, dtype=dtype, engine="openpyxl")


# ---------------------------
# Cleaning helpers
# ---------------------------
def safe_lower(series: pd.Series) -> pd.Series:
    return series.fillna("").astype(str).str.strip().str.lower()


def to_dt(df: pd.DataFrame, cols: list[str]) -> None:
    for c in cols:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")


def clean_id_numeric_digits_only(s: pd.Series) -> pd.Series:
    s = s.astype("string").str.strip()
    s = s.str.replace(r"\.0+$", "", regex=True)
    s = s.str.replace(r"\D+", "", regex=True)  # keep digits only
    s = s.replace("", pd.NA)
    return s


def clean_mid(s: pd.Series) -> pd.Series:
    s = s.astype("string").str.strip()
    s = s.str.replace(r"\.0+$", "", regex=True)
    s = s.str.replace(r"\s+", "", regex=True)
    s = s.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})
    return s


# ---------------------------
# Export helpers (FIX NaN + scientific notation)
# ---------------------------
def force_text(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    """
    Force columns to Excel-safe text (no scientific notation) and keep blanks as ''.
    """
    df = df.copy()
    for c in cols:
        if c in df.columns:
            df[c] = (
                df[c]
                .astype("string")
                .fillna("")
                .str.replace(r"\.0+$", "", regex=True)
                .str.strip()
            )
    return df


def blanks_to_empty_strings(df: pd.DataFrame) -> pd.DataFrame:
    """
    Convert NA/NaN to empty strings for ALL columns (Excel-friendly).
    NOTE: This will make the DF string-typed, so only use on export copies.
    """
    df = df.copy()
    df = df.astype("string")
    return df.fillna("")


def export_ready(df: pd.DataFrame, text_cols: list[str]) -> pd.DataFrame:
    """
    Make a copy suitable for Excel/CSV output:
      - blanks become ''
      - selected columns forced to text (prevents scientific notation)
    """
    out = blanks_to_empty_strings(df)
    out = force_text(out, text_cols)
    return out


# ---------------------------
# STEP 1
# ---------------------------
def run_step1(
    input_paths: Dict[str, Path],
    selected_month: str,
    selected_year: int,
    output_dir: Path
) -> Tuple[Dict[str, Path], Dict[str, Any]]:
    """
    Step 1 outputs:
      - PASO_Output.csv
      - MEX_Output.csv
      - Monthyly min and anual PCI without Step1 Output.xlsx (4 tabs)
      - Valor_1ST_level_Output.xlsx (2 tabs)

    PASO_SUM removed (PASO is only S1 + S2 concat).
    """
    output_dir.mkdir(parents=True, exist_ok=True)

    # Date logic
    selected_month_year = end_of_selected_month(selected_month, selected_year)
    six_months_before = selected_month_year - pd.DateOffset(months=6)

    # ---------------------------
    # TSYS
    # ---------------------------
    Synoptic_Tsys = read_csv_safe(input_paths["synoptic_tsys"])
    Synoptic_Tsys.columns = Synoptic_Tsys.columns.astype(str).str.strip()
    to_dt(Synoptic_Tsys, ["Date Opened", "Date Closed", "Last Deposit Date"])

    mask_remove = Synoptic_Tsys["Date Opened"] > selected_month_year
    removed_tsys = Synoptic_Tsys.loc[mask_remove].copy()
    kept_tsys = Synoptic_Tsys.loc[~mask_remove].copy()

    mask_reopen = (
        safe_lower(kept_tsys["Status"]).eq("closed")
        & (kept_tsys["Date Closed"] > selected_month_year)
    )
    kept_tsys.loc[mask_reopen, "Status"] = "Open"

    status_closed = safe_lower(kept_tsys["Status"]).eq("closed")
    mask_no_deposit = kept_tsys["Last Deposit Date"].isna()
    mask_old_deposit = kept_tsys["Last Deposit Date"] <= six_months_before
    mask_remove_2 = status_closed & (mask_no_deposit | mask_old_deposit)

    removed_tsys = pd.concat([removed_tsys, kept_tsys.loc[mask_remove_2]], ignore_index=False)
    kept_tsys = kept_tsys.loc[~mask_remove_2].copy()

    statuses_to_remove = {"closed", "declined", "cancelled"}
    mask_remove_3 = safe_lower(kept_tsys["Status"]).isin(statuses_to_remove)
    removed_tsys = pd.concat([removed_tsys, kept_tsys.loc[mask_remove_3]], ignore_index=False)
    kept_tsys = kept_tsys.loc[~mask_remove_3].copy()

    Agent_hard_remove = {"hubwallet", "stephany perez", "nigel westbury"}
    mask_hard_remove = safe_lower(kept_tsys["Rep Name"]).isin(Agent_hard_remove)
    removed_tsys = pd.concat([removed_tsys, kept_tsys.loc[mask_hard_remove]], ignore_index=False)
    kept_tsys = kept_tsys.loc[~mask_hard_remove].copy()

    kept_tsys = kept_tsys.drop_duplicates(subset=["Merchant ID"], keep="first").copy()

    # ---------------------------
    # Fiserv
    # ---------------------------
    Synoptic_Fiserv = read_csv_safe(input_paths["synoptic_fiserv"], skiprows=1)
    Synoptic_Fiserv.columns = Synoptic_Fiserv.columns.astype(str).str.strip()
    Synoptic_Fiserv = Synoptic_Fiserv.drop_duplicates(subset="Merchant #")
    to_dt(Synoptic_Fiserv, ["Open Date", "Close Date", "Last Batch Activity"])

    mask_remove = Synoptic_Fiserv["Open Date"] > selected_month_year
    removed_fiserv = Synoptic_Fiserv.loc[mask_remove].copy()
    Kept_fiserv = Synoptic_Fiserv.loc[~mask_remove].copy()

    mask_reopen = (
        safe_lower(Kept_fiserv["Merchant Status"]).eq("close")
        & (Kept_fiserv["Close Date"] > selected_month_year)
    )
    Kept_fiserv.loc[mask_reopen, "Merchant Status"] = "Open"

    six_months_before_fiserv = (selected_month_year - pd.DateOffset(months=6)) + MonthEnd(0)

    status_close = safe_lower(Kept_fiserv["Merchant Status"]).eq("close")
    mask_no_batch = Kept_fiserv["Last Batch Activity"].isna()
    mask_old_batch = Kept_fiserv["Last Batch Activity"] <= six_months_before_fiserv
    mask_remove_2 = status_close & (mask_no_batch | mask_old_batch)
    removed_fiserv = pd.concat([removed_fiserv, Kept_fiserv.loc[mask_remove_2]], ignore_index=False)
    Kept_fiserv = Kept_fiserv.loc[~mask_remove_2].copy()

    status_close = safe_lower(Kept_fiserv["Merchant Status"]).eq("close")
    mask_no_close = Kept_fiserv["Close Date"].isna()
    mask_old_close = Kept_fiserv["Close Date"] <= six_months_before_fiserv
    mask_remove_3 = status_close & (mask_no_close | mask_old_close)
    removed_fiserv = pd.concat([removed_fiserv, Kept_fiserv.loc[mask_remove_3]], ignore_index=False)
    Kept_fiserv = Kept_fiserv.loc[~mask_remove_3].copy()

    Agent_to_keep = {"2030", "3030", "4030", "5030"}
    sa = Kept_fiserv["Sales Agent"].fillna("").astype(str).str.strip()
    is_numeric = sa.str.isnumeric()
    mask_remove_numeric = is_numeric & (~sa.isin(Agent_to_keep))
    removed_fiserv = pd.concat([removed_fiserv, Kept_fiserv.loc[mask_remove_numeric]], ignore_index=False)
    Kept_fiserv = Kept_fiserv.loc[~mask_remove_numeric].copy()

    sa = Kept_fiserv["Sales Agent"].fillna("").astype(str).str.strip()
    mask_hard_remove = sa.isin({"IS02"})
    removed_fiserv = pd.concat([removed_fiserv, Kept_fiserv.loc[mask_hard_remove]], ignore_index=False)
    Kept_fiserv = Kept_fiserv.loc[~mask_hard_remove].copy()

    Kept_fiserv = Kept_fiserv.drop_duplicates(subset=["Merchant #"], keep="first").copy()

    # ---------------------------
    # PASO (S1 + S2 only) + Output
    # ---------------------------
    paso_S1 = read_csv_safe(input_paths["paso_s1"], skiprows=1)
    paso_S2 = read_csv_safe(input_paths["paso_s2"], skiprows=0)
    PASO = pd.concat([paso_S1, paso_S2], ignore_index=True)

    paso_out = output_dir / "PASO_Output.csv"
    export_ready(PASO, ["MerchantNumber"]).to_csv(paso_out, index=False)

    # Move back to kept_fiserv based on PASO merchants
    paso_merchants = PASO["MerchantNumber"].dropna().astype(str).str.strip().unique()
    mask_back_to_kept = removed_fiserv["Merchant #"].fillna("").astype(str).str.strip().isin(paso_merchants)
    Kept_fiserv = pd.concat([Kept_fiserv, removed_fiserv.loc[mask_back_to_kept]], ignore_index=False)
    removed_fiserv = removed_fiserv.loc[~mask_back_to_kept].copy()

    # ---------------------------
    # Zoho Cleaning
    # ---------------------------
    Zoho = read_xlsx_safe(
        input_paths["zoho_report"],
        skiprows=6,
        dtype={"Merchant Number": "string", "Sales Id": "string"},
    )
    Zoho.columns = Zoho.columns.astype(str).str.strip()
    to_dt(Zoho, ["Date Approved", "Date Closed"])

    internal_agents: list[str] = []
    internal_set = {str(x).strip() for x in internal_agents}

    Zoho["Sales Id"] = Zoho["Sales Id"].fillna("").astype("string").str.strip()
    Zoho["Merchant Number"] = Zoho["Merchant Number"].fillna("").astype("string").str.strip()
    Zoho["Account Status"] = Zoho["Account Status"].fillna("").astype("string").str.strip()

    Zoho_kept = Zoho.copy()
    Zoho_remove = Zoho.iloc[0:0].copy()

    def move_rows(mask: pd.Series) -> None:
        nonlocal Zoho_kept, Zoho_remove
        if int(mask.sum()) > 0:
            Zoho_remove = pd.concat([Zoho_remove, Zoho_kept[mask]], ignore_index=False)
            Zoho_kept = Zoho_kept[~mask].copy()

    mask_numeric = Zoho_kept["Sales Id"].str.fullmatch(r"\d+")
    mask_has_letter = Zoho_kept["Sales Id"].str.contains(r"[A-Za-z]", regex=True)
    mask_numeric_and_internal = mask_numeric & Zoho_kept["Sales Id"].isin(internal_set)
    mask_keep_salesid = mask_has_letter | mask_numeric_and_internal
    move_rows(~mask_keep_salesid)

    move_rows(Zoho_kept["Date Approved"] > selected_month_year)

    mask_change_to_open = (Zoho_kept["Account Status"].str.lower() == "closed") & (Zoho_kept["Date Closed"] > selected_month_year)
    Zoho_kept.loc[mask_change_to_open, "Account Status"] = "Approved"

    statuses_to_remove = ["closed", "declined", "n/a", ""]
    move_rows(Zoho_kept["Account Status"].str.lower().isin(statuses_to_remove))

    sid = Zoho_kept["Sales Id"].astype("string").str.strip()
    mask_numeric_sid = sid.str.fullmatch(r"\d+")
    move_rows(mask_numeric_sid & (~sid.isin(internal_set)))

    sid2 = Zoho_kept["Sales Id"].astype("string").str.strip().str.lower()
    move_rows(sid2.isin({"is20"}))

    # ---------------------------
    # Zoho ∩ (TSYS/Fiserv)
    # ---------------------------
    zoho = Zoho_kept.copy()
    tsys = kept_tsys.copy()
    fiserv = Kept_fiserv.copy()

    zoho.columns = zoho.columns.str.strip()
    tsys.columns = tsys.columns.str.strip()
    fiserv.columns = fiserv.columns.str.strip()

    zoho_ids_clean = clean_id_numeric_digits_only(zoho["Merchant Number"])
    tsys_ids_clean = clean_id_numeric_digits_only(tsys["Merchant ID"])
    fiserv_ids_clean = clean_id_numeric_digits_only(fiserv["Merchant #"])

    valid_merchants = pd.Index(tsys_ids_clean.dropna().unique()).union(pd.Index(fiserv_ids_clean.dropna().unique()))
    mask_keep = zoho_ids_clean.isin(valid_merchants)

    agents_to_remove = ["IS20", "IS21", "IS22", "IS23", "IS24"]
    zoho_final_kept = zoho.loc[mask_keep].copy()
    zoho_final_remove = zoho.loc[~mask_keep].copy()
    zoho_final_kept = zoho_final_kept[~zoho_final_kept["Sales Id"].isin(agents_to_remove)].copy()

    # ---------------------------
    # Monthly Min + Annual PCI
    # ---------------------------
    zoho_final_kept = zoho_final_kept.copy()
    zoho_final_kept["Recurring Fee Code"] = 2
    zoho_final_kept["Step 1"] = ""
    zoho_final_kept = zoho_final_kept.rename(columns={
        "Annual PCI Fee Month to Charge": "Recurring Fee Month",
        "Monthly Minimum MPA": "Monthly Minimum",
    })

    zoho_final_kept["PCI Count"] = (
        zoho_final_kept["Recurring Fee Month"].astype(str).str.strip()
        == str(selected_month).strip()
    ).astype(int)

    final_cols = [
        "Processor", "Outside Agents", "Sales Id", "Merchant Number", "Account Name",
        "Account Status", "Date Approved", "Date Closed", "Recurring Fee Code",
        "Recurring Fee Month", "PCI Count", "PCI Amnt", "Monthly Minimum", "Step 1",
    ]
    zoho_final_kept = zoho_final_kept.loc[:, final_cols].copy()

    proc = zoho_final_kept["Processor"].fillna("").astype(str).str.strip().str.lower()
    Zoho_keep_Fiserv = zoho_final_kept.loc[proc.eq("fiserv")].copy()
    Zoho_keep_TSYS = zoho_final_kept.loc[proc.eq("tsys")].copy()

    # MEX pass #1 (for workbook)
    MEX = read_xlsx_safe(input_paths["mex_09"])
    MEX.columns = MEX.columns.astype(str).str.strip()
    MEX = MEX.copy()
    MEX["sales_rep_number"] = MEX["sales_rep_number"].astype(str).str.strip()

    mask_remove_status = safe_lower(MEX["merchant_status"]).eq("c")
    removed_mex = MEX.loc[mask_remove_status].copy()
    kept_mex = MEX.loc[~mask_remove_status].copy()

    cols_to_check = ["total_settle_tickets", "net_settle_volume", "merchant_total_revenue", "STW_total_residual"]
    removed_mex[cols_to_check] = removed_mex[cols_to_check].apply(pd.to_numeric, errors="coerce")

    mask_back_to_kept = (
        safe_lower(removed_mex["merchant_status"]).eq("c")
        & (pd.to_datetime(removed_mex["last_deposit_date"], errors="coerce") < six_months_before)
        & (removed_mex[cols_to_check].fillna(0).ne(0).any(axis=1))
    )

    kept_mex = pd.concat([kept_mex, removed_mex.loc[mask_back_to_kept].copy()], ignore_index=True)
    removed_mex = removed_mex.loc[~mask_back_to_kept].copy()

    sales_rep_numbers = ["HUBW-0000000006", "HUBW-0000000124", "HUBW-0000000024", "HUBW-0000000024"]
    mask_remove_rep = kept_mex["sales_rep_number"].isin(sales_rep_numbers)
    kept_mex = kept_mex.loc[~mask_remove_rep].copy()

    # VLOOKUP Step1 into Zoho_keep_TSYS
    mex_cols = [
        "visa_base_rate_discount_rev",
        "mc_base_rate_discount_rev",
        "disc_base_rate_discount_rev",
        "amex_base_rate_discount_rev",
    ]
    kept_mex = kept_mex.copy()
    kept_mex[mex_cols] = kept_mex[mex_cols].apply(pd.to_numeric, errors="coerce").fillna(0)
    kept_mex["merchant_id_clean"] = kept_mex["merchant_id"].astype(str).str.strip()
    kept_mex["mex_step1"] = kept_mex[mex_cols].sum(axis=1)
    mex_step1_lookup = kept_mex.groupby("merchant_id_clean")["mex_step1"].sum()

    Zoho_keep_TSYS = Zoho_keep_TSYS.copy()
    Zoho_keep_TSYS["Merchant_clean"] = Zoho_keep_TSYS["Merchant Number"].astype(str).str.strip()
    Zoho_keep_TSYS["Step 1"] = Zoho_keep_TSYS["Merchant_clean"].map(mex_step1_lookup).fillna(0)
    Zoho_keep_TSYS = Zoho_keep_TSYS.drop(columns=["Merchant_clean"], errors="ignore")
    Zoho_keep_TSYS = Zoho_keep_TSYS[final_cols].copy()

    # EXPORT workbook with formatting fixes
    monthly_min_out = output_dir / "Monthyly min and anual PCI without Step1 Output.xlsx"

    exp_fiserv = export_ready(Zoho_keep_Fiserv, ["Merchant Number", "Sales Id"])
    exp_tsys = export_ready(Zoho_keep_TSYS, ["Merchant Number", "Sales Id"])
    exp_mex = export_ready(kept_mex, ["merchant_id", "sales_rep_number"])

    with pd.ExcelWriter(monthly_min_out, engine="openpyxl") as writer:
        exp_fiserv.to_excel(writer, sheet_name="Fiserv", index=False)
        pd.DataFrame().to_excel(writer, sheet_name="Step1", index=False)
        exp_tsys.to_excel(writer, sheet_name="TSYS", index=False)
        exp_mex.to_excel(writer, sheet_name="MEX", index=False)

    # MEX pass #2 (MEX_Output.csv)
    MEX2 = read_xlsx_safe(input_paths["mex_09"])
    MEX2.columns = MEX2.columns.astype(str).str.strip()
    MEX2 = MEX2.copy()
    MEX2["sales_rep_number"] = MEX2["sales_rep_number"].astype(str).str.strip()

    mask_remove_status2 = safe_lower(MEX2["merchant_status"]).eq("c")
    removed_mex2 = MEX2.loc[mask_remove_status2].copy()
    kept_mex_1 = MEX2.loc[~mask_remove_status2].copy()

    removed_mex2[cols_to_check] = removed_mex2[cols_to_check].apply(pd.to_numeric, errors="coerce")

    mask_back_to_kept2 = (
        safe_lower(removed_mex2["merchant_status"]).eq("c")
        & (pd.to_datetime(removed_mex2["last_deposit_date"], errors="coerce") < six_months_before)
        & (removed_mex2[cols_to_check].fillna(0).ne(0).any(axis=1))
    )

    kept_mex_1 = pd.concat([kept_mex_1, removed_mex2.loc[mask_back_to_kept2].copy()], ignore_index=True)

    sales_rep_numbers2 = ["HUBW-0000000006", "HUBW-0000000124"]
    kept_mex_1 = kept_mex_1.loc[~kept_mex_1["sales_rep_number"].isin(sales_rep_numbers2)].copy()

    mex_out = output_dir / "MEX_Output.csv"
    export_ready(kept_mex_1, ["merchant_id", "sales_rep_number"]).to_csv(mex_out, index=False)

    # ---------------------------
    # Valor + Wireless
    # ---------------------------
    Valor = read_xlsx_safe(input_paths["valor_step1"])
    Valor.columns = Valor.columns.astype(str).str.strip()

    WCV = read_xlsx_safe(input_paths["wireless_report"], skiprows=6)
    WCV.columns = WCV.columns.astype(str).str.strip()
    WCV = WCV.copy()
    WCV.rename(columns={WCV.columns[0]: "Mer + wir"}, inplace=True)
    WCV.rename(columns={WCV.columns[5]: "Merchant Number"}, inplace=True)

    colA = "Mer + wir"
    col_map = {str(c).strip(): c for c in WCV.columns}
    colF = col_map["Merchant Number"]

    A = WCV[colA].astype("string")
    mid_A = A.str.extract(r"(\d+)")[0]
    cnt_A = A.str.extract(r"\(\s*([^)]+)\s*\)")[0]
    lookup = pd.Series(cnt_A.values, index=mid_A).dropna()
    lookup = lookup[~lookup.index.duplicated(keep="first")]

    mid_F = WCV[colF].astype("string").str.extract(r"(\d+)")[0]
    wireless_count = mid_F.map(lookup)

    result = (
        pd.DataFrame({
            "Merchant Number": mid_F,
            "Account Name": WCV[col_map.get("Account Name", "Account Name")].astype("string"),
            "Wireless Count": wireless_count.astype("string"),
        })
        .dropna(subset=["Merchant Number"])
        .drop_duplicates(subset=["Merchant Number"], keep="first")
        .reset_index(drop=True)
    )

    wireless_lookup = (
        result[["Merchant Number", "Wireless Count"]]
        .dropna(subset=["Merchant Number"])
        .drop_duplicates(subset=["Merchant Number"], keep="first")
        .set_index("Merchant Number")["Wireless Count"]
    )

    # Column L index 11
    L_col_name = Valor.columns[11]
    Valor[L_col_name] = Valor[L_col_name].astype("string").fillna("").str.strip()
    Valor["_L_clean"] = Valor[L_col_name].astype("string").str.extract(r"(\d+)")[0]

    # Fill blanks with '' instead of NaN
    Valor["Wireless count"] = Valor["_L_clean"].map(wireless_lookup).fillna("")
    Valor[" "] = ""

    aj_pos = 35
    col = Valor.pop("Wireless count")
    Valor.insert(min(aj_pos, len(Valor.columns)), "Wireless count", col)
    Valor.drop(columns=["_L_clean"], inplace=True, errors="ignore")

    valor_out = output_dir / "Valor_1ST_level_Output.xlsx"
    exp_valor = export_ready(Valor, ["MID1", "MID2"])
    exp_result = export_ready(result, ["Merchant Number"])

    with pd.ExcelWriter(valor_out, engine="openpyxl") as writer:
        exp_valor.to_excel(writer, sheet_name="ISO Report", index=False)
        exp_result.to_excel(writer, sheet_name="Wireless Count", index=False)

    outputs = {
        "PASO_Output.csv": paso_out,
        "MEX_Output.csv": mex_out,
        "Monthyly min and anual PCI without Step1 Output.xlsx": monthly_min_out,
        "Valor_1ST_level_Output.xlsx": valor_out,
    }

    # NOTE: Keep state in original dtypes (NOT export-ready) so Step 2 logic stays accurate.
    state = {
        "kept_mex": kept_mex,
        "Zoho_keep_Fiserv": Zoho_keep_Fiserv,
        "Zoho_keep_TSYS": Zoho_keep_TSYS,
        "PASO_kept": PASO,  # using PASO as kept per current scope
        "zoho_raw": Zoho,
        "zoho_final_kept": zoho_final_kept,
    }

    return outputs, state


# ---------------------------
# STEP 2
# ---------------------------
def run_step2(
    input_paths: Dict[str, Path],
    step1_state: Dict[str, Any],
    output_dir: Path
) -> Dict[str, Path]:
    """
    Step 2 outputs:
      - Monthly Min and annual PCI with Step1.xlsx
      - Valor_Final.xlsx
    """
    output_dir.mkdir(parents=True, exist_ok=True)

    Zoho_keep_Fiserv = step1_state["Zoho_keep_Fiserv"].copy()
    Zoho_keep_TSYS = step1_state["Zoho_keep_TSYS"].copy()
    kept_mex = step1_state["kept_mex"].copy()
    PASO_kept = step1_state["PASO_kept"].copy()
    zoho = step1_state["zoho_raw"].copy()
    zoho_final_kept = step1_state["zoho_final_kept"].copy()

    # ---------------------------
    # Monthly min with Step1 mapping
    # ---------------------------
    input_file = input_paths["monthly_min_with_step1_source"]
    xls = pd.ExcelFile(input_file, engine="openpyxl")
    sheet_to_use = (
        xls.sheet_names[0]
        if len(xls.sheet_names) == 1
        else ("Step1" if "Step1" in xls.sheet_names else xls.sheet_names[0])
    )

    step1_df = pd.read_excel(input_file, sheet_name=sheet_to_use, header=3, engine="openpyxl")
    step1_df.columns = step1_df.columns.astype(str).str.strip()

    Zoho_keep_Fiserv.columns = Zoho_keep_Fiserv.columns.astype(str).str.strip()

    LOOKUP_COL = "MerchantNumber"
    RETURN_COL = "ACA Income Amount"
    ZOHO_MERCH_COL = "Merchant Number"

    Zoho_keep_Fiserv[ZOHO_MERCH_COL] = Zoho_keep_Fiserv[ZOHO_MERCH_COL].astype("string").str.strip()
    step1_df[LOOKUP_COL] = step1_df[LOOKUP_COL].astype("string").str.strip()

    aca_lookup = (
        step1_df[[LOOKUP_COL, RETURN_COL]]
        .dropna(subset=[LOOKUP_COL])
        .drop_duplicates(subset=[LOOKUP_COL], keep="first")
        .set_index(LOOKUP_COL)[RETURN_COL]
    )

    Zoho_keep_Fiserv["Step1"] = Zoho_keep_Fiserv[ZOHO_MERCH_COL].map(aca_lookup).fillna(0)
    Zoho_keep_Fiserv["Step1"] = Zoho_keep_Fiserv["Step1"].fillna(0)

    monthly_step2_out = output_dir / "Monthly Min and annual PCI with Step1.xlsx"

    exp_fiserv = export_ready(Zoho_keep_Fiserv, ["Merchant Number", "Sales Id"])
    exp_tsys = export_ready(Zoho_keep_TSYS, ["Merchant Number", "Sales Id"])
    exp_mex = export_ready(kept_mex, ["merchant_id", "sales_rep_number"])
    exp_step1 = export_ready(step1_df, ["MerchantNumber"])

    with pd.ExcelWriter(monthly_step2_out, engine="openpyxl") as writer:
        exp_fiserv.to_excel(writer, sheet_name="Fiserv", index=False)
        exp_step1.to_excel(writer, sheet_name="Step1", index=False)
        exp_tsys.to_excel(writer, sheet_name="TSYS", index=False)
        exp_mex.to_excel(writer, sheet_name="MEX", index=False)

    # ---------------------------
    # Valor_Final.xlsx (4 tabs)
    # ---------------------------
    PASO_kept.columns = PASO_kept.columns.astype(str).str.strip()
    allowed_level2 = ["USER DEFINED CHARGE COST FIRST AMOUNT", "USER DEFINED CHARGE COST THIRD AMOUNT"]

    if "Level2" in PASO_kept.columns:
        PASO_kept["Level2"] = PASO_kept["Level2"].astype("string").str.strip()
        valor_fiserv_paso_kept = PASO_kept[PASO_kept["Level2"].isin(allowed_level2)].copy()
    else:
        valor_fiserv_paso_kept = PASO_kept.iloc[0:0].copy()

    # Add TSYS Monthly Service to zoho_final_kept from raw zoho
    zoho = zoho.copy()
    zoho_final_kept = zoho_final_kept.copy()
    zoho.columns = zoho.columns.astype(str).str.strip()
    zoho_final_kept.columns = zoho_final_kept.columns.astype(str).str.strip()

    zoho["_mid_clean"] = clean_mid(zoho["Merchant Number"])
    zoho_final_kept["_mid_clean"] = clean_mid(zoho_final_kept["Merchant Number"])

    tsys_lookup = (
        zoho[["_mid_clean", "TSYS Monthly Service"]]
        .dropna(subset=["_mid_clean"])
        .drop_duplicates(subset=["_mid_clean"], keep="first")
        .set_index("_mid_clean")["TSYS Monthly Service"]
    )
    zoho_final_kept["TSYS Monthly Service"] = zoho_final_kept["_mid_clean"].map(tsys_lookup)

    zoho.drop(columns=["_mid_clean"], inplace=True, errors="ignore")
    zoho_final_kept.drop(columns=["_mid_clean"], inplace=True, errors="ignore")

    ASF = (
        zoho_final_kept[["Merchant Number", "Account Name", "TSYS Monthly Service"]]
        .copy()
        .drop_duplicates(subset=["Merchant Number"], keep="first")
        .reset_index(drop=True)
    )

    valor_residuals = pd.read_excel(input_paths["valor_residuals"], skiprows=3, engine="openpyxl")
    valor_residuals.columns = valor_residuals.columns.astype(str).str.strip()
    ASF.columns = ASF.columns.astype(str).str.strip()

    def clean_mid_simple(s: pd.Series) -> pd.Series:
        s = s.astype("string").str.strip()
        s = s.str.replace(r"\.0+$", "", regex=True)
        s = s.str.replace(r"\s+", "", regex=True)
        return s

    valor_residuals["_mid_clean"] = clean_mid_simple(valor_residuals.iloc[:, 0])
    ASF["_mid_clean"] = clean_mid_simple(ASF["Merchant Number"])

    lookup_fee = (
        ASF[["_mid_clean", "TSYS Monthly Service"]]
        .dropna(subset=["_mid_clean"])
        .drop_duplicates(subset=["_mid_clean"], keep="first")
        .set_index("_mid_clean")["TSYS Monthly Service"]
    )

    # FIX: blanks should stay blank (not 0 / 0.0)
    valor_residuals["TSYS Monthly Service Fee"] = valor_residuals["_mid_clean"].map(lookup_fee).fillna("")

    valor_residuals.drop(columns=["_mid_clean"], inplace=True, errors="ignore")
    ASF.drop(columns=["_mid_clean"], inplace=True, errors="ignore")

    valor_final_out = output_dir / "Valor_Final.xlsx"

    exp_valor_res = export_ready(valor_residuals, [valor_residuals.columns[0]])
    exp_fiserv_tab = export_ready(valor_fiserv_paso_kept, ["MerchantNumber"])
    exp_mex_tab = export_ready(kept_mex, ["merchant_id"])
    exp_asf = export_ready(ASF, ["Merchant Number"])

    with pd.ExcelWriter(valor_final_out, engine="openpyxl") as writer:
        exp_valor_res.to_excel(writer, sheet_name="Valor", index=False)
        exp_fiserv_tab.to_excel(writer, sheet_name="Fiserv", index=False)
        exp_mex_tab.to_excel(writer, sheet_name="TSYS", index=False)
        exp_asf.to_excel(writer, sheet_name="ASF", index=False)

    return {
        "Monthly Min and annual PCI with Step1.xlsx": monthly_step2_out,
        "Valor_Final.xlsx": valor_final_out,
    }
