from __future__ import annotations

from pathlib import Path
from typing import Dict, Tuple

import pandas as pd


# ============================================================
# CONFIG — paste your real lists here from notebook
# ============================================================

# Internal agent Sales IDs allowed when numeric
INTERNAL_SALES_IDS = {
    # Example placeholders:
    # "1001", "1002", ...
}

# Hard remove Sales IDs (Zoho)
ZOHO_HARD_REMOVE_SALES_IDS = {
    # Example: "is20"
}

# Zoho Account Statuses to remove (case-insensitive)
ZOHO_INVALID_STATUSES = {
    "closed", "declined", "n/a", "", "nan", "none"
}

# Remove these agent IDs from zoho_final_kept (example list IS20…IS24)
ZOHO_REMOVE_AGENT_IDS_FINAL = {
    "IS20", "IS21", "IS22", "IS23", "IS24"
}

# TSYS hard remove agent ids/patterns
TSYS_HARD_REMOVE_AGENT_IDS = {
    # Example: "IS02"
}

# Fiserv hard remove agent ids/patterns
FISERV_HARD_REMOVE_AGENT_IDS = {
    # Example: "IS02"
}

# MEX exclusion list(s)
MEX_EXCLUDE_SALES_REP_LIST_STEP1 = [
    # Example: "HUBW-0000000006", ...
]
MEX_EXCLUDE_SALES_REP_LIST_OUTPUT = [
    # Second list for standalone MEX output
]

# Columns used to reinstate closed MEX rows if any activity exists
MEX_ACTIVITY_COLS = [
    "total_settle_tickets",
    "net_settle_volume",
    "merchant_total_revenue",
    "STW_total_residual",
]

# Revenue columns used for Step1 mapping into Zoho_keep_TSYS
MEX_STEP1_REV_COLS = [
    "visa_base_rate_discount_rev",
    "mc_base_rate_discount_rev",
    "disc_base_rate_discount_rev",
    "amex_base_rate_discount_rev",
]


# ============================================================
# Helpers
# ============================================================

def read_any(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path)
    if suffix in (".xlsx", ".xls"):
        return pd.read_excel(path, engine="openpyxl")
    raise ValueError(f"Unsupported file type: {path.name}")


def to_dt(df: pd.DataFrame, cols) -> None:
    for c in cols:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")


def clean_id_series(s: pd.Series) -> pd.Series:
    s = s.astype("string").str.strip()
    s = s.str.replace(r"\.0+$", "", regex=True)
    s = s.str.replace(r"\s+", "", regex=True)
    s = s.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})
    return s


def digits_only(s: pd.Series) -> pd.Series:
    return s.astype("string").str.extract(r"(\d+)")[0]


def safe_lower_str(s: pd.Series) -> pd.Series:
    return s.fillna("").astype(str).str.strip().str.lower()


def mex_clean(MEX: pd.DataFrame, exclude_list: list) -> Tuple[pd.DataFrame, pd.DataFrame]:
    MEX = MEX.copy()
    if "sales_rep_number" in MEX.columns:
        MEX["sales_rep_number"] = MEX["sales_rep_number"].astype(str).str.strip()
    else:
        MEX["sales_rep_number"] = ""

    removed_mex = pd.DataFrame(columns=MEX.columns)

    # remove excluded reps
    mask_rep = MEX["sales_rep_number"].isin(exclude_list)
    removed_mex = pd.concat([removed_mex, MEX.loc[mask_rep]], ignore_index=True)
    kept = MEX.loc[~mask_rep].copy()

    # move closed rows to removed
    if "merchant_status" in kept.columns:
        mask_closed = safe_lower_str(kept["merchant_status"]).eq("c")
        removed_mex = pd.concat([removed_mex, kept.loc[mask_closed]], ignore_index=True)
        kept = kept.loc[~mask_closed].copy()

    # reinstate if closed and any activity > 0
    if len(removed_mex) and "merchant_status" in removed_mex.columns:
        closed = safe_lower_str(removed_mex["merchant_status"]).eq("c")
        if closed.any():
            tmp = removed_mex.loc[closed].copy()
            # numeric activity
            for c in MEX_ACTIVITY_COLS:
                if c in tmp.columns:
                    tmp[c] = pd.to_numeric(tmp[c], errors="coerce").fillna(0)
                else:
                    tmp[c] = 0
            reinstate = (tmp[MEX_ACTIVITY_COLS].sum(axis=1) > 0)
            kept = pd.concat([kept, tmp.loc[reinstate]], ignore_index=True)
            removed_mex = pd.concat([removed_mex.loc[~closed], tmp.loc[~reinstate]], ignore_index=True)

    return kept.reset_index(drop=True), removed_mex.reset_index(drop=True)


def parse_wireless_report(WCV: pd.DataFrame) -> pd.DataFrame:
    # rename first col to a standard name
    first_col = WCV.columns[0]
    colA = "Mer + wir"
    WCV = WCV.copy()
    WCV.rename(columns={first_col: colA}, inplace=True)

    # try to find "Merchant Number" and "Account Name"
    col_map = {str(c).strip(): c for c in WCV.columns}
    merch_col = col_map.get("Merchant Number", None)
    acct_col = col_map.get("Account Name", None)

    # Extract merchant & count from colA pattern: 3515235(X)
    A = WCV[colA].astype("string")
    mid = A.str.extract(r"(\d+)")[0]
    cnt = A.str.extract(r"\((\d+)\)")[0]  # number inside parentheses

    out = pd.DataFrame({
        "Merchant Number": mid,
        "Account Name": WCV[acct_col].astype("string") if acct_col else "",
        "Wireless Count": cnt,
    })
    out = out.dropna(subset=["Merchant Number"]).drop_duplicates(subset=["Merchant Number"], keep="first").reset_index(drop=True)
    return out


# ============================================================
# LEVEL 1
# ============================================================

def run_step1(
    input_paths: Dict[str, Path],
    selected_month: str,
    selected_year: int,
    cutoff_date: pd.Timestamp,
    six_months_before: pd.Timestamp,
    output_dir: Path
) -> Dict[str, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)

    # ------------------------------------------------------------
    # B) TSYS Synoptic cleaning
    # ------------------------------------------------------------
    tsys = read_any(input_paths["synoptic_tsys"])
    to_dt(tsys, ["Date Opened", "Date Closed", "Last Deposit Date"])

    # remove if opened after cutoff
    mask_open_after = tsys["Date Opened"] > cutoff_date
    removed_tsys = tsys.loc[mask_open_after].copy()
    kept_tsys = tsys.loc[~mask_open_after].copy()

    # reopen: closed but closed date > cutoff -> set to open
    if "Status" in kept_tsys.columns and "Date Closed" in kept_tsys.columns:
        is_closed = safe_lower_str(kept_tsys["Status"]).isin(["closed", "close"])
        reopen = is_closed & (kept_tsys["Date Closed"] > cutoff_date)
        kept_tsys.loc[reopen, "Status"] = "Open"

    # remove closed + inactive (<= six_months_before) or missing last deposit
    if "Status" in kept_tsys.columns:
        is_closed = safe_lower_str(kept_tsys["Status"]).isin(["closed", "close"])
    else:
        is_closed = pd.Series(False, index=kept_tsys.index)

    last_dep = kept_tsys["Last Deposit Date"] if "Last Deposit Date" in kept_tsys.columns else pd.Series(pd.NaT, index=kept_tsys.index)
    date_closed = kept_tsys["Date Closed"] if "Date Closed" in kept_tsys.columns else pd.Series(pd.NaT, index=kept_tsys.index)

    inactive = (
        last_dep.isna() | (last_dep <= six_months_before) |
        date_closed.isna() | (date_closed <= six_months_before)
    )
    mask_remove_inactive = is_closed & inactive
    removed_tsys = pd.concat([removed_tsys, kept_tsys.loc[mask_remove_inactive]], ignore_index=True)
    kept_tsys = kept_tsys.loc[~mask_remove_inactive].copy()

    # hard remove agent ids
    if "Agent ID" in kept_tsys.columns and TSYS_HARD_REMOVE_AGENT_IDS:
        mask_hard = kept_tsys["Agent ID"].astype(str).str.upper().isin({x.upper() for x in TSYS_HARD_REMOVE_AGENT_IDS})
        removed_tsys = pd.concat([removed_tsys, kept_tsys.loc[mask_hard]], ignore_index=True)
        kept_tsys = kept_tsys.loc[~mask_hard].copy()

    # drop duplicates
    if "Merchant ID" in kept_tsys.columns:
        kept_tsys = kept_tsys.drop_duplicates(subset=["Merchant ID"], keep="first").copy()

    # ------------------------------------------------------------
    # C) Fiserv Synoptic cleaning
    # ------------------------------------------------------------
    fiserv = read_any(input_paths["synoptic_fiserv"])
    # if it's CSV like notebook skiprows=1, user can upload already-clean CSV; keep as-is.
    to_dt(fiserv, ["Open Date", "Close Date", "Last Batch Activity"])
    if "Merchant #" in fiserv.columns:
        fiserv = fiserv.drop_duplicates(subset=["Merchant #"], keep="first").copy()

    mask_open_after = fiserv["Open Date"] > cutoff_date if "Open Date" in fiserv.columns else pd.Series(False, index=fiserv.index)
    removed_fiserv = fiserv.loc[mask_open_after].copy()
    Kept_fiserv = fiserv.loc[~mask_open_after].copy()

    # reopen: close date > cutoff
    if "Merchant Status" in Kept_fiserv.columns and "Close Date" in Kept_fiserv.columns:
        is_close = safe_lower_str(Kept_fiserv["Merchant Status"]).eq("close")
        reopen = is_close & (Kept_fiserv["Close Date"] > cutoff_date)
        Kept_fiserv.loc[reopen, "Merchant Status"] = "Open"

    # remove close + batch missing/old or close date missing/old
    if "Merchant Status" in Kept_fiserv.columns:
        is_close = safe_lower_str(Kept_fiserv["Merchant Status"]).eq("close")
    else:
        is_close = pd.Series(False, index=Kept_fiserv.index)

    lba = Kept_fiserv["Last Batch Activity"] if "Last Batch Activity" in Kept_fiserv.columns else pd.Series(pd.NaT, index=Kept_fiserv.index)
    cd = Kept_fiserv["Close Date"] if "Close Date" in Kept_fiserv.columns else pd.Series(pd.NaT, index=Kept_fiserv.index)

    mask_remove_close = is_close & (lba.isna() | (lba <= six_months_before) | cd.isna() | (cd <= six_months_before))
    removed_fiserv = pd.concat([removed_fiserv, Kept_fiserv.loc[mask_remove_close]], ignore_index=True)
    Kept_fiserv = Kept_fiserv.loc[~mask_remove_close].copy()

    # hard remove agent ids
    if "Agent ID" in Kept_fiserv.columns and FISERV_HARD_REMOVE_AGENT_IDS:
        mask_hard = Kept_fiserv["Agent ID"].astype(str).str.upper().isin({x.upper() for x in FISERV_HARD_REMOVE_AGENT_IDS})
        removed_fiserv = pd.concat([removed_fiserv, Kept_fiserv.loc[mask_hard]], ignore_index=True)
        Kept_fiserv = Kept_fiserv.loc[~mask_hard].copy()

    # ------------------------------------------------------------
    # D) PASO logic
    # ------------------------------------------------------------
    paso1 = read_any(input_paths["paso_s1"])
    paso2 = read_any(input_paths["paso_s2"])
    PASO_SUM = pd.concat([paso1, paso2], ignore_index=True)
    PASO_SUM.columns = PASO_SUM.columns.astype(str).str.strip()
    if "ClosedDate" in PASO_SUM.columns:
        PASO_SUM["ClosedDate"] = pd.to_datetime(PASO_SUM["ClosedDate"], errors="coerce")

    # Keep: not closed OR closed within last 6 months window
    if "ClosedDate" in PASO_SUM.columns:
        mask_keep = PASO_SUM["ClosedDate"].isna() | (PASO_SUM["ClosedDate"] > six_months_before)
    else:
        mask_keep = pd.Series(True, index=PASO_SUM.index)

    PASO_kept = PASO_SUM.loc[mask_keep].copy()
    PASO_remove = PASO_SUM.loc[~mask_keep].copy()

    # ------------------------------------------------------------
    # E) Zoho report cleaning
    # ------------------------------------------------------------
    zoho = pd.read_excel(input_paths["zoho_report"], skiprows=6, engine="openpyxl")
    zoho = zoho.copy()
    zoho.columns = zoho.columns.astype(str).str.strip()

    # dates
    to_dt(zoho, ["Date Approved", "Date Closed"])

    # Merchant as string
    if "Merchant Number" in zoho.columns:
        zoho["Merchant Number"] = zoho["Merchant Number"].astype("string").str.strip()

    # Sales Id rules
    if "Sales Id" in zoho.columns:
        sid = zoho["Sales Id"].astype("string").str.strip()
        has_letters = sid.str.contains(r"[A-Za-z]", regex=True, na=False)
        is_numeric = sid.str.fullmatch(r"\d+", na=False)
        is_internal = sid.isin(list(INTERNAL_SALES_IDS))
        keep_sales = has_letters | (is_numeric & is_internal)
    else:
        keep_sales = pd.Series(True, index=zoho.index)

    zoho_keep = zoho.loc[keep_sales].copy()
    zoho_remove = zoho.loc[~keep_sales].copy()

    # remove if Date Approved > cutoff
    if "Date Approved" in zoho_keep.columns:
        mask_da = zoho_keep["Date Approved"] > cutoff_date
        zoho_remove = pd.concat([zoho_remove, zoho_keep.loc[mask_da]], ignore_index=True)
        zoho_keep = zoho_keep.loc[~mask_da].copy()

    # reopen logic for closed but Date Closed > cutoff
    if "Account Status" in zoho_keep.columns and "Date Closed" in zoho_keep.columns:
        is_closed = safe_lower_str(zoho_keep["Account Status"]).eq("closed")
        reopen = is_closed & (zoho_keep["Date Closed"] > cutoff_date)
        zoho_keep.loc[reopen, "Account Status"] = "Approved"

    # remove invalid statuses
    if "Account Status" in zoho_keep.columns:
        bad = safe_lower_str(zoho_keep["Account Status"]).isin(ZOHO_INVALID_STATUSES)
        zoho_remove = pd.concat([zoho_remove, zoho_keep.loc[bad]], ignore_index=True)
        zoho_keep = zoho_keep.loc[~bad].copy()

    # hard remove sales ids
    if "Sales Id" in zoho_keep.columns and ZOHO_HARD_REMOVE_SALES_IDS:
        badsid = zoho_keep["Sales Id"].astype(str).str.lower().isin({x.lower() for x in ZOHO_HARD_REMOVE_SALES_IDS})
        zoho_remove = pd.concat([zoho_remove, zoho_keep.loc[badsid]], ignore_index=True)
        zoho_keep = zoho_keep.loc[~badsid].copy()

    # ------------------------------------------------------------
    # F) Zoho ∩ (TSYS/Fiserv)
    # ------------------------------------------------------------
    zoho_keep = zoho_keep.copy()
    zoho_keep["Merchant_clean"] = clean_id_series(zoho_keep["Merchant Number"]) if "Merchant Number" in zoho_keep.columns else pd.NA

    tsys_ids = clean_id_series(kept_tsys["Merchant ID"]) if "Merchant ID" in kept_tsys.columns else pd.Series([], dtype="string")
    fiserv_ids = clean_id_series(Kept_fiserv["Merchant #"]) if "Merchant #" in Kept_fiserv.columns else pd.Series([], dtype="string")

    valid = set(tsys_ids.dropna().astype(str).tolist()) | set(fiserv_ids.dropna().astype(str).tolist())
    mask_in = zoho_keep["Merchant_clean"].astype(str).isin(valid)
    zoho_final_kept = zoho_keep.loc[mask_in].copy()
    zoho_final_remove = pd.concat([zoho_remove, zoho_keep.loc[~mask_in]], ignore_index=True)

    # remove agent ids list IS20..IS24 etc
    if "Sales Id" in zoho_final_kept.columns and ZOHO_REMOVE_AGENT_IDS_FINAL:
        rm = zoho_final_kept["Sales Id"].astype(str).str.upper().isin({x.upper() for x in ZOHO_REMOVE_AGENT_IDS_FINAL})
        zoho_final_remove = pd.concat([zoho_final_remove, zoho_final_kept.loc[rm]], ignore_index=True)
        zoho_final_kept = zoho_final_kept.loc[~rm].copy()

    # ------------------------------------------------------------
    # G) Monthly Minimum & Annual PCI
    # ------------------------------------------------------------
    zoho_final_kept = zoho_final_kept.copy()
    zoho_final_kept["Recurring Fee Code"] = 2
    zoho_final_kept["Step 1"] = ""

    ren = {
        "Annual PCI Fee Month to Charge": "Recurring Fee Month",
        "Monthly Minimum MPA": "Monthly Minimum",
    }
    zoho_final_kept = zoho_final_kept.rename(columns={k: v for k, v in ren.items() if k in zoho_final_kept.columns})

    # PCI Count
    if "Recurring Fee Month" in zoho_final_kept.columns:
        zoho_final_kept["PCI Count"] = (
            zoho_final_kept["Recurring Fee Month"].astype(str).str.strip()
            == str(selected_month).strip()
        ).astype(int)
    else:
        zoho_final_kept["PCI Count"] = 0

    # Split by Processor
    if "Processor" in zoho_final_kept.columns:
        Zoho_keep_Fiserv = zoho_final_kept.loc[safe_lower_str(zoho_final_kept["Processor"]).str.contains("fiserv", na=False)].copy()
        Zoho_keep_TSYS = zoho_final_kept.loc[safe_lower_str(zoho_final_kept["Processor"]).str.contains("tsys", na=False)].copy()
    else:
        Zoho_keep_Fiserv = zoho_final_kept.copy()
        Zoho_keep_TSYS = zoho_final_kept.copy()

    # MEX cleaning
    MEX = read_any(input_paths["mex"])
    kept_mex, removed_mex = mex_clean(MEX, MEX_EXCLUDE_SALES_REP_LIST_STEP1)

    # Populate Step1 for TSYS using MEX revenue
    if "merchant_id" in kept_mex.columns:
        for c in MEX_STEP1_REV_COLS:
            if c in kept_mex.columns:
                kept_mex[c] = pd.to_numeric(kept_mex[c], errors="coerce").fillna(0)
            else:
                kept_mex[c] = 0

        kept_mex["_step1_row"] = kept_mex[MEX_STEP1_REV_COLS].sum(axis=1)
        step1_map = kept_mex.groupby("merchant_id")["_step1_row"].sum()

        if "Merchant Number" in Zoho_keep_TSYS.columns:
            key = clean_id_series(Zoho_keep_TSYS["Merchant Number"])
            Zoho_keep_TSYS["Step 1"] = key.map(step1_map).fillna(0)
        kept_mex = kept_mex.drop(columns=["_step1_row"], errors="ignore")

    # Export standalone MEX output (step1 output)
    MEX2 = read_any(input_paths["mex"])
    kept_mex_77, _ = mex_clean(MEX2, MEX_EXCLUDE_SALES_REP_LIST_OUTPUT)

    # ------------------------------------------------------------
    # H) Valor + Wireless
    # ------------------------------------------------------------
    Valor = pd.read_excel(input_paths["valor"], engine="openpyxl")
    Valor = Valor.copy()
    Valor.columns = Valor.columns.astype(str).str.strip()

    # MID1_clean
    if "MID1" in Valor.columns:
        Valor["MID1_clean"] = clean_id_series(Valor["MID1"])
    else:
        Valor["MID1_clean"] = pd.NA

    WCV = pd.read_excel(input_paths["wireless_report"], skiprows=6, engine="openpyxl")
    result = parse_wireless_report(WCV)

    # Add AJ column "Wireless count" using lookup on Valor column L (index 11)
    if Valor.shape[1] > 11:
        L_col_name = Valor.columns[11]
        Valor["_L_clean"] = digits_only(Valor[L_col_name])
        wireless_lookup = (
            result[["Merchant Number", "Wireless Count"]]
            .dropna(subset=["Merchant Number"])
            .drop_duplicates(subset=["Merchant Number"], keep="first")
            .set_index("Merchant Number")["Wireless Count"]
        )
        Valor["Wireless count"] = Valor["_L_clean"].map(wireless_lookup)
        Valor.drop(columns=["_L_clean"], inplace=True, errors="ignore")

        # insert into AJ (index 35) if possible
        aj_pos = 35
        if "Wireless count" in Valor.columns:
            col = Valor.pop("Wireless count")
            if aj_pos <= len(Valor.columns):
                Valor.insert(aj_pos, "Wireless count", col)
            else:
                Valor["Wireless count"] = col

    # ------------------------------------------------------------
    # OUTPUTS — Level 1 requested
    # ------------------------------------------------------------
    mex_csv = output_dir / "kept_mex_77.csv"
    kept_mex_77.to_csv(mex_csv, index=False)

    paso_csv = output_dir / "PASO.csv"
    PASO_kept.to_csv(paso_csv, index=False)

    monthly_min_no_step1_xlsx = output_dir / "Monthyly min and anual PCI without Step1.xlsx"
    with pd.ExcelWriter(monthly_min_no_step1_xlsx, engine="openpyxl") as writer:
        Zoho_keep_Fiserv.to_excel(writer, sheet_name="Fiserv", index=False)
        pd.DataFrame().to_excel(writer, sheet_name="Step1", index=False)
        Zoho_keep_TSYS.to_excel(writer, sheet_name="TSYS", index=False)
        kept_mex.to_excel(writer, sheet_name="MEX", index=False)

    valor_level1_xlsx = output_dir / "Valor_1ST_level_Output.xlsx"
    with pd.ExcelWriter(valor_level1_xlsx, engine="openpyxl") as writer:
        Valor.drop(columns=["MID1_clean"], errors="ignore").to_excel(writer, sheet_name="ISO Report", index=False)
        result.to_excel(writer, sheet_name="Wireless Count", index=False)

    return {
        "mex_csv": mex_csv,
        "paso_csv": paso_csv,
        "monthly_min_no_step1_xlsx": monthly_min_no_step1_xlsx,
        "valor_level1_xlsx": valor_level1_xlsx,
    }


# ============================================================
# LEVEL 2
# ============================================================

def run_step2(
    input_paths: Dict[str, Path],
    output_dir: Path
) -> Dict[str, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)

    mm_path = input_paths["monthly_min_step1"]
    val_path = input_paths["valor_step1"]

    # ------------------------------------------------------------
    # I) Monthly min with Step1 (ACA mapping)
    # ------------------------------------------------------------
    xls = pd.ExcelFile(mm_path, engine="openpyxl")
    sheet_to_use = "Step1" if "Step1" in xls.sheet_names else xls.sheet_names[0]
    step1_df = pd.read_excel(mm_path, sheet_name=sheet_to_use, engine="openpyxl")

    # read existing tabs from the Step1 workbook if present
    Zoho_keep_Fiserv = pd.read_excel(mm_path, sheet_name="Fiserv", engine="openpyxl") if "Fiserv" in xls.sheet_names else pd.DataFrame()
    Zoho_keep_TSYS = pd.read_excel(mm_path, sheet_name="TSYS", engine="openpyxl") if "TSYS" in xls.sheet_names else pd.DataFrame()
    kept_mex = pd.read_excel(mm_path, sheet_name="MEX", engine="openpyxl") if "MEX" in xls.sheet_names else pd.DataFrame()

    # build lookup MerchantNumber -> ACA Income Amount
    step1_df.columns = step1_df.columns.astype(str).str.strip()
    if {"MerchantNumber", "ACA Income Amount"}.issubset(step1_df.columns) and "Merchant Number" in Zoho_keep_Fiserv.columns:
        lookup = (
            step1_df[["MerchantNumber", "ACA Income Amount"]]
            .dropna(subset=["MerchantNumber"])
            .drop_duplicates(subset=["MerchantNumber"], keep="first")
            .set_index(step1_df["MerchantNumber"].astype("string").str.strip())["ACA Income Amount"]
        )

        Zoho_keep_Fiserv.columns = Zoho_keep_Fiserv.columns.astype(str).str.strip()
        Zoho_keep_Fiserv["Merchant Number"] = Zoho_keep_Fiserv["Merchant Number"].astype("string").str.strip()
        Zoho_keep_Fiserv["Step 1"] = Zoho_keep_Fiserv["Merchant Number"].map(lookup).fillna(0)

    # Output workbook Mu.xlsx
    mu_xlsx = output_dir / "Mu.xlsx"
    with pd.ExcelWriter(mu_xlsx, engine="openpyxl") as writer:
        Zoho_keep_Fiserv.to_excel(writer, sheet_name="Fiserv", index=False)
        step1_df.to_excel(writer, sheet_name="Step1", index=False)
        Zoho_keep_TSYS.to_excel(writer, sheet_name="TSYS", index=False)
        kept_mex.to_excel(writer, sheet_name="MEX", index=False)

    # ------------------------------------------------------------
    # J) Valor Final (4 tabs)
    # ------------------------------------------------------------
    vxls = pd.ExcelFile(val_path, engine="openpyxl")

    # valor_residuals: use "Valor" sheet if exists else first sheet
    if "Valor" in vxls.sheet_names:
        valor_residuals = pd.read_excel(val_path, sheet_name="Valor", engine="openpyxl")
    else:
        valor_residuals = pd.read_excel(val_path, sheet_name=vxls.sheet_names[0], engine="openpyxl")

    # fiserv tab: use sheet if present else empty
    valor_fiserv_paso_kept = pd.read_excel(val_path, sheet_name="Fiserv", engine="openpyxl") if "Fiserv" in vxls.sheet_names else pd.DataFrame()

    # asf tab: use sheet if present else empty
    ASF = pd.read_excel(val_path, sheet_name="ASF", engine="openpyxl") if "ASF" in vxls.sheet_names else pd.DataFrame()

    valor_final_xlsx = output_dir / "Valor_Final.xlsx"
    with pd.ExcelWriter(valor_final_xlsx, engine="openpyxl") as writer:
        valor_residuals.to_excel(writer, sheet_name="Valor", index=False)
        valor_fiserv_paso_kept.to_excel(writer, sheet_name="Fiserv", index=False)
        kept_mex.to_excel(writer, sheet_name="TSYS", index=False)
        ASF.drop(columns=["MID1_clean"], errors="ignore").astype(str).to_excel(writer, sheet_name="ASF", index=False)

    return {
        "mu_xlsx": mu_xlsx,
        "valor_final_xlsx": valor_final_xlsx,
    }
