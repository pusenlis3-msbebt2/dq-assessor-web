import io
import json
import os
import re
from typing import Any, Dict, List, Optional

import pandas as pd
import streamlit as st

from dq_core import DQEngine, humanize_pct, safe_filename

st.set_page_config(page_title="DQ Assessment Tools 2.0 (Web)", layout="wide")
st.title("DQ Assessment Tools - Version 2.0 - Web")

if "df" not in st.session_state:
    st.session_state.df = pd.DataFrame()
if "file_kind" not in st.session_state:
    st.session_state.file_kind = None  # 'excel' or 'text'
if "sheets" not in st.session_state:
    st.session_state.sheets = []
if "selected_sheet" not in st.session_state:
    st.session_state.selected_sheet = None
if "attr_config" not in st.session_state:
    st.session_state.attr_config = {}  # col -> {completeness, uniqueness, validity, rule}
if "preview_columns" not in st.session_state:
    st.session_state.preview_columns = []
if "weights" not in st.session_state:
    st.session_state.weights = {"completeness": "", "uniqueness": "", "validity": "", "use_custom": False}


def load_table(file: Any) -> None:
    name = file.name if hasattr(file, "name") else "uploaded"
    ext = os.path.splitext(name)[1].lower()
    st.session_state.file_kind = None
    if ext in [".xlsx", ".xlsm", ".xls"]:
        xls = pd.ExcelFile(file)
        st.session_state.sheets = xls.sheet_names
        st.session_state.selected_sheet = st.session_state.sheets[0] if st.session_state.sheets else None
        if st.session_state.selected_sheet:
            df = pd.read_excel(file, sheet_name=st.session_state.selected_sheet, dtype=object)
        else:
            df = pd.DataFrame()
        st.session_state.file_kind = "excel"
        st.session_state.df = df
    elif ext in [".csv", ".tsv", ".txt"]:
        read_kwargs = {"dtype": object}
        if ext == ".tsv":
            read_kwargs.update({"sep": "\t"})
            df = pd.read_csv(file, **read_kwargs)
        else:
            try:
                df = pd.read_csv(file, sep=None, engine="python", **read_kwargs)
            except Exception:
                df = pd.read_csv(file, **read_kwargs)
        st.session_state.file_kind = "text"
        st.session_state.sheets = []
        st.session_state.selected_sheet = None
        st.session_state.df = df
    else:
        st.error(f"Unsupported file type: {ext}")
        return
    st.session_state.preview_columns = list(st.session_state.df.columns)
    st.session_state.attr_config = {
        col: {"completeness": True, "uniqueness": False, "validity": False, "rule": None}
        for col in st.session_state.df.columns
    }


with st.sidebar:
    st.header("1) Upload File")
    up = st.file_uploader("Upload .xlsx/.xls/.csv/.tsv/.txt", type=["xlsx", "xlsm", "xls", "csv", "tsv", "txt"])
    if up is not None:
        load_table(up)
    if st.session_state.file_kind == "excel" and st.session_state.sheets:
        st.session_state.selected_sheet = st.selectbox("Sheet", st.session_state.sheets, index=max(0, st.session_state.sheets.index(st.session_state.selected_sheet) if st.session_state.selected_sheet in st.session_state.sheets else 0))
        # Re-read selected sheet if changed
        if up is not None and st.session_state.selected_sheet:
            up.seek(0)
            st.session_state.df = pd.read_excel(up, sheet_name=st.session_state.selected_sheet, dtype=object)
            st.session_state.preview_columns = list(st.session_state.df.columns)

    st.header("2) Row Filter (Optional)")
    row_filter_val = None
    if not st.session_state.df.empty:
        first_col = st.session_state.df.columns[0]
        values = ["(All)"] + sorted(st.session_state.df[first_col].dropna().astype(str).unique().tolist())
        row_filter_val = st.selectbox("Filter by first column value", values, index=0)

    st.header("3) Display Options")
    n_attr = st.number_input("Displayed attributes (limit)", min_value=1, value=min(10, len(st.session_state.preview_columns) if st.session_state.preview_columns else 10))
    n_rows = st.number_input("Displayed rows (limit)", min_value=1, value=200)

st.subheader("Preview")
if not st.session_state.df.empty:
    df = st.session_state.df.copy()
    if row_filter_val and row_filter_val != "(All)":
        first_col = df.columns[0]
        df = df[df[first_col].astype(str) == row_filter_val]

    # Column order and selection
    col1, col2 = st.columns([1, 1])
    with col1:
        order_mode = st.selectbox("Order columns", ["Excel Base", "Alphabetic Base", "Click Base"], index=0)
        if order_mode == "Excel Base":
            st.session_state.preview_columns = list(st.session_state.df.columns)
        elif order_mode == "Alphabetic Base":
            st.session_state.preview_columns = sorted(list(st.session_state.df.columns))
        # Click Base: keep as is
    with col2:
        sel_cols = st.multiselect("Selected attributes", options=list(st.session_state.df.columns), default=st.session_state.preview_columns)
        st.session_state.preview_columns = sel_cols

    display_cols = st.session_state.preview_columns[: int(n_attr)] if st.session_state.preview_columns else list(df.columns)[: int(n_attr)]

    st.dataframe(df[display_cols].head(int(n_rows)), use_container_width=True)
    st.caption(f"Preview showing up to {min(len(df), int(n_rows))} rows and {len(display_cols)} cols.")

    st.subheader("Attribute Configuration")
    for col in st.session_state.preview_columns:
        cfg = st.session_state.attr_config.get(col) or {"completeness": True, "uniqueness": False, "validity": False, "rule": None}
        with st.expander(f"Configure: {col}"):
            c1, c2, c3 = st.columns(3)
            with c1:
                cfg["completeness"] = st.checkbox("Completeness", value=cfg.get("completeness", True), key=f"cmp_{col}")
            with c2:
                cfg["uniqueness"] = st.checkbox("Uniqueness", value=cfg.get("uniqueness", False), key=f"uniq_{col}")
            with c3:
                cfg["validity"] = st.checkbox("Validity", value=cfg.get("validity", False), key=f"val_{col}")

            if cfg.get("validity"):
                rule_type = st.selectbox("Rule type", ["regex", "list"], key=f"rule_type_{col}")
                if rule_type == "regex":
                    pattern = st.text_input("Regex pattern (fullmatch)", value=(cfg.get("rule", {}) or {}).get("value", ""), key=f"rule_regex_{col}")
                    cfg["rule"] = {"type": "regex", "value": pattern}
                else:
                    allowed_str = st.text_area("Allowed values (one per line)", value="\n".join((cfg.get("rule", {}) or {}).get("value", [])), key=f"rule_list_{col}")
                    allowed = [x.strip() for x in allowed_str.splitlines() if x.strip() != ""]
                    cfg["rule"] = {"type": "list", "value": allowed}
            else:
                cfg["rule"] = None

            st.session_state.attr_config[col] = cfg

    st.subheader("Analysis & DQ Score")
    wcol1, wcol2, wcol3, wcol4 = st.columns(4)
    with wcol1:
        use_custom = st.checkbox("Use custom weights (0.00 - 1.00)", value=st.session_state.weights.get("use_custom", False))
    with wcol2:
        w_comp = st.text_input("Weight Completeness", value=str(st.session_state.weights.get("completeness", "")))
    with wcol3:
        w_uniq = st.text_input("Weight Uniqueness", value=str(st.session_state.weights.get("uniqueness", "")))
    with wcol4:
        w_valid = st.text_input("Weight Validity", value=str(st.session_state.weights.get("validity", "")))

    st.session_state.weights.update({
        "use_custom": use_custom,
        "completeness": w_comp,
        "uniqueness": w_uniq,
        "validity": w_valid,
    })

    def _parse_weight(val: str) -> Optional[float]:
        try:
            if val is None:
                return None
            txt = str(val).strip()
            if txt == "":
                return None
            f = float(txt)
            if f < 0 or f > 1:
                return None
            return f
        except Exception:
            return None

    run = st.button("Run DQ Score")

    if run:
        result_rows: List[Dict[str, Any]] = []
        # Determine active dimensions based on selection
        active = {"completeness": False, "uniqueness": False, "validity": False}
        for col in st.session_state.preview_columns:
            cfg = st.session_state.attr_config.get(col, {})
            for k in active.keys():
                active[k] = active[k] or bool(cfg.get(k))

        wc = _parse_weight(st.session_state.weights.get("completeness"))
        wu = _parse_weight(st.session_state.weights.get("uniqueness"))
        wv = _parse_weight(st.session_state.weights.get("validity"))

        if st.session_state.weights.get("use_custom"):
            # validate weights
            # Missing weights for inactive dimensions are allowed (treated as 0)
            wc = wc if active["completeness"] else 0.0
            wu = wu if active["uniqueness"] else 0.0
            wv = wv if active["validity"] else 0.0
            if wc is None or wu is None or wv is None:
                st.error("Error. Please check your entries again! (weights)")
                st.stop()
            if abs((wc + wu + wv) - 1.0) > 1e-6:
                st.error("Error. Please check your entries again! (weights must total 1.00)")
                st.stop()
        else:
            # default even weights across active dims
            num_active = sum(1 for k in active if active[k])
            wc = wu = wv = 0.0
            if num_active > 0:
                base = 1.0 / num_active
                wc = base if active["completeness"] else 0.0
                wu = base if active["uniqueness"] else 0.0
                wv = base if active["validity"] else 0.0

        # Apply row filter
        df_calc = df.copy()

        for col in st.session_state.preview_columns:
            ser = df_calc[col] if col in df_calc.columns else pd.Series([], dtype=object)
            cfg = st.session_state.attr_config.get(col, {})
            comp = DQEngine.completeness(ser) if cfg.get("completeness") else None
            uniq = DQEngine.uniqueness(ser) if cfg.get("uniqueness") else None
            val_valid = None
            if cfg.get("validity"):
                rule = cfg.get("rule")
                val_valid = DQEngine.validity(ser, rule)

            score = 0.0
            denom = 0.0
            if comp is not None:
                score += wc * comp
                denom += wc
            if uniq is not None:
                score += wu * uniq
                denom += wu
            if val_valid is not None:
                score += wv * val_valid
                denom += wv
            if denom == 0:
                final_score = 0.0
            else:
                final_score = score / 1.0  # since weights sum to 1 across active dims

            result_rows.append({
                "Attribute": col,
                "Completeness": humanize_pct(comp) if comp is not None else "-",
                "Uniqueness": humanize_pct(uniq) if uniq is not None else "-",
                "Validity": humanize_pct(val_valid) if val_valid is not None else "-",
                "Score": humanize_pct(final_score),
            })

        result_df = pd.DataFrame(result_rows)
        st.success("DQ Score calculated.")
        st.dataframe(result_df, use_container_width=True)

        # Download results
        csv_buf = io.StringIO()
        result_df.to_csv(csv_buf, index=False)
        st.download_button("Download CSV", csv_buf.getvalue(), file_name="dq_result.csv", mime="text/csv")

else:
    st.info("Upload a file to start analysis.")
