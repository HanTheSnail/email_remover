import io
import zipfile

import pandas as pd
import streamlit as st


def _to_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Streamlit UI
# ---------------------------------------------------------------------------

st.set_page_config(page_title="Data Tools", layout="wide")

tab_remove, tab_time = st.tabs(["User Reference Remover", "Time Started Merger"])

# ===========================================================================
# TAB 1 — User Reference Remover (original)
# ===========================================================================
with tab_remove:
    st.title("User Reference Remover")
    st.caption("Upload a CSV with user references to remove, then upload your Excel data files. "
               "Any rows whose user reference matches the removal list will be stripped out.")

    with st.sidebar:
        st.header("1 - Removal List")
        removal_file = st.file_uploader("Upload removal CSV", type=["csv"], key="removal")

        removal_refs: set[str] = set()
        removal_col: str | None = None

        if removal_file is not None:
            removal_df = pd.read_csv(removal_file)
            removal_col = st.selectbox(
                "Select the user-reference column",
                options=removal_df.columns.tolist(),
                key="removal_col",
            )
            if removal_col:
                removal_refs = set(
                    removal_df[removal_col]
                    .dropna()
                    .astype(str)
                    .str.strip()
                    .str.lower()
                )
                st.success(f"{len(removal_refs):,} unique user references loaded")

    st.header("2 - Data Files")
    uploaded_files = st.file_uploader(
        "Upload Excel files (.xlsx)", type=["xlsx"],
        accept_multiple_files=True, key="data_files",
    )

    col_choices: dict[str, str] = {}

    if uploaded_files:
        for uf in uploaded_files:
            preview = pd.read_excel(uf, nrows=0, engine="openpyxl")
            col_choices[uf.name] = st.selectbox(
                f"User-reference column for **{uf.name}**",
                options=preview.columns.tolist(),
                key=f"col_{uf.name}",
            )

    st.header("3 - Process")

    can_process = (
        len(removal_refs) > 0
        and uploaded_files
        and all(col_choices.get(uf.name) for uf in uploaded_files)
    )

    if not can_process:
        st.info("Upload a removal CSV (sidebar) and at least one Excel file above, "
                "then pick the user-reference columns to enable processing.")

    if can_process and st.button("Process files", type="primary", key="btn_remove"):
        all_removed: list[pd.DataFrame] = []
        cleaned_files: dict[str, bytes] = {}
        status = st.empty()
        progress = st.progress(0, text="Starting...")
        n_files = len(uploaded_files)

        for idx, uf in enumerate(uploaded_files):
            file_base = idx / n_files
            file_slice = 1 / n_files

            status.info(f"**[{idx+1}/{n_files}] {uf.name}** — reading file...")
            progress.progress(file_base, text=f"File {idx+1}/{n_files}")
            uf.seek(0)
            df = pd.read_excel(uf, engine="openpyxl")
            ref_col = col_choices[uf.name]
            total_rows = len(df)

            status.info(f"**[{idx+1}/{n_files}] {uf.name}** — {total_rows:,} rows loaded. Matching user references...")
            progress.progress(file_base + file_slice * 0.5)

            normalised = df[ref_col].fillna("").astype(str).str.strip().str.lower()
            match_mask = normalised.isin(removal_refs)

            status.info(f"**[{idx+1}/{n_files}] {uf.name}** — building cleaned file...")
            progress.progress(file_base + file_slice * 0.8)

            removed = df[match_mask].copy()
            removed["_source_file"] = uf.name
            all_removed.append(removed)

            cleaned = df[~match_mask]

            st.subheader(uf.name)
            col1, col2 = st.columns(2)
            col1.metric("Original rows", f"{total_rows:,}")
            col2.metric("Rows removed", f"{int(match_mask.sum()):,}")
            st.write(f"**Rows remaining after cleaning:** {len(cleaned):,}")

            cleaned_bytes = _to_excel_bytes(cleaned)
            cleaned_files[uf.name] = cleaned_bytes

            st.download_button(
                label=f"Download cleaned {uf.name}",
                data=cleaned_bytes,
                file_name=f"cleaned_{uf.name}",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_{uf.name}",
            )

            progress.progress(file_base + file_slice)

        progress.progress(1.0, text="Done!")
        status.success(f"All {n_files} file(s) processed.")

        if n_files > 1 and cleaned_files:
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for name, data in cleaned_files.items():
                    zf.writestr(f"cleaned_{name}", data)
            st.divider()
            st.download_button(
                label="Download all cleaned files (.zip)",
                data=zip_buf.getvalue(),
                file_name="cleaned_files.zip",
                mime="application/zip",
                key="dl_all_zip",
            )

        if all_removed:
            removal_log = pd.concat(all_removed, ignore_index=True)
            st.header("Removal Log")
            st.write(f"**Total rows removed across all files:** {len(removal_log):,}")
            st.dataframe(removal_log.head(200), use_container_width=True)
            st.download_button(
                label="Download full removal log (CSV)",
                data=removal_log.to_csv(index=False).encode("utf-8"),
                file_name="removal_log.csv",
                mime="text/csv",
                key="dl_removal_log",
            )
        else:
            st.success("No rows were removed from any file.")

# ===========================================================================
# TAB 2 — Time Started Merger
# ===========================================================================
with tab_time:
    st.title("Time Started Merger")
    st.caption(
        "Upload Excel sheets that contain user references and 'time started' data, "
        "then upload your data files. The tool will match on user reference and add "
        "a **Time Started** column to each data file."
    )

    # ---- Step 1: lookup files with time-started data ----------------------
    st.header("1 - Time Started Lookup Data")
    ts_lookup_files = st.file_uploader(
        "Upload Excel files (.xlsx) containing user references & time started data",
        type=["xlsx"],
        accept_multiple_files=True,
        key="ts_lookup_files",
    )

    ts_lookup_ref_col: str | None = None
    ts_lookup_val_col: str | None = None
    ts_lookup_df: pd.DataFrame | None = None

    if ts_lookup_files:
        first_preview = pd.read_excel(ts_lookup_files[0], nrows=5, engine="openpyxl")
        cols = first_preview.columns.tolist()

        c1, c2 = st.columns(2)
        with c1:
            ts_lookup_ref_col = st.selectbox(
                "User-reference column (in lookup files)",
                options=cols,
                index=0,
                key="ts_lookup_ref_col",
            )
        with c2:
            ts_lookup_val_col = st.selectbox(
                "Time Started column (in lookup files)",
                options=cols,
                index=min(1, len(cols) - 1),
                key="ts_lookup_val_col",
            )

        if ts_lookup_ref_col and ts_lookup_val_col:
            parts: list[pd.DataFrame] = []
            for lf in ts_lookup_files:
                lf.seek(0)
                part = pd.read_excel(lf, engine="openpyxl")
                parts.append(part[[ts_lookup_ref_col, ts_lookup_val_col]])
            ts_lookup_df = pd.concat(parts, ignore_index=True)
            ts_lookup_df["_ref_norm"] = (
                ts_lookup_df[ts_lookup_ref_col]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.lower()
            )
            ts_lookup_df = ts_lookup_df.drop_duplicates(subset="_ref_norm", keep="first")
            st.success(f"{len(ts_lookup_df):,} unique user references loaded from {len(ts_lookup_files)} file(s)")

    # ---- Step 2: data files -----------------------------------------------
    st.header("2 - Data Files")
    ts_data_files = st.file_uploader(
        "Upload Excel files (.xlsx) to enrich",
        type=["xlsx"],
        accept_multiple_files=True,
        key="ts_data_files",
    )

    ts_col_choices: dict[str, str] = {}

    if ts_data_files:
        for uf in ts_data_files:
            preview = pd.read_excel(uf, nrows=0, engine="openpyxl")
            ts_col_choices[uf.name] = st.selectbox(
                f"User-reference column for **{uf.name}**",
                options=preview.columns.tolist(),
                key=f"ts_col_{uf.name}",
            )

    # ---- Step 3: process --------------------------------------------------
    st.header("3 - Process")

    ts_can_process = (
        ts_lookup_df is not None
        and len(ts_lookup_df) > 0
        and ts_data_files
        and all(ts_col_choices.get(uf.name) for uf in ts_data_files)
    )

    if not ts_can_process:
        missing = []
        if ts_lookup_df is None or (ts_lookup_df is not None and len(ts_lookup_df) == 0):
            missing.append("Lookup files not loaded (upload files and select columns above)")
        if not ts_data_files:
            missing.append("No data files uploaded")
        elif not all(ts_col_choices.get(uf.name) for uf in ts_data_files):
            missing.append("User-reference column not selected for all data files")
        if missing:
            st.warning("Cannot process yet:\n" + "\n".join(f"- {m}" for m in missing))
        else:
            st.info("Upload lookup file(s) with time-started data and at least one data file, "
                    "then pick the columns to enable processing.")

    if ts_can_process and st.button("Process files", type="primary", key="btn_time"):
        enriched_files: dict[str, bytes] = {}
        file_summaries: list[dict] = []
        status = st.empty()
        progress = st.progress(0, text="Starting...")
        n_files = len(ts_data_files)

        ref_to_time = dict(
            zip(ts_lookup_df["_ref_norm"], ts_lookup_df[ts_lookup_val_col])
        )

        for idx, uf in enumerate(ts_data_files):
            file_base = idx / n_files
            file_slice = 1 / n_files

            status.info(f"**[{idx+1}/{n_files}] {uf.name}** — reading file...")
            progress.progress(file_base, text=f"File {idx+1}/{n_files}")
            uf.seek(0)
            df = pd.read_excel(uf, engine="openpyxl")
            ref_col = ts_col_choices[uf.name]
            total_rows = len(df)

            status.info(f"**[{idx+1}/{n_files}] {uf.name}** — {total_rows:,} rows loaded. Matching user references...")
            progress.progress(file_base + file_slice * 0.5)

            normalised = df[ref_col].fillna("").astype(str).str.strip().str.lower()
            time_values = normalised.map(ref_to_time)
            matched = normalised.isin(ref_to_time).sum()
            unmatched = total_rows - int(matched)

            if "Time Started" in df.columns:
                df["Time Started"] = time_values
            else:
                df.insert(1, "Time Started", time_values)

            file_summaries.append({
                "File": uf.name,
                "Total Rows": total_rows,
                "Matched": int(matched),
                "Missing": unmatched,
            })

            status.info(f"**[{idx+1}/{n_files}] {uf.name}** — building enriched file...")
            progress.progress(file_base + file_slice * 0.8)

            st.subheader(uf.name)
            col1, col2, col3 = st.columns(3)
            col1.metric("Total rows", f"{total_rows:,}")
            col2.metric("Matched", f"{int(matched):,}")
            col3.metric("Missing", f"{unmatched:,}")

            enriched_bytes = _to_excel_bytes(df)
            enriched_files[uf.name] = enriched_bytes

            st.download_button(
                label=f"Download enriched {uf.name}",
                data=enriched_bytes,
                file_name=f"enriched_{uf.name}",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"ts_dl_{uf.name}",
            )

            progress.progress(file_base + file_slice)

        progress.progress(1.0, text="Done!")
        status.success(f"All {n_files} file(s) processed.")

        st.divider()
        st.header("Missing Data Summary")
        summary_df = pd.DataFrame(file_summaries)
        total_missing = summary_df["Missing"].sum()
        if total_missing > 0:
            st.warning(f"**{total_missing:,} rows across all files had no matching Time Started.**")
        else:
            st.success("All rows matched successfully -- no missing data.")
        st.dataframe(summary_df, use_container_width=True, hide_index=True)
        st.download_button(
            label="Download missing data summary (CSV)",
            data=summary_df.to_csv(index=False).encode("utf-8"),
            file_name="missing_data_summary.csv",
            mime="text/csv",
            key="ts_dl_summary",
        )

        if n_files > 1 and enriched_files:
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for name, data in enriched_files.items():
                    zf.writestr(f"enriched_{name}", data)
            st.divider()
            st.download_button(
                label="Download all enriched files (.zip)",
                data=zip_buf.getvalue(),
                file_name="enriched_files.zip",
                mime="application/zip",
                key="ts_dl_all_zip",
            )
