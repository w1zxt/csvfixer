from __future__ import annotations

import json
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

from csvfixer.core import CleanOptions, process_file


st.set_page_config(page_title="CSVFixer", page_icon="🧹", layout="wide")
st.title("CSVFixer")
st.caption("Clean CSV and Excel files locally. This local app does not upload files to a third-party service.")

uploaded = st.file_uploader("Choose a CSV or XLSX file", type=["csv", "xlsx"])
left, right = st.columns(2)
with left:
    trim_cells = st.checkbox("Trim whitespace", value=True)
    drop_empty = st.checkbox("Remove blank rows", value=True)
with right:
    deduplicate = st.checkbox("Remove exact duplicates", value=True)
    normalize = st.checkbox("Normalize column names", value=True)

if uploaded:
    suffix = Path(uploaded.name).suffix.lower()
    with tempfile.TemporaryDirectory() as temp_dir:
        source = Path(temp_dir) / f"input{suffix}"
        target = Path(temp_dir) / f"cleaned{suffix}"
        source.write_bytes(uploaded.getvalue())
        try:
            report, _, rows = process_file(
                source,
                target,
                CleanOptions(
                    trim_cells=trim_cells,
                    normalize_headers=normalize,
                    drop_empty_rows=drop_empty,
                    deduplicate=deduplicate,
                ),
                force=True,
            )
            st.subheader("Cleaned preview")
            st.dataframe(pd.DataFrame(rows[1:], columns=rows[0]), use_container_width=True)
            metrics = st.columns(4)
            metrics[0].metric("Rows kept", report.output_rows)
            metrics[1].metric("Duplicates removed", report.removed_duplicates)
            metrics[2].metric("Blank rows removed", report.removed_empty_rows)
            metrics[3].metric("Cells trimmed", report.trimmed_cells)
            st.download_button(
                "Download cleaned file",
                data=target.read_bytes(),
                file_name=f"{Path(uploaded.name).stem}.cleaned{suffix}",
                mime="text/csv" if suffix == ".csv" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            st.download_button(
                "Download JSON report",
                data=json.dumps(report.to_dict(), ensure_ascii=False, indent=2),
                file_name="csvfixer-report.json",
                mime="application/json",
            )
        except Exception as exc:
            st.error(f"Could not process this file: {exc}")
else:
    st.info("Upload a CSV or XLSX file to see a cleaned preview and download the result.")
