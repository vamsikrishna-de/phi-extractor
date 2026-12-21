import io
import json
import tempfile
from pathlib import Path

import streamlit as st

from extractor import process, write_excel

st.title("Offline PDF data extractor")
config = json.loads(Path("config.json").read_text())
st.caption(f"Field: {config['field_name']}. Files are processed on the machine running this app.")

uploads = st.file_uploader("Choose PDF files", type="pdf", accept_multiple_files=True)

if st.button("Extract", disabled=not uploads):
    rows, bar = [], st.progress(0.0)
    with tempfile.TemporaryDirectory() as folder:  # deleted when done
        for number, upload in enumerate(uploads, start=1):
            path = Path(folder) / Path(upload.name).name
            path.write_bytes(upload.getvalue())
            try:
                row = process(path, config)
            except Exception as error:
                row = {"file": path.name, "value": "", "page": "", "method": "", "confidence": "",
                       "needs_review": "YES", "reason": f"could not process: {type(error).__name__}"}
            rows.append(row)
            bar.progress(number / len(uploads))

    total, review = st.columns(2)
    total.metric("Documents", len(rows))
    review.metric("Needs review", sum(r["needs_review"] == "YES" for r in rows))
    st.dataframe([{k: str(v) for k, v in r.items()} for r in rows], hide_index=True)

    excel = io.BytesIO()
    write_excel(rows, config["field_name"], excel)
    st.download_button("Download Excel", excel.getvalue(), "results.xlsx", on_click="ignore")
