import os
import tempfile
import duckdb
import streamlit as st

st.set_page_config(page_title="TXT to Parquet Converter", page_icon="📦")
st.title("📦 TXT to Apache Parquet Converter")
st.write("Compresses fixed-width or delimited `.txt` files into `.parquet` without altering any characters.")

file_mode = st.radio(
    "How is your TXT file structured?",
    options=[
        "Fixed-Width / Single Line per Record (Recommended for your file)",
        "Delimited (CSV / TSV / Pipe)",
    ],
)

delimiter_option = None
if file_mode == "Delimited (CSV / TSV / Pipe)":
    delimiter_option = st.selectbox(
        "Select Delimiter",
        options=["Auto-detect", "Comma (,)", "Tab (\\t)", "Pipe (|)", "Semicolon (;)"],
    )

delim_map = {
    "Auto-detect": None,
    "Comma (,)": ",",
    "Tab (\\t)": "\t",
    "Pipe (|)": "|",
    "Semicolon (;)": ";",
}

uploaded_file = st.file_uploader("Choose your TXT file", type=["txt", "csv", "tsv"])

if uploaded_file is not None:
    original_size_mb = uploaded_file.size / (1024 * 1024)
    st.info(f"**Original File:** `{uploaded_file.name}` ({original_size_mb:.2f} MB)")

    if st.button("Convert to Parquet", type="primary"):
        with st.spinner("Converting with DuckDB... (preserving exact raw text)"):
            with tempfile.NamedTemporaryFile(delete=False, suffix=".txt") as tmp_in:
                tmp_in.write(uploaded_file.getbuffer())
                tmp_in_path = tmp_in.name

            tmp_out_path = tmp_in_path.replace(".txt", ".parquet")

            try:
                if file_mode.startswith("Fixed-Width"):
                    # Reads each entire line intact into a single column named 'raw_line'
                    # Uses a control character (\x01) as delimiter and disables quotes so commas/quotes never split a row
                    query = f"""
                        COPY (
                            SELECT column0 AS raw_line
                            FROM read_csv(
                                '{tmp_in_path}',
                                delim='\\x01',
                                quote='',
                                escape='',
                                header=False,
                                columns={{'column0': 'VARCHAR'}},
                                nullstr='\\x00'

                            )
                        )
                        TO '{tmp_out_path}' (FORMAT PARQUET, COMPRESSION ZSTD);
                    """
                else:
                    selected_delim = delim_map[delimiter_option]
                    if selected_delim:
                        read_func = f"read_csv_auto('{tmp_in_path}', delim='{selected_delim}', all_varchar=True)"
                    else:
                        read_func = f"read_csv_auto('{tmp_in_path}', all_varchar=True)"

                    query = f"""
                        COPY (SELECT * FROM {read_func})
                        TO '{tmp_out_path}' (FORMAT PARQUET, COMPRESSION ZSTD);
                    """

                duckdb.sql(query)

                new_size_mb = os.path.getsize(tmp_out_path) / (1024 * 1024)
                reduction = ((original_size_mb - new_size_mb) / original_size_mb) * 100

                st.success(
                    f"✅ **Conversion Complete!** New size: **{new_size_mb:.2f} MB** "
                    f"(**{reduction:.1f}% smaller**)"
                )

                base_name = os.path.splitext(uploaded_file.name)[0]
                download_name = f"{base_name}.parquet"

                with open(tmp_out_path, "rb") as f:
                    parquet_bytes = f.read()

                st.download_button(
                    label=f"⬇️ Download {download_name}",
                    data=parquet_bytes,
                    file_name=download_name,
                    mime="application/octet-stream",
                )

            except Exception as e:
                st.error(f"Conversion failed: {e}")

            finally:
                if os.path.exists(tmp_in_path):
                    os.remove(tmp_in_path)
                if os.path.exists(tmp_out_path):
                    os.remove(tmp_out_path)
