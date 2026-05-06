import streamlit as st
import pdfplumber
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="PDF数量表→Excel変換", layout="wide")

st.title("PDF数量表 → Excel変換ツール")
st.write("※ OCRなし。文字選択できるPDFのみ対応します。")

uploaded_file = st.file_uploader("PDF数量表をアップロードしてください", type=["pdf"])

def extract_tables_from_pdf(pdf_file):
    all_tables = []

    with pdfplumber.open(pdf_file) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables()

            if not tables:
                continue

            for table_index, table in enumerate(tables, start=1):
                cleaned_table = []

                for row in table:
                    if row is None:
                        continue

                    cleaned_row = []
                    for cell in row:
                        if cell is None:
                            cleaned_row.append("")
                        else:
                            cleaned_cell = str(cell).replace("\n", " ").strip()
                            # 数値変換を試みる
                            try:
                                if '.' in cleaned_cell:
                                    cleaned_row.append(float(cleaned_cell))
                                else:
                                    cleaned_row.append(int(cleaned_cell))
                            except ValueError:
                                cleaned_row.append(cleaned_cell)

                    # 空行を除外
                    if any(cell != "" for cell in cleaned_row):
                        cleaned_table.append(cleaned_row)

                if cleaned_table:
                    df = pd.DataFrame(cleaned_table)
                    df.insert(0, "ページ", page_number)
                    df.insert(1, "表番号", table_index)
                    data_cols = len(df.columns) - 2
                    df.columns = ["ページ", "表番号"] + [f"列{i}" for i in range(1, data_cols + 1)]
                    all_tables.append(df)

    return all_tables

def combine_tables(tables):
    if not tables:
        return pd.DataFrame()

    combined = pd.concat(tables, ignore_index=True, sort=False)
    return combined.fillna("")


def create_excel_file(tables):
    output = BytesIO()
    combined = combine_tables(tables)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        combined.to_excel(writer, index=False, sheet_name="まとめ")

    output.seek(0)
    return output

if uploaded_file is not None:
    st.info("PDFを解析しています...")

    try:
        tables = extract_tables_from_pdf(uploaded_file)

        if not tables:
            st.error("表を読み取れませんでした。文字選択できないPDF、または表形式が特殊な可能性があります。")
            st.stop()

        st.success(f"{len(tables)}個の表を読み取りました。全て1シートで表示します。")

        combined_df = combine_tables(tables)
        st.subheader("読み取り結果：全表（1シート表示）")
        st.dataframe(
            combined_df.style.set_properties(**{"white-space": "pre-wrap"}),
            use_container_width=True,
            height=700,
        )

        excel_file = create_excel_file(tables)

        st.download_button(
            label="Excelファイルをダウンロード",
            data=excel_file,
            file_name="pdf_quantity_table.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        st.warning("注意：数量・単位・行ズレは必ず目視確認してください。AIや自動抽出を信用しすぎると見積事故になります。")

    except Exception as e:
        st.error("エラーが発生しました。")
        st.write(e)