import streamlit as st
import pandas as pd
import datetime
import io
import zipfile
import time
from openpyxl.utils import column_index_from_string
from langdetect import detect, LangDetectException
from googletrans import Translator

# --------------------------------------------------------------------
# ■ 翻訳処理のコア関数
# --------------------------------------------------------------------
def translate_english_to_japanese(text):
    if not isinstance(text, str) or not text.strip():
        return text
    try:
        lang = detect(text)
        if lang == 'en':
            time.sleep(0.5)
            translator = Translator()
            translated_text = translator.translate(text, src='en', dest='ja').text
            return translated_text
        else:
            return text
    except LangDetectException:
        return text
    except Exception as e:
        return text

# --------------------------------------------------------------------
# ■ ページ基本設定
# --------------------------------------------------------------------
st.set_page_config(
    page_title="Excel指定列の英語セル和訳ツール Web版",
    layout="centered"
)

st.markdown("""
    <div style="margin-top: 5px; margin-bottom: 0px;">
        <h1 style="font-size: 2.0rem; color: var(--text-color); font-weight: 700; border: none; padding: 0; margin: 0;">
            Excel指定列の英語セル和訳ツール
        </h1>
    </div>
""", unsafe_allow_html=True)
st.caption("アップロードされたExcelファイル内の指定列から英語を検出し、右隣に和訳列を追加します。")

# --------------------------------------------------------------------
# ■ 1. ファイル選択セクション
# --------------------------------------------------------------------
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 25px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            1. 対象ファイルのアップロード
        </h2>
    </div>
""", unsafe_allow_html=True)

uploaded_files = st.file_uploader(
    "翻訳したいExcel（.xlsx）ファイルをまとめて選択、またはドロップしてください",
    type=["xlsx"],
    accept_multiple_files=True
)

# --------------------------------------------------------------------
# ■ 2. シート指定セクション
# --------------------------------------------------------------------
st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            2. 読み込むシートと列の指定 (全ファイル共通)
        </h2>
    </div>
""", unsafe_allow_html=True)

col1, col2 = st.columns(2)
with col1:
    sheet_input = st.text_input("シート名を入力:", value="Sheet1")
with col2:
    column_input = st.text_input("列番号 (A, B...) を入力:", value="A").upper()

# --------------------------------------------------------------------
# ■ 3. 処理実行 & ダウンロード
# --------------------------------------------------------------------
st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)

if st.button("処理を実行する", type="primary", use_container_width=True):
    if not uploaded_files:
        st.warning("ファイルがアップロードされていません。")
    elif not sheet_input or not column_input:
        st.warning("シート名と列番号を正しく入力してください。")
    else:
        try:
            col_index = column_index_from_string(column_input) - 1
        except ValueError:
            st.error(f"無効な列番号です: 「{column_input}」。A, B, AAなどの形式で入力してください。")
            st.stop()

        processed_files = {}
        error_files = []
        
        progress_text = "翻訳処理を実行中..."
        progress_bar = st.progress(0, text=progress_text)
        
        total_files = len(uploaded_files)

        for i, file in enumerate(uploaded_files):
            try:
                df = pd.read_excel(file, sheet_name=sheet_input, engine='openpyxl', header=None)

                if col_index >= len(df.columns):
                    raise ValueError(f"指定された列「{column_input}」が存在しません。")

                original_header = df.iloc[0, col_index]
                target_data = df.iloc[1:, col_index]
                
                translated_data_list = []
                new_header_name = f"{original_header}（和訳済）" if pd.notna(original_header) else "（和訳済）"
                translated_data_list.append(new_header_name)

                # Streamlit上でセルごとの進捗は重すぎるため、ファイル単位で更新
                for cell_value in target_data:
                    translated_cell = translate_english_to_japanese(cell_value)
                    translated_data_list.append(translated_cell)

                if len(translated_data_list) == len(df):
                    df.insert(loc=col_index + 1, column=f"translated_{col_index}", value=translated_data_list)
                else:
                    raise ValueError("データの行数が一致しませんでした。")

                excel_buffer = io.BytesIO()
                df.to_excel(excel_buffer, index=False, header=False, engine='openpyxl')
                processed_files[file.name] = excel_buffer.getvalue()

            except Exception as e:
                error_files.append(f"{file.name}: {str(e)}")
            
            progress_bar.progress((i + 1) / total_files, text=f"処理中 ({i+1}/{total_files}): {file.name}")

        if error_files:
            st.error("以下のファイルでエラーが発生しました:\n" + "\n".join(error_files))

        if processed_files:
            now = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            
            if len(processed_files) == 1:
                filename = list(processed_files.keys())[0]
                output_filename = f"{filename.split('.')[0]}_translated.xlsx"
                st.download_button(
                    label="翻訳済みデータをダウンロード",
                    data=processed_files[filename],
                    file_name=output_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            else:
                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                    for filename, data in processed_files.items():
                        output_filename = f"{filename.split('.')[0]}_translated.xlsx"
                        zip_file.writestr(output_filename, data)
                
                st.download_button(
                    label="翻訳済みデータを一括ダウンロード (ZIP)",
                    data=zip_buffer.getvalue(),
                    file_name=f"translated_files_{now}.zip",
                    mime="application/zip",
                    use_container_width=True
                )
            st.success("翻訳処理が完了しました。ダウンロードボタンからファイルを取得してください。")

# --------------------------------------------------------------------
# ■ 説明インフォメーション
# --------------------------------------------------------------------
st.markdown("<div style='margin-top: 15px;'></div>", unsafe_allow_html=True)
with st.expander("詳細な仕様・前提条件を確認する"):
    st.markdown("""
    **【処理概要】**
    * アップロードされたExcelファイル(.xlsx)を対象に、指定列の右隣に「和訳列」を新規作成します。
    * 元の列のデータはそのまま保持されます。
    * 日本語等、英語以外のテキストは翻訳されずそのまま新列にコピーされます。

    **【前提条件と制約事項】**
    * 無料の翻訳APIを利用しているため、大量のデータを一度に処理すると制限にかかる場合があります。
    * セル内のデータはプレーンテキストとして処理されます（書式設定や数式は解除される可能性があります）。
    """)