#!/usr/bin/env python3
"""
Excel JSON Converter GUI
セル内にJSONが記載されたExcelファイルをアップロードし、
プレビュー・変換・ダウンロードができるWebアプリケーション
"""

import json
import io
import pandas as pd
import streamlit as st
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


class ExcelJsonConverterGUI:
    """ExcelファイルのJSON列を展開してExcelに変換するコンバーター（GUI版）"""

    def __init__(self):
        # 出力列定義
        self.columns = [
            "組み合わせ_ID",
            "評価実行_ID",
            "買い手_ID",
            "買い手_企業名",
            "買い手_事業概要",
            "買い手_ニーズ概要",
            "売り手_ID",
            "売り手_企業名",
            "売り手_事業概要",
            "売り手_拠点概要",
            "売り手_財務概要",
            "マッチング評価_マッチ度総合評価",
            "マッチング評価_①事業マッチスコア",
            "マッチング評価_①事業マッチ度評価理由",
            "マッチング評価_②地域マッチスコア",
            "マッチング評価_②地域マッチ度評価理由",
            "マッチング評価_③財務マッチスコア",
            "マッチング評価_③財務マッチ度評価理由",
            "マッチング評価_推奨理由",
            "マッチング評価_候補先のニーズ",
        ]

    def read_uploaded_file(self, uploaded_file):
        """アップロードされたファイルを読み込む"""
        file_extension = Path(uploaded_file.name).suffix.lower()

        if file_extension == '.csv':
            df = pd.read_csv(uploaded_file)
        elif file_extension in ['.xlsx', '.xls']:
            df = pd.read_excel(uploaded_file)
        else:
            raise ValueError(f"サポートされていないファイル形式: {file_extension}")

        return df

    def parse_json_rows(self, df, json_column):
        """JSON列を解析してレコードリストを作成"""
        records = []
        error_rows = []

        for idx, json_str in enumerate(df[json_column].fillna("[]"), start=1):
            try:
                # JSON文字列をパース
                arr = json.loads(json_str)
            except json.JSONDecodeError as e:
                error_rows.append((idx, str(e)))
                arr = []
            except Exception as e:
                error_rows.append((idx, str(e)))
                arr = []

            # 配列でない場合は配列に変換
            if not isinstance(arr, list):
                arr = [arr]

            # 各JSONオブジェクトをレコードに変換
            for obj in arr:
                if not isinstance(obj, dict):
                    continue
                rec = {col: obj.get(col, "") for col in self.columns}
                records.append(rec)

        return records, error_rows

    def create_excel_bytes(self, records):
        """レコードからExcelファイル（バイト列）を作成"""
        wb = Workbook()
        ws = wb.active
        ws.title = "matching"

        # スタイル定義
        header_fill = PatternFill("solid", fgColor="1F4E79")
        header_font = Font(color="FFFFFF", bold=True)
        wrap_top = Alignment(wrap_text=True, vertical="top")
        wrap_center = Alignment(wrap_text=True, vertical="center")

        # ヘッダー行を作成
        for j, col_name in enumerate(self.columns, start=1):
            cell = ws.cell(row=1, column=j, value=col_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = wrap_center

        # データ行を作成
        for i, rec in enumerate(records, start=2):
            for j, col_name in enumerate(self.columns, start=1):
                cell = ws.cell(row=i, column=j, value=rec.get(col_name, ""))
                cell.alignment = wrap_top

        # 見やすさの調整
        self._apply_formatting(ws, len(records))

        # バイト列として保存
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)

        return excel_buffer.getvalue()

    def _apply_formatting(self, ws, record_count):
        """Excelシートのフォーマットを適用"""
        # ヘッダー行を固定
        ws.freeze_panes = "A2"

        # オートフィルター
        last_col = get_column_letter(len(self.columns))
        ws.auto_filter.ref = f"A1:{last_col}{record_count + 1}"

        # 列幅の自動調整
        for j, col_name in enumerate(self.columns, start=1):
            max_len = len(col_name)

            # データの長さをチェック（最初の50行まで）
            for i in range(2, min(record_count + 2, 50)):
                cell_value = ws.cell(row=i, column=j).value
                if cell_value is not None:
                    max_len = max(max_len, min(len(str(cell_value)), 50))

            # 列幅を設定
            width = min(max_len * 1.2, 60)

            # 特定の列は幅を制限
            if col_name.endswith("ID") or col_name.endswith("スコア") or col_name.endswith("評価"):
                width = min(width, 20)

            ws.column_dimensions[get_column_letter(j)].width = width

        # 行高の設定
        ws.row_dimensions[1].height = 30  # ヘッダー行
        for i in range(2, record_count + 2):
            ws.row_dimensions[i].height = 120  # データ行（長文想定）


def main():
    """Streamlit GUIのメイン処理"""
    st.set_page_config(
        page_title="Excel JSON Converter",
        page_icon="📊",
        layout="wide"
    )

    st.title("📊 Excel JSON Converter")
    st.markdown("""
    このアプリは、セル内にJSONが記載されたExcelファイルを読み込み、
    JSONデータを展開して見やすいExcelファイルとして出力します。
    """)

    converter = ExcelJsonConverterGUI()

    # セッション状態の初期化
    if 'processed_df' not in st.session_state:
        st.session_state.processed_df = None
    if 'excel_bytes' not in st.session_state:
        st.session_state.excel_bytes = None
    if 'error_rows' not in st.session_state:
        st.session_state.error_rows = []

    # サイドバー: ファイルアップロード
    with st.sidebar:
        st.header("⚙️ 設定")

        uploaded_file = st.file_uploader(
            "Excelファイルを選択",
            type=['xlsx', 'xls', 'csv'],
            help="Excel (.xlsx, .xls) または CSV (.csv) ファイルをアップロードしてください"
        )

        json_column = st.text_input(
            "JSON列名",
            value="JSON出力",
            help="JSONデータが格納されている列の名前を入力してください"
        )

        output_filename = st.text_input(
            "出力ファイル名",
            value="converted_output.xlsx",
            help="ダウンロードするExcelファイルの名前"
        )

    # メインエリア
    if uploaded_file is not None:
        try:
            # ファイル読み込み
            df = converter.read_uploaded_file(uploaded_file)

            # プレビュー: 元のデータ
            st.subheader("📄 元のデータ（プレビュー）")
            st.info(f"行数: {len(df)} | 列数: {len(df.columns)}")

            # 列の選択確認
            if json_column not in df.columns:
                st.error(f"列 '{json_column}' が見つかりません。")
                st.write("**利用可能な列:**")
                st.write(df.columns.tolist())
            else:
                # データプレビュー（最初の5行）
                st.dataframe(df.head(10), use_container_width=True)

                # 変換ボタン
                if st.button("🔄 変換実行", type="primary"):
                    with st.spinner("変換処理中..."):
                        # JSON解析
                        records, error_rows = converter.parse_json_rows(df, json_column)
                        st.session_state.error_rows = error_rows

                        if not records:
                            st.warning("有効なレコードが見つかりませんでした。")
                        else:
                            # DataFrameに変換
                            processed_df = pd.DataFrame(records, columns=converter.columns)
                            st.session_state.processed_df = processed_df

                            # Excel作成
                            excel_bytes = converter.create_excel_bytes(records)
                            st.session_state.excel_bytes = excel_bytes

                            st.success(f"✅ 変換完了！ {len(records)} 件のレコードを生成しました。")

                # エラー表示
                if st.session_state.error_rows:
                    with st.expander("⚠️ JSON解析エラー", expanded=False):
                        for row_num, error_msg in st.session_state.error_rows:
                            st.text(f"行 {row_num}: {error_msg}")

                # 変換後のプレビュー
                if st.session_state.processed_df is not None:
                    st.subheader("✨ 変換後のデータ（プレビュー）")
                    st.info(f"レコード数: {len(st.session_state.processed_df)}")

                    # 列の選択
                    col1, col2 = st.columns([3, 1])
                    with col1:
                        display_columns = st.multiselect(
                            "表示する列を選択",
                            options=converter.columns,
                            default=converter.columns[:6],  # 最初の6列をデフォルト表示
                            help="プレビューに表示する列を選択してください（実際のExcelには全列が含まれます）"
                        )

                    if display_columns:
                        st.dataframe(
                            st.session_state.processed_df[display_columns].head(20),
                            use_container_width=True,
                            height=400
                        )
                    else:
                        st.info("表示する列を選択してください")

                    # ダウンロードボタン
                    st.download_button(
                        label="📥 Excelファイルをダウンロード",
                        data=st.session_state.excel_bytes,
                        file_name=output_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )

                    # 統計情報
                    with st.expander("📊 データ統計", expanded=False):
                        st.write("**基本情報:**")
                        st.write(f"- 総レコード数: {len(st.session_state.processed_df)}")
                        st.write(f"- 列数: {len(converter.columns)}")

                        # 空でない値のカウント
                        non_empty_counts = st.session_state.processed_df.notna().sum()
                        st.write("**各列の有効値数:**")
                        st.dataframe(
                            pd.DataFrame({
                                '列名': non_empty_counts.index,
                                '有効値数': non_empty_counts.values,
                                '充填率': (non_empty_counts.values / len(st.session_state.processed_df) * 100).round(1)
                            }),
                            use_container_width=True
                        )

        except Exception as e:
            st.error(f"❌ エラーが発生しました: {e}")
            import traceback
            with st.expander("詳細エラー情報"):
                st.code(traceback.format_exc())

    else:
        # 初期状態: 使い方の説明
        st.info("👈 左のサイドバーからファイルをアップロードしてください")

        with st.expander("📖 使い方", expanded=True):
            st.markdown("""
            ### ステップ 1: ファイルをアップロード
            - 左のサイドバーから Excel または CSV ファイルを選択してアップロードしてください

            ### ステップ 2: JSON列名を指定
            - JSONデータが格納されている列の名前を入力してください（デフォルト: "JSON出力"）

            ### ステップ 3: 変換実行
            - 「変換実行」ボタンをクリックして、JSONデータを展開します

            ### ステップ 4: プレビュー確認
            - 変換後のデータをプレビューで確認できます
            - 表示する列を選択して、見やすくできます

            ### ステップ 5: ダウンロード
            - 「Excelファイルをダウンロード」ボタンで結果を保存できます

            ### 対応ファイル形式
            - Excel: `.xlsx`, `.xls`
            - CSV: `.csv`

            ### 出力される列
            以下の20列がExcelファイルに出力されます:
            - 組み合わせ情報（ID、評価実行ID）
            - 買い手情報（ID、企業名、事業概要、ニーズ概要）
            - 売り手情報（ID、企業名、事業概要、拠点概要、財務概要）
            - マッチング評価（総合評価、各種スコアと評価理由、推奨理由、候補先のニーズ）
            """)


if __name__ == "__main__":
    main()
