#!/usr/bin/env python3
"""
Excel JSON Converter
セル内にJSONが記載されたExcelファイルを読み込み、
JSONデータを展開して新しいExcelファイルとして出力します。
"""

import json
import sys
import pandas as pd
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


class ExcelJsonConverter:
    """ExcelファイルのJSON列を展開してExcelに変換するコンバーター"""

    def __init__(self, input_file, json_column="JSON出力", output_file=None):
        """
        Args:
            input_file: 入力Excelファイルパス（.xlsx または .csv）
            json_column: JSONが格納されている列名
            output_file: 出力Excelファイルパス（指定しない場合は自動生成）
        """
        self.input_file = Path(input_file)
        self.json_column = json_column

        if output_file:
            self.output_file = Path(output_file)
        else:
            # 入力ファイル名から自動生成
            stem = self.input_file.stem
            self.output_file = self.input_file.parent / f"{stem}_converted.xlsx"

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

    def read_input_file(self):
        """入力ファイルを読み込む（Excel or CSV対応）"""
        if not self.input_file.exists():
            raise FileNotFoundError(f"入力ファイルが見つかりません: {self.input_file}")

        print(f"📂 読み込み中: {self.input_file}")

        if self.input_file.suffix.lower() == '.csv':
            df = pd.read_csv(self.input_file)
        else:
            # Excel形式（.xlsx, .xlsなど）
            df = pd.read_excel(self.input_file)

        if self.json_column not in df.columns:
            raise ValueError(
                f"列 '{self.json_column}' が見つかりません。\n"
                f"利用可能な列: {', '.join(df.columns.tolist())}"
            )

        return df

    def parse_json_rows(self, df):
        """JSON列を解析してレコードリストを作成"""
        records = []
        error_count = 0

        for idx, json_str in enumerate(df[self.json_column].fillna("[]"), start=1):
            try:
                # JSON文字列をパース
                arr = json.loads(json_str)
            except json.JSONDecodeError as e:
                print(f"⚠️  行 {idx}: JSON解析エラー - {e}")
                error_count += 1
                arr = []
            except Exception as e:
                print(f"⚠️  行 {idx}: エラー - {e}")
                error_count += 1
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

        if error_count > 0:
            print(f"⚠️  {error_count} 件のエラーがありました")

        return records

    def create_excel(self, records):
        """レコードからExcelファイルを作成"""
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

        # 保存
        wb.save(str(self.output_file))
        print(f"✅ 保存完了: {self.output_file}")
        print(f"📊 出力レコード数: {len(records)}")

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

    def convert(self):
        """変換処理を実行"""
        try:
            # 1. ファイル読み込み
            df = self.read_input_file()
            print(f"📋 読み込み行数: {len(df)}")

            # 2. JSON解析
            print("🔄 JSON解析中...")
            records = self.parse_json_rows(df)

            if not records:
                print("⚠️  警告: 有効なレコードが見つかりませんでした")
                return False

            # 3. Excel作成
            print("📝 Excel作成中...")
            self.create_excel(records)

            return True

        except Exception as e:
            print(f"❌ エラー: {e}")
            import traceback
            traceback.print_exc()
            return False


def main():
    """メイン処理"""
    if len(sys.argv) < 2:
        print("使用方法:")
        print(f"  python {sys.argv[0]} <入力ファイル> [JSON列名] [出力ファイル]")
        print()
        print("例:")
        print(f"  python {sys.argv[0]} input.xlsx")
        print(f"  python {sys.argv[0]} input.xlsx 'JSON出力'")
        print(f"  python {sys.argv[0]} input.xlsx 'JSON出力' output.xlsx")
        print()
        print("※ 入力ファイルは .xlsx または .csv 形式に対応しています")
        sys.exit(1)

    input_file = sys.argv[1]
    json_column = sys.argv[2] if len(sys.argv) > 2 else "JSON出力"
    output_file = sys.argv[3] if len(sys.argv) > 3 else None

    print("=" * 60)
    print("Excel JSON Converter")
    print("=" * 60)

    converter = ExcelJsonConverter(input_file, json_column, output_file)
    success = converter.convert()

    print("=" * 60)
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
