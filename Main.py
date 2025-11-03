import sys
import traceback
import argparse
from pathlib import Path
from Common import load_config_json
from FileHelper import get_target_files, create_result_file_path
from ExcelHelper import start_excel_app, stop_excel_app, process_excel_file
from OutputHelper import new_output_book, finalize_output_book

def main():
    # === 引数定義 ===
    parser = argparse.ArgumentParser(description="Excel データ収集スクリプト")
    parser.add_argument("-ConfigPath", required=True, help="Configファイル(JSON)のパス")
    parser.add_argument("-InputPath", required=True, help="入力フォルダパス")
    parser.add_argument("-OutputPath", required=True, help="出力フォルダパス")
    parser.add_argument(
        "-Recurse", action="store_true", help="サブフォルダを再帰的に探索する"
    )
    args = parser.parse_args()

    config_path = Path(args.ConfigPath)
    input_path = Path(args.InputPath)
    output_path = Path(args.OutputPath)
    recurse = args.Recurse

    excel = None

    try:
        print("🔍 Config読込中...")
        configs = load_config_json(str(config_path))

        print("📂 対象ファイル探索中...")
        file_name_patterns = ["*.xlsx", "*.xlsm", "*.xls"]
        files = get_target_files(str(input_path), file_name_patterns, recurse)
        if len(files) == 0:
            raise FileNotFoundError("対象Excelファイルが見つかりません。")

        print("🚀 Excel起動中...")
        excel = start_excel_app()

        print("🆕 出力ブック作成中...")
        out_book = new_output_book(excel)
        excel.Workbooks.Add()

        # === 各ファイルを順次処理
        for f in files:
            process_excel_file(excel, f, configs, out_book)

        # === 出力ファイルパス作成
        out_file_path = create_result_file_path(str(output_path))

        # === 出力ブック保存
        finalize_output_book(out_book, str(out_file_path))

        print(f"✅ 出力完了: {out_file_path}")

    except Exception as e:
        print("\n==============================", file=sys.stderr)
        print("❌ エラー発生:", e, file=sys.stderr)
        print("------------------------------", file=sys.stderr)
        traceback.print_exc()
        print("==============================\n", file=sys.stderr)

    finally:
        print("🧹 Excel終了処理中...")
        stop_excel_app(excel)


if __name__ == "__main__":
    main()
