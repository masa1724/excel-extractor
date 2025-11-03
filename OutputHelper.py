import string

def new_output_book(excel):
    """
    新規の出力ブックを作成して返す
    """
    return excel.Workbooks.Add()


def get_or_create_sheet(workbook, name, headers):
    """
    出力ブック内で「Type＋ConfigName」単位のシートを取得または新規作成する。
    """
    sheet_name = f"【抽出結果】{name}"
    sheet = None

    # === 既存シートを探す ===
    for s in workbook.Sheets:
        if s.Name == sheet_name:
            sheet = s
            break

    # === 見つからない場合は新規作成 ===
    if sheet is None:
        sheet = workbook.Worksheets.Add()
        # Excelシート名の31文字制限に対応
        sheet.Name = sheet_name[:31]

        # === ヘッダー行を作成 ===
        for i, header in enumerate(headers, start=1):
            sheet.Cells(1, i).Value = header

        # === ヘッダー行を太字に設定 ===
        sheet.Rows(1).Font.Bold = True

        # === 自動フィルターを設定 ===
        # 列数に応じて "A1:Z1" のような範囲を生成
        end_col_letter = string.ascii_uppercase[len(headers) - 1]
        autofilter_range = f"A1:{end_col_letter}1"
        try:
            sheet.Range(autofilter_range).AutoFilter()
        except Exception:
            pass

        # === A～D列をグレーに設定 ===
        # for c in range(1, 5):
        #     sheet.Columns(c).Font.ColorIndex = 48  # ダークグレー

    return sheet


def finalize_output_book(workbook, output_path):
    """
    全シートを整形して保存・終了

    Parameters
    ----------
    workbook : COMObject
        Workbookオブジェクト
    output_path : str
        保存先ファイルパス
    """
    for ws in workbook.Worksheets:
        try:
            ws.Columns.AutoFit()
        except Exception:
            pass

    workbook.SaveAs(output_path)
    workbook.Close(True)
