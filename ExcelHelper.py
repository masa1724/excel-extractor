"""
Excel操作モジュール：
- Excelアプリ起動/終了（プロセス管理付）
- Keyword探索、Table/FramedBlock抽出処理
"""

import win32com.client
import re
import pythoncom
from pathlib import Path
from OutputHelper import get_or_create_sheet


# === Excel起動 ===
def start_excel_app():
    """
    Excel.Application COMオブジェクトを起動（非表示・警告抑止）
    """
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    return excel


# === Excel終了 ===
def stop_excel_app(excel):
    """
    Excelアプリケーションを安全に終了させる
    """
    if excel is None:
        return
    try:
        excel.Quit()
    finally:
        del excel
        pythoncom.CoUninitialize()


# === メイン処理：Excelファイルの処理 ===
def process_excel_file(excel, file_path, configs, out_book):
    """
    指定Excelファイルを開き、Config定義に基づいて全シートを処理する。

    - 各ConfigごとにKeywordを探索し、ヒットセルを起点としてデータを抽出。
    - Type="Table"：主要列インデックスと列数指定で表データを取得。
    - Type="FramedBlock"：罫線囲みのブロックをテキスト化して出力。
    - すべての相対位置セル値（TableName含む）は RelativeCells に統一して定義。
    - 出力は Type＋Config名ごとに新しいシートへ追記する。
    """
    wb = excel.Workbooks.Open(str(Path(file_path).resolve()))
    print(f"📄 Processing: {Path(file_path).name}")

    try:
        for ws in wb.Worksheets:
            for cfg in configs:
                type_ = cfg.get("Type")
                keyword = cfg.get("Keyword")
                options = cfg.get("Options", {})
                exact = bool(options.get("ExactMatch", False))
                return_all = bool(options.get("ReturnAllMatches", False))
                sheet_name_pattern = cfg.get("SheetNamePattern")

                # === シート名パターンチェック ===
                if sheet_name_pattern and not re.search(sheet_name_pattern, ws.Name):
                    continue

                # === キーワード探索 ===
                hits = find_all_hits_in_sheet(ws, keyword, exact)
                if not hits:
                    continue

                # === 相対セル名リスト ===
                rel_names = []
                if "RelativeCells" in cfg and cfg["RelativeCells"]:
                    rel_names = [rc["Name"] for rc in cfg["RelativeCells"]]

                # === メタ情報列（固定4列）===
                meta_headers = [
                    "ファイルパス",
                    "シート名",
                    "セル値",
                    "セル座標",
                ]

                # === 出力ヘッダー構築 ===
                if type_ == "FramedBlock":
                    header_names = (
                        meta_headers + rel_names + [cfg.get("HeaderColumn", "内容")]
                    )
                else:
                    header_names = (
                        meta_headers + rel_names + cfg.get("HeaderColumns", [])
                    )

                # === 出力先シート取得 ===
                ws_out = get_or_create_sheet(out_book, cfg["Name"], header_names)

                # === 各ヒットごとの処理 ===
                for hit_cell in hits:
                    hit_val = hit_cell.Value
                    addr = hit_cell.Address

                    # --- 相対セル値（ヒットセルを起点） ---
                    rel_map = (
                        get_relative_values(hit_cell, cfg["RelativeCells"])
                        if cfg.get("RelativeCells")
                        else {}
                    )

                    # === Table タイプ ===
                    if type_ == "Table":
                        td = cfg.get("TableDetection", {})
                        off = td.get("StartOffset", {"Row": 0, "Column": 0})
                        # ヒットセルから相対位置にあるセルを表の始点とする
                        base_cell = ws.Cells(
                            hit_cell.Row + off["Row"], hit_cell.Column + off["Column"]
                        )

                        # 表範囲と「使う列番号リスト」を取得
                        region, col_indexes = get_table_region_dynamic_with_col_limit(
                            base_cell,
                            td.get("PrimaryColumnIndex"),
                            td.get("ColumnCount")
                        )
                        if not region:
                            continue

                        # region.Row … データ開始行、Rows.Count … 行数
                        data_start_row = region.Row
                        row_count = region.Rows.Count

                        next_row = ws_out.UsedRange.Rows.Count + 1

                        # 表データ行を1行ずつ処理
                        for r_offset in range(row_count):
                            src_row = data_start_row + r_offset
                            col = 1
                            # --- メタ情報 ---
                            ws_out.Cells(next_row, col).Value = str(file_path)
                            ws_out.Cells(next_row, col + 1).Value = ws.Name
                            ws_out.Cells(next_row, col + 2).Value = hit_val
                            ws_out.Cells(next_row, col + 3).Value = addr
                            col += 4

                            # --- 相対セル値 ---
                            for n in rel_names:
                                ws_out.Cells(next_row, col).Value = rel_map.get(n)
                                col += 1

                            # --- 表データ本体（col_indexes の列だけ取得）---
                            for src_col in col_indexes:
                                v = ws.Cells(src_row, src_col).Value
                                ws_out.Cells(next_row, col).Value = v
                                col += 1

                            next_row += 1

                    # === FramedBlock タイプ ===
                    elif type_ == "FramedBlock":
                        off = cfg.get("FrameOffset", {"Row": 0, "Column": 0})
                        base_cell = ws.Cells(
                            hit_cell.Row + off["Row"], hit_cell.Column + off["Column"]
                        )
                        frame = get_framed_range(base_cell)

                        vals = frame.Value
                        if not vals:
                            continue

                        # === 空セル(None)を空文字に変換し、空行を除外してテキスト化 ===
                        lines = []
                        for row in vals:
                            line = "".join(
                                "" if v is None else format_excel_value(v) for v in row
                            )
                            if line.strip() == "":
                                continue
                            lines.append(line)

                        text = "\n".join(lines)

                        next_row = ws_out.UsedRange.Rows.Count + 1
                        col = 1
                        # --- メタ情報 ---
                        ws_out.Cells(next_row, col).Value = str(file_path)
                        ws_out.Cells(next_row, col + 1).Value = ws.Name
                        ws_out.Cells(next_row, col + 2).Value = hit_val
                        ws_out.Cells(next_row, col + 3).Value = addr
                        col += 4

                        # --- 相対セル値 ---
                        for n in rel_names:
                            ws_out.Cells(next_row, col).Value = rel_map.get(n)
                            col += 1

                        # --- 評価内容（1列固定）---
                        ws_out.Cells(next_row, col).Value = text
                        ws_out.Cells(next_row, col).WrapText = True

                    # === ReturnAllMatches = false の場合は最初のヒットのみ ===
                    if not return_all:
                        break

    finally:
        wb.Close(False)


# === キーワード探索 ===
def find_all_hits_in_sheet(worksheet, keyword, exact_match):
    """
    === キーワード探索 ===
    """

    # Excel定数: xlValues=-4163, xlFormulas=-4123
    # https://learn.microsoft.com/ja-jp/office/vba/api/excel.xlfindlookin
    xlValues = -4163

    # Excel定数: xlWhole=1 / xlPart=2
    # https://learn.microsoft.com/ja-jp/office/vba/api/excel.xllookat
    xlWhole = 1
    xlPart = 2
    lookAt = xlWhole if exact_match else xlPart

    # 使用中セル範囲（UsedRange）を取得
    used = worksheet.UsedRange
    if not used:
        return []

    # 最初の一致セルを検索（見つからない場合は空リストを返す）
    first = used.Find(
        What=keyword,  # 検索対象文字列
        After=pythoncom.Missing,  # 開始セル省略
        LookIn=xlValues,  # 値で検索
        LookAt=lookAt,  # 完全一致 or 部分一致
        SearchOrder=pythoncom.Missing,  # 検索順序（省略）
        SearchDirection=pythoncom.Missing,  # 検索方向（省略）
        MatchCase=pythoncom.Missing,  # 大文字小文字区別なし
        MatchByte=pythoncom.Missing,  # 1バイト／2バイト文字無視
        SearchFormat=pythoncom.Missing,  # 書式指定なし
    )

    if not first:
        return []

    # 最初の一致から FindNext で全一致を収集
    hits = []
    c = first
    while True:
        hits.append(c)
        c = used.FindNext(c)
        if not c or c.Address == first.Address:
            break

    return hits


# === 相対位置セルから値取得 ===
def get_relative_values(cell, rel_list):
    """
    指定されたオフセット（RelativeCells）に従い、相対位置のセル値を一括で取得する
    """

    result = {}
    for rc in rel_list:
        row_off = rc["Offset"]["Row"]
        col_off = rc["Offset"]["Column"]
        try:
            result[rc["Name"]] = cell.GetOffset(row_off, col_off).Value
        except Exception as e:
            result[rc["Name"]] = "エラー：" + "message:{0}".format(e.message)
    return result


# === 表範囲抽出 ===
def get_table_region_dynamic_with_col_limit(cell, primary_col_index, col_count=None):
    """
    表の左右端・上下端を動的に検出し、
    - データ範囲を表す Range（region）
    - 「使う列」の列番号リスト（col_indexes）
    を返す。
    """
    ws = cell.Worksheet

    header_row = cell.Row          # 見出し行（ヒットセルの行）
    start_col = cell.Column        # 見出しの左端列（ヒットセルの列）

    used = ws.UsedRange
    max_row = used.Row + used.Rows.Count - 1
    max_col = used.Column + used.Columns.Count - 1

    # --- 1. 横方向：見出し行の「値が入っている列」だけを拾う ---
    col_indexes = []               # 実際に使う列番号（例: [1, 3, 6]）
    col = start_col
    blanks_after_last = 0          # 最後に値を見つけてからの空白列数
    found_any = False

    while col <= max_col:
        v = ws.Cells(header_row, col).Value
        text = "" if v is None else str(v).strip()

        if text == "":
            # まだ何も見つけていない間の空白は無視
            if found_any:
                blanks_after_last += 1
                # 値を見つけた後に空白がしばらく続いたら表の終わりとみなす
                if blanks_after_last >= 15:
                    break
        else:
            col_indexes.append(col)
            found_any = True
            blanks_after_last = 0

        # ColumnCount が指定されていれば、その個数で打ち切り
        if col_count and len(col_indexes) >= col_count:
            break

        col += 1

    # 1列も見つからなければ表は無い
    if not col_indexes:
        return None, []

    # primary_col_index は「論理列の何番目か」なので、範囲外だったら 1 列目にしておく
    if not primary_col_index or primary_col_index < 1 or primary_col_index > len(col_indexes):
        primary_col_index = 1

    primary_col = col_indexes[primary_col_index - 1]

    # --- 2. 縦方向：主要列の値が空になるまで下へたどる ---
    data_start_row = header_row + 1
    row = data_start_row
    while row <= max_row:
        v = ws.Cells(row, primary_col).Value
        if v is None or str(v).strip() == "":
            break
        row += 1
    data_end_row = row - 1

    # データ行が1行もなければ範囲なし
    if data_end_row < data_start_row:
        return None, []

    # --- 3. Rangeオブジェクトを作る（左端〜右端は col_indexes の最小/最大） ---
    start_cell = ws.Cells(data_start_row, min(col_indexes))
    end_cell = ws.Cells(data_end_row, max(col_indexes))
    region = ws.Range(start_cell, end_cell)

    # region … 行範囲情報用、col_indexes … 実際に読む列一覧
    return region, col_indexes


# === 枠囲み範囲抽出 ===
def get_framed_range(cell):
    ws = cell.Worksheet
    if cell.MergeCells:
        cell = cell.MergeArea.Cells(1, 1)

    r, c = cell.Row, cell.Column
    used = ws.UsedRange
    max_row = used.Row + used.Rows.Count - 1
    max_col = used.Column + used.Columns.Count - 1

    def has_border(row, col, edge):
        b = ws.Cells(row, col).Borders(edge)
        return b.LineStyle not in (None, -4142)

    top = r
    while top > 1 and not has_border(top, c, 8):  # 上辺がない時だけ上に行く
        top -= 1

    bottom = r
    while bottom < max_row and not has_border(bottom, c, 9):  # 下辺がない時だけ下に行く
        bottom += 1

    left = c
    while left > 1 and not has_border(r, left, 7):  # 左辺がない時だけ左に行く
        left -= 1

    right = c
    while right < max_col and not has_border(r, right, 10):  # 右辺がない時だけ右に行く
        right += 1

    rng = ws.Range(ws.Cells(top, left), ws.Cells(bottom, right))
    return rng if rng.Rows.Count >= 1 and rng.Columns.Count >= 1 else cell.CurrentRegion


def format_excel_value(v):
    """Excelセルの値をフォーマット化し文字列化する"""
    if v is None:
        return ""
    if isinstance(v, float):
        # 小数点以下がない場合は整数に見せる
        if v.is_integer():
            return str(int(v))
        else:
            # 桁数制限をかけて丸める（例: 1.234567 → '1.2346'）
            return f"{v:.4f}".rstrip("0").rstrip(".")
    return str(v)
