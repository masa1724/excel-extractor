from pathlib import Path
import datetime
import os

def get_target_files(path: str, file_name_patterns: list[str], recurse: bool = False):
    """
    入力フォルダ内のExcelファイルを探索する
    """
    path_obj = Path(path)

    # パス存在チェック
    if not path_obj.exists():
        raise FileNotFoundError(f"指定されたパスが存在しません: {path}")

    # ファイル探索
    result = []
    for pattern in file_name_patterns:
        if recurse:
            result.extend(path_obj.rglob(pattern))
        else:
            result.extend(path_obj.glob(pattern))

    # フルパス順でソートして返す
    return sorted(result, key=lambda p: str(p).lower())


def create_result_file_path(dir_path: str):
    """
    出力ファイルパスを生成する
    """
    # 出力ディレクトリを絶対パスに変換し、存在しなければ作成
    dir_full = Path(dir_path).resolve()
    os.makedirs(dir_full, exist_ok=True)

    # ファイルパス生成
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    return dir_full / (f"ExtractionResult_{timestamp}.xlsx")
