import json5
from pathlib import Path

def load_config_json(path):
    """
    JSONCを読み込む
    """
    # パスの存在確認
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Configファイルが存在しません: {p}")

    # JSONCの読み込み
    try:
        with open(p, "r", encoding="utf-8") as f:
            return json5.load(f)
    except Exception as e:
        raise ValueError(f"Configファイルの読み込みに失敗しました: {e}")
