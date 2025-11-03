
1️⃣ 仮想環境（推奨）を作成
python -m venv .venv

2️⃣ 有効化
.\.venv\Scripts\Activate.ps1

3️⃣ 依存関係インストール
pip install -r requirements.txt

4️⃣ 実行
python main.py -ConfigPath ./config.jsonc -InputPath ./input -OutputPath ./output -Recurse 
