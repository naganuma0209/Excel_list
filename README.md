📂 フォルダ構成一覧作成ツール
🧩 概要

このツールは、選択したフォルダ内の構成を自動的に取得し、
CSVファイル と Excelファイル（視覚的なレイアウト付き） を生成します。

CSVではフォルダとファイルの対応関係を一覧化し、
Excelではフォルダとファイルをボックス形式で視覚的に配置します。

💡 主な機能

フォルダ選択ダイアログから任意のフォルダを指定

os.walk() によりフォルダ構造を再帰的に取得

フォルダ名・ファイル名をCSV形式で出力

xlwings を使用してExcel上に視覚的レイアウトを自動生成

各フォルダとそのファイルをテキストボックスで配置（見やすい構造図を自動作成）

🖥️ 実行手順
1️⃣ 必要なライブラリのインストール
pip install xlwings

2️⃣ スクリプトを実行
python folder_structure_export.py

3️⃣ フォルダを選択

ダイアログが表示されるので、構成を出力したいフォルダを選択します。

📊 出力ファイル

選択したフォルダ内に以下の2ファイルが自動生成されます。

ファイル名	内容
フォルダ構成一覧.csv	フォルダ名とファイル名の一覧（表形式）
フォルダ構成一覧.xlsx	Excel上での構造図（テキストボックスで階層表示）
📁 出力イメージ
CSV例
フォルダ名	ファイル名
.	main.py
images	logo.png
data	(ファイルなし)
Excel例（自動生成）
[.]  
  ├ main.py  
  ├ requirements.txt  

[images]  
  ├ logo.png  
  ├ banner.jpg  


（実際のExcelでは、ボックスレイアウトで視覚的に表示されます）

⚙️ コード構成
# フォルダ選択
base_folder = filedialog.askdirectory()

# CSV出力
csv_path = os.path.join(base_folder, "フォルダ構成一覧.csv")

# Excelレイアウト生成
app = xw.App(visible=False)
wb = xw.Book()
ws = wb.sheets[0]

🧾 注意事項

サブフォルダも自動的に解析します。

フォルダにファイルがない場合は「(ファイルなし)」と記載されます。

Excel出力時は、フォルダ数・ファイル数が多いと自動的に右方向へ展開されます。

🧠 開発者メモ

Windows環境（Python 3.11以降）で動作確認済み

Excelがインストールされている必要があります（xlwings はExcel COM経由で操作）

📜 ライセンス

MIT License