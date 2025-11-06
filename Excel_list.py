import os
import csv
import xlwings as xw
from tkinter import Tk, filedialog

# === フォルダ選択 ===
root = Tk()
root.withdraw()
base_folder = filedialog.askdirectory(title="フォルダを選択してください")
if not base_folder:
    print("❌ フォルダが選択されませんでした。")
    exit()

# === CSV出力準備 ===
csv_path = os.path.join(base_folder, "フォルダ構成一覧.csv")
with open(csv_path, "w", newline="", encoding="utf-8-sig") as csvfile:
    writer = csv.writer(csvfile)
    writer.writerow(["フォルダ名", "ファイル名"])  # ヘッダー行

    # === フォルダ構造を取得 ===
    folder_structure = {}
    for foldername, subfolders, filenames in os.walk(base_folder):
        rel_folder = os.path.relpath(foldername, base_folder)
        folder_structure[rel_folder] = filenames

        # CSVに出力
        if filenames:
            for f in filenames:
                writer.writerow([rel_folder, f])
        else:
            writer.writerow([rel_folder, "(ファイルなし)"])

# === Excel起動 ===
app = xw.App(visible=False)
wb = xw.Book()
ws = wb.sheets[0]
ws.name = "フォルダ構成"

# === レイアウト設定 ===
left = 40
top = 30
folder_gap = 30
file_indent = 30
box_height = 25
box_width = 400

for folder, files in folder_structure.items():
    folder_box = ws.api.Shapes.AddTextbox(1, left, top, box_width, box_height)
    folder_box.TextFrame2.TextRange.Text = f"[{folder}]"
    folder_box.TextFrame2.TextRange.Font.Name = "ＭＳ ゴシック"
    folder_box.TextFrame2.TextRange.Font.Size = 12
    folder_box.Line.ForeColor.RGB = 0x000000
    folder_box.Fill.ForeColor.RGB = 0xF8F8F8

    file_top = top + box_height + 5
    for f in files:
        file_box = ws.api.Shapes.AddTextbox(1, left + file_indent, file_top, box_width - file_indent, box_height)
        file_box.TextFrame2.TextRange.Text = f
        file_box.TextFrame2.TextRange.Font.Name = "ＭＳ ゴシック"
        file_box.TextFrame2.TextRange.Font.Size = 12
        file_box.Line.ForeColor.RGB = 0x999999
        file_top += box_height + 5

    top = file_top + folder_gap
    if top > 800:
        top = 30
        left += box_width + 60

# === Excel保存 ===
excel_path = os.path.join(base_folder, "フォルダ構成一覧.xlsx")
wb.save(excel_path)
wb.close()
app.quit()

print(f"✅ Excelファイルを作成しました：{excel_path}")
print(f"✅ CSVファイルを作成しました：{csv_path}")
