import pandas as pd
import os
import tkinter as tk
from tkinter import filedialog, simpledialog
from openpyxl.chart import BarChart, Reference

# ---------------------------------------------------------
# 設定エリア
# ---------------------------------------------------------
target_columns = ['ｾﾙ名', 'Tm値']
calc_column = 'Tm値'
# ---------------------------------------------------------

def txt_to_excel_all_in_one():
    # GUI初期化
    root = tk.Tk()
    root.withdraw()
    print("処理を開始します...")

    # 1. ファイル選択
    input_file_path = filedialog.askopenfilename(
        title="読み込むテキストファイルを選択してください",
        filetypes=[("Text/CSV files", "*.txt *.csv *.dmm"), ("All files", "*.*")]
    )
    if not input_file_path: return

    # 2. 出力名入力
    default_name = os.path.splitext(os.path.basename(input_file_path))[0]
    output_name = simpledialog.askstring("名前の入力", "出力ファイル名（拡張子不要）", initialvalue=default_name)
    if output_name is None: return
    if output_name.strip() == "": output_name = default_name

    try:
        # 3. パス設定
        script_dir = os.path.dirname(os.path.abspath(__file__))
        if not output_name.endswith('.xlsx'): output_name += '.xlsx'
        output_path = os.path.join(script_dir, output_name)

        print(f"読み込み中: {input_file_path}")
        
        # 4. データ読み込み & 解析
        df = pd.read_csv(input_file_path, encoding='cp932', quotechar='"')
        df = df[target_columns].copy()

        # 数値変換と基本統計
        numeric_data = pd.to_numeric(df[calc_column], errors='coerce')
        mean_val = numeric_data.mean() # 平均
        std_val = numeric_data.std()   # 標準偏差
        
        # 平均との差（絶対値）を計算して、一番近いセルを探す
        df['平均との差'] = numeric_data - mean_val
        abs_diff = (numeric_data - mean_val).abs()
        
        closest_index = abs_diff.idxmin()
        closest_row = df.loc[closest_index]

        # -----------------------------------------------------
        # データフレーム作成エリア
        # -----------------------------------------------------

        # ① 詳細な統計データ（前回の内容：残しておく）
        stats_detail_df = pd.DataFrame({
            '詳細統計項目': [
                '平均値 (Mean)', 
                '標準偏差 (SD)', 
                'データ数 (N)', 
                '最良セル (Best)', 
                'その誤差'
            ],
            '値': [
                mean_val, 
                std_val, 
                numeric_data.count(), 
                closest_row['ｾﾙ名'], 
                closest_row['平均との差']
            ]
        })

        # ② シンプルな提出用テーブル（今回追加：セル名と標準偏差のみ）
        simple_table_df = pd.DataFrame({
            'セル名': [closest_row['ｾﾙ名']],
            '標準偏差': [std_val]
        })
        # -----------------------------------------------------

        # 5. Excel出力
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # A列: 元データ
            df.to_excel(writer, index=False, sheet_name='Sheet1', startcol=0)
            
            # E列 (5列目): 詳細統計データ（自分用メモとして保持）
            stats_detail_df.to_excel(writer, index=False, sheet_name='Sheet1', startcol=4)

            # I列 (9列目): シンプルテーブル（提出・コピペ用）
            simple_table_df.to_excel(writer, index=False, sheet_name='Sheet1', startcol=8)

            # グラフ作成
            workbook = writer.book
            worksheet = writer.sheets['Sheet1']
            chart = BarChart()
            chart.title = "平均からの誤差分布"
            chart.y_axis.title = "誤差"
            
            max_row = len(df) + 1
            data = Reference(worksheet, min_col=3, min_row=1, max_row=max_row, max_col=3)
            cats = Reference(worksheet, min_col=1, min_row=2, max_row=max_row)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            
            # グラフは詳細データの下あたりに配置
            worksheet.add_chart(chart, "E10")

        print("------------------------------")
        print(f"完了しました！")
        print(f"詳細データ: E列〜")
        print(f"提出用表:   I列〜 ({closest_row['ｾﾙ名']}, SD={std_val:.4f})")
        print(f"保存場所:   {output_path}")

    except Exception as e:
        print(f"エラー: {e}")

if __name__ == '__main__':
    txt_to_excel_all_in_one()