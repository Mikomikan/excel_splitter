import pandas as pd
import win32com.client
import os
import secrets
import string

def generate_password(length=8):
    """英数字を組み合わせたランダムなパスワードを生成"""
    alphabet = string.ascii_letters + string.digits
    return ''.join(secrets.choice(alphabet) for i in range(length))

def excel_splitter(input_file, target_column):
    # 1. データの読み込み
    df = pd.read_excel(input_file)
    unique_values = df[target_column].unique()
    
    # 出力用フォルダの準備
    output_folder = "files"
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    # パスワード管理用のリスト
    pw_management_data = []

    # Excelアプリの起動
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    print(f"--- 分割開始: 合計 {len(unique_values)} ファイル ---")

    try:
        for val in unique_values:
            # パスワードを自動生成
            current_password = generate_password(10)
            
            # データの抽出
            chunk = df[df[target_column] == val]
            
            # パス設定
            file_name = f"data_{val}.xlsx"
            temp_path = os.path.abspath(os.path.join(output_folder, f"temp_{file_name}"))
            final_path = os.path.abspath(os.path.join(output_folder, file_name))

            # 一時保存
            chunk.to_excel(temp_path, index=False)

            # パスワードをかけて保存
            wb = excel.Workbooks.Open(temp_path)
            wb.SaveAs(final_path, 51, current_password)
            wb.Close()

            # 一時ファイルの削除
            os.remove(temp_path)

            # 対応表にデータを追加
            pw_management_data.append({
                "ファイル名": file_name,
                "customer_code": val,
                "パスワード": current_password
            })
            print(f"【完了】 {file_name} (PW: {current_password})")

        # 2. パスワード対応表をExcelで保存
        pw_df = pd.DataFrame(pw_management_data)
        pw_list_path = os.path.join(output_folder, "password_list.xlsx")
        pw_df.to_excel(pw_list_path, index=False)
        print(f"\n✅ パスワード対応表を作成しました: {pw_list_path}")

    except Exception as e:
        print(f"エラーが発生しました: {e}")

    finally:
        excel.Quit()
        print("--- すべての処理が終了しました ---")

# --- 実行設定 ---
TARGET_FILE = "sample_input.xlsx"   # 元のファイル名
COLUMN_NAME = "customer_code"    # 分割基準の列名

# 実行
excel_splitter(TARGET_FILE, COLUMN_NAME)