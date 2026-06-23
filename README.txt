# excel_splitter

特定の列を基準にExcelファイルを分割し、各ファイルに自動生成されたパスワードを設定するシンプルなPythonツールです。
## 主な機能
### 分割（Split）
指定した列（例: customer_code）のユニークな値ごとにデータを分割し、個別のExcelファイルとして出力します。

### パスワード保護（Protect）
各出力ファイルに対してランダムなパスワードを自動生成し、保護を設定します。

### レポート作成（Report）
生成したパスワードを管理するための `password_list.xlsx` を自動作成します。

## 動作要件
* Windows OS（Excel COMを利用するため必須）
* 必要ライブラリ

  ```bash
  pip install pandas pywin32
  ```

## クイックスタート
1. `main.py` の `TARGET_FILE` と `COLUMN_NAME` を設定します。
2. スクリプトを実行します。

```bash
python main.py
```


excel_splitter
A simple Python tool to split an Excel file by a specific column and protect 
each file with a unique, auto-generated password.

Features
Split: Divides data based on unique values in a column (e.g., customer_code).

Protect: Automatically generates and sets a random password for each file.

Report: Creates a password_list.xlsx to track all generated passwords.

Requirements
Windows OS (Required for Excel COM)

Libraries: pip install pandas pywin32

Quick Start
Edit TARGET_FILE and COLUMN_NAME in main.py.

Run the script:
