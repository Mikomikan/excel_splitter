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