# CSV → Excelテンプレ自動出力ツール

## 概要
指定フォルダ内の生データCSV（例：YYYYMMDDCR.csv）を読み込み、
Excelテンプレート（template.xlsx）に自動入力して、日付ごとのExcelファイルを出力するバッチです。

- 入力：生データCSV（例：20260119CR.csv）
- テンプレ：tool/template.xlsx
- 出力：YYYYMMDD_出力.xlsx（RawDir直下に生成）

## 構成
- run.bat：実行用（PowerShellを起動）
- tool/fill_template.ps1：処理本体（CSV読込→テンプレ入力→出力）
- tool/template.xlsx：Excelテンプレ（※リポジトリには含めない）

## 使い方
1. `tool/template.xlsx` を配置（施設ごとのテンプレ）
2. 変換したいCSV（例：YYYYMMDDCR.csv）をフォルダ直下に置く
3. `run.bat` を実行
4. `YYYYMMDD_出力.xlsx` が生成されます

## オプション
- 出力完了後に元CSVを削除する挙動に対応（run.batで有効化）

## 注意
- 個人情報・実データ（CSV/テンプレ）はGitHubに含めない想定です
- ネットワークパスや環境依存パスは極力コードに直書きしないでください
