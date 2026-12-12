# directory-list-xlsx

指定したディスク配下のディレクトリ・ファイル一覧を取得し、Excel（.xlsx）に出力するPythonスクリプトです。

## 概要

- 対象ディスクパスと取得する最大階層数を対話形式で指定
- 拡張子による除外（例: `txt,log`）
- フルパスをExcelの1列目へ出力
- 出力先ディレクトリを省略した場合はスクリプトの保存先を使用

## 必要環境

- Windows または OSの絶対パスを扱えるPython環境
- Python 3.9以上
- XlsxWriter

## インストール

```powershell
python -m pip install -e .
```

## 実行方法

リポジトリのルートで次を実行します。

```powershell
python directory_list_xlsx.py
```

インストール後は次も利用できます。

```powershell
directory-list-xlsx
```

実行時に以下を順に入力します。

1. スキャンする絶対パス（例: `C:\`）
2. Excelファイルの出力先ディレクトリ（省略可）
3. 最大階層数（`0` はルートのみ）
4. 除外する拡張子（例: `txt,log`、省略可）

## バージョン

現在のバージョンは **0.1.0** です。

## ライセンス

ライセンスは未設定です。公開時には `LICENSE` を追加し、READMEとともにライセンス内容を明示してください。
