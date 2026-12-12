import os
import sys
from datetime import datetime

import xlsxwriter


__version__ = "0.1.0"


def get_user_input():
    """ユーザー入力の取得。出力先は省略可（空入力でスクリプト保存先を使用）。"""
    disk_path = input("スキャンするディスクのパスを入力してください（例: C:\\）：").strip()
    output_dir = input("Excelファイルの出力先ディレクトリを入力してください（省略可、空でスクリプト保存先）：").strip()

    if not output_dir:
        try:
            script_dir = os.path.dirname(os.path.abspath(__file__))
        except NameError:
            script_dir = os.getcwd()
        output_dir = script_dir
        print(f"出力先をスクリプト保存先に設定します: {output_dir}")

    max_depth_str = input("取得する最大階層数を入力してください（0=ルートのみ）：").strip()
    try:
        max_depth = int(max_depth_str)
    except ValueError:
        raise ValueError("階層数は整数を指定してください")

    exclude_exts = input("除外する拡張子をカンマ区切りで入力（例: txt,log）：").lower().strip()
    return disk_path, output_dir, max_depth, exclude_exts


def process_extensions(exclude_exts):
    """除外拡張子の前処理。"""
    if not exclude_exts:
        return []
    return [ext.strip().lstrip(".") for ext in exclude_exts.split(",") if ext.strip()]


def calculate_depth(root_path, current_path):
    """階層数の計算。"""
    relative_path = os.path.relpath(current_path, root_path)
    return 0 if relative_path == "." else len(relative_path.split(os.sep))


def collect_paths(disk_path, max_depth, exclude_exts):
    """パス収集処理。"""
    disk_path = os.path.normpath(disk_path)
    exclude_exts = process_extensions(exclude_exts)
    collected_dirs = 0
    collected_files = 0
    paths = []

    for dirpath, dirnames, filenames in os.walk(disk_path):
        current_depth = calculate_depth(disk_path, dirpath)

        sys.stdout.write(
            f"\r処理中... ディレクトリ: {collected_dirs} ファイル: {collected_files}"
        )
        sys.stdout.flush()

        if current_depth > max_depth:
            continue

        for dirname in dirnames:
            full_path = os.path.join(dirpath, dirname)
            if calculate_depth(disk_path, full_path) <= max_depth:
                paths.append(full_path)
                collected_dirs += 1

        for filename in filenames:
            file_ext = os.path.splitext(filename)[1].lstrip(".").lower()
            if file_ext not in exclude_exts:
                paths.append(os.path.join(dirpath, filename))
                collected_files += 1

        if current_depth >= max_depth:
            dirnames[:] = []

    print("\n収集完了")
    return paths


def validate_inputs(disk_path, output_dir, max_depth):
    """入力値の検証。"""
    if not os.path.isabs(disk_path):
        raise ValueError("絶対パスを指定してください")
    if max_depth < 0:
        raise ValueError("階層数は0以上を指定してください")
    if not os.path.exists(disk_path):
        raise FileNotFoundError(f"ディスクパス {disk_path} が存在しません")
    if not os.path.isdir(disk_path):
        raise NotADirectoryError(f"ディスクパス {disk_path} はディレクトリではありません")
    if not os.path.isdir(output_dir):
        raise NotADirectoryError(f"出力ディレクトリ {output_dir} が存在しません")


def write_excel(paths, output_dir, max_depth):
    """Excel出力処理。"""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"pathlist_L{max_depth}_{timestamp}.xlsx"
    output_path = os.path.join(output_dir, filename)

    with xlsxwriter.Workbook(output_path) as workbook:
        worksheet = workbook.add_worksheet()
        worksheet.write(0, 0, "Full Path")
        worksheet.set_column(0, 0, 100)

        for row, path in enumerate(paths, 1):
            worksheet.write(row, 0, path)

    return output_path


def main():
    try:
        disk_path, output_dir, max_depth, exclude_exts = get_user_input()
        validate_inputs(disk_path, output_dir, max_depth)

        print("ファイル探索を開始します...")
        paths = collect_paths(disk_path, max_depth, exclude_exts)

        print(f"合計 {len(paths)} 件のパスを検出")
        output_path = write_excel(paths, output_dir, max_depth)
        print(f"Excelファイル出力完了: {output_path}")

    except Exception as error:
        print(f"\nエラー発生: {error}")


if __name__ == "__main__":
    main()
