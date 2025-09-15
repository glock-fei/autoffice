"""
这是一个脚本，用于读取多个 xlsx 文件中的数据，并将其写入到一个新的 xlsx 文件中。
作者：小红书ID：@极客食堂

原创不易，@极客食堂，转载请注明出处！ 保留所有权利 原创教程：请查看原文链接 http://xhslink.com/a/OhP2S2ODXTbdb
"""
import argparse
import os

from openpyxl import load_workbook


def get_args():
    parser = argparse.ArgumentParser()

    parser.add_argument("--data_dir", default="./data", help="The directory of data.")
    parser.add_argument("--read_sheet_name", default="Raw Findings", help="The name of the data sheet.")
    parser.add_argument("--write_sheet_name", default="Raw Findings", help="The name of the result sheet.")
    parser.add_argument("--write_xlsx_file_path", default="FM Reduction Activities Tracker-main.xlsx", help="The path of the result xlsx file.")
    parser.add_argument("--readline", default=11, type=int, help="The line number to start reading data.")
    parser.add_argument("--writeline", default=3, type=int, help="The line number to start writing data.")
    parser.add_argument("--min_col", default=1, type=int, help="min column number to read data.")
    parser.add_argument("--max_col", default=18, type=int, help="max column number to read data.")

    return parser.parse_args()


def iter_xlsx_files(data_dir):
    """
    Read all xlsx files in the data directory and print their paths.

    args:
        data_dir: The directory of data.
    """
    for root, _, files in os.walk(data_dir):
        for filename in files:
            if filename.lower().endswith('.xlsx'):
                yield os.path.join(root, filename)


def read_xlsx_file(xlsx_path, read_sheet_name, raadline: int,  min_col,  max_col: int):
    """
    Read data from a xlsx file.
    args:
        xlsx_path: The path of the xlsx file.
        read_sheet_name: The name of the data sheet.
        raadline: The line number to start reading data.
        min_col: The minimum column number to read data.
        max_col: The maximum column number to read data.
    returns: A generator of data rows.
    """
    wb = load_workbook(filename=xlsx_path, read_only=True)
    sheet = wb[read_sheet_name]

    for row in sheet.iter_rows(min_row=raadline, min_col=min_col, max_col=max_col, values_only=True):
        yield row

    wb.close()


def main():
    """
    Main function of the program.
    Read data from all xlsx files in the data directory, and write them to a new xlsx file.
    The new xlsx file will be saved in the same directory as the original xlsx files.
    """
    args = get_args()

    wb = load_workbook(filename=args.write_xlsx_file_path)
    sheet = wb[args.write_sheet_name]
    current_write_row = args.writeline

    for xlsx_file in iter_xlsx_files(args.data_dir):
        for data in read_xlsx_file(xlsx_file, args.read_sheet_name, args.readline, args.min_col, args.max_col):
            for col in range(args.min_col, args.max_col):
                sheet.cell(row=current_write_row, column=col, value=data[col - 1])
            current_write_row += 1

    wb.save(args.write_xlsx_file_path)
    wb.close()


if __name__ == "__main__":
    main()
