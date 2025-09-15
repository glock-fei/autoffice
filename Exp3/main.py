"""
这是一个脚本，用于将一个Excel文件中的数据按照指定列进行分组，并将分组结果写入多个Excel文件。

使用方法：
1. 下载本脚本到本地。
2. 打开命令行，切换到脚本所在目录。
3. 运行命令：python main.py --input_file 输入文件路径 --sheet_name 工作表名称 --header_row 表头行号 --group_by 分组列名 --output_dir 输出目录路径 --batch_size 批处理行数
例如：
python main.py --input_file "data.xlsx" --sheet_name "Sheet1" --header_row 1 --group_by "姓名" --output_dir "output" --batch_size 1000

注：
1. 输入文件路径、工作表名称、表头行号、分组列名、输出目录路径均为必填参数。
2. 批处理行数为可选参数，默认为1000。
3. 输出目录路径不存在时，脚本会自动创建。
4. 脚本会将分组结果写入多个Excel文件，文件名为分组列的值，并自动处理文件名中的非法字符。
5. 脚本使用openpyxl库处理Excel文件。

作者：小红书ID：@极客食堂

原创不易，@极客食堂，转载请注明出处！ 保留所有权利 原创教程：请查看原文链接
"""

import argparse
import os
from openpyxl import load_workbook, Workbook
from collections import defaultdict


def get_args():
    parser = argparse.ArgumentParser(description="Group data in an Excel file by a specified column and write to multiple files")

    parser.add_argument("--input_file", required=True, help="Path to the input Excel file")
    parser.add_argument("--sheet_name", required=True, help="Name of the sheet to read from")
    parser.add_argument("--header_row", type=int, default=1, help="Row number of the header row (default: 1)")
    parser.add_argument("--group_by", required=True, help="Name of the column to group by")
    parser.add_argument("--output_dir", default='./output', help="Path to the output directory (default: './output')")
    parser.add_argument("--batch_size", type=int, default=1000, help="Number of rows to process at a time (default: 1000)")

    return parser.parse_args()


def iter_xlsx_rows(input_file, sheet_name, header_row, group_by_column, batch_size):
    """
    Generator function that yields rows from an Excel file in batches.
    args:
        input_file (str): Path to the input Excel file
        sheet_name (str): Name of the sheet to read from
        header_row (int): Row number of the header row
        group_by_column (str): Name of the column to group by
        batch_size (int): Number of rows to process at a time

    Yields:
        tuple: A tuple containing the headers and a dictionary of grouped data for a batch of rows
    """
    wb = load_workbook(filename=input_file, read_only=True)
    sheet = wb[sheet_name]

    headers = [cell.value for cell in sheet[header_row]]
    group_by_index = headers.index(group_by_column) + 1
    
    grouped_data = defaultdict(list)
    batch_count = 0

    for row in sheet.iter_rows(min_row=header_row + 1, values_only=True):
        group_key = row[group_by_index - 1]

        if group_key:
            grouped_data[group_key].append(row)

            batch_count += 1
            if batch_count >= batch_size:
                yield headers, grouped_data
                grouped_data = defaultdict(list)
                batch_count = 0

    if grouped_data:
        yield headers, grouped_data
    
    wb.close()


def write_grouped_files(headers, grouped_data, output_dir):
    """
    Writes the grouped data to multiple Excel files.
    args:
        headers (list): List of column headers
        grouped_data (dict): Dictionary of grouped data
        output_dir (str): Path to the output directory
    """
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    for group_key, rows in grouped_data.items():
        safe_key = str(group_key).replace('/', '_').replace('\\', '_').replace(':', '_')
        output_path = os.path.join(output_dir, f"{safe_key}.xlsx")

        if os.path.exists(output_path):
            wb = load_workbook(output_path)
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.append(headers)

        for row in rows:
            ws.append(row)
        
        wb.save(output_path)
        wb.close()


def main():
    """
    Main function that reads an Excel file,
    groups the data by a specified column,
    and writes the grouped data to multiple Excel files.
    """
    args = get_args()

    for headers, grouped_data in iter_xlsx_rows(
            args.input_file, args.sheet_name, args.header_row,
            args.group_by, args.batch_size
    ):
        write_grouped_files(headers, grouped_data, args.output_dir)
        del grouped_data


if __name__ == "__main__":
    main()
