"""
这是一个脚本，用于根据指定的模板文件和输入数据文件，生成出货单文件。

使用方法：
1. 运行 `pip install openpyxl` 安装 openpyxl 库。
2. 修改 `main.py` 中的 `get_args()` 函数，设置输入文件、模板文件、输出文件、开始读取数据行、开始写入数据行、日期列索引、需要读取的列。
3. 运行 `python main.py` 运行程序。
示例：
python main.py --date_column_index 4 --read_columns 1 2 5 6

参数说明：
- input_file: 输入文件，包含数据。
- template_file: 模板文件，用于生成出货单。
- output_file: 输出文件，用于保存生成的出货单。
- readline: 开始读取数据行。
- writeline: 开始写入数据行。
- date_column_index: 日期列索引。
- read_columns: 需要读取的列。

注意：
- 日期列索引从 1 开始。
- 读取的列从 1 开始。
- 日期格式为 `YYYY-MM-DD`。

作者：小红书ID：@极客食堂

原创不易，@极客食堂，转载请注明出处！ 保留所有权利 原创教程：请查看原文链接
"""
import argparse
from openpyxl import load_workbook
from collections import defaultdict


def get_args():
    """
    Get the command line arguments.
    args:
        input_file: The input file containing the data.
        template_file: The template file to be used.
        output_file: The output file to be generated.
        readline: The line to start reading data from.
        writeline: The line to start writing data to.
        date_column_index: The column index of the date column.
        read_columns: The pages to be merged.
    """
    parser = argparse.ArgumentParser(description="Generate delivery orders from a template")

    parser.add_argument("--input_file", default="data/总表.xlsx", help="The input file containing the data.")
    parser.add_argument("--template_file", default="data/出货单模板.xlsx", help="The template file to be used.")
    parser.add_argument("--output_file", default="data/出货单.xlsx", help="The output file to be generated.")
    parser.add_argument("--readline", type=int, default=2, help="The line to start reading data from.")
    parser.add_argument("--writeline", type=int, default=5, help="The line to start writing data to.")
    parser.add_argument("--date_column_index", required=True, type=int, help="The column index of the date column.")
    parser.add_argument("--read_columns", nargs='+', type=int, required=True, help="The pages to be merged.")

    return parser.parse_args()


def extract_data(input_file, readline, group_by_index, columns_to_get):
    """
    Extract data from the input file and group them by the specified column.
    args:
        input_file: The input file containing the data.
        readline: The line to start reading data from.
        group_by_index: The column index to group the data by.
        columns_to_get: The columns to be extracted.
    """
    wb = load_workbook(filename=input_file, read_only=True)
    sheet = wb.active

    grouped_data = defaultdict(list)

    for row in sheet.iter_rows(min_row=readline, values_only=True):
        group_key = row[group_by_index - 1].date()

        if group_key:
            grouped_data[group_key].append([row[col] for col in columns_to_get])

    wb.close()

    return grouped_data


def write_grouped_files(grouped_data, output_file, writeline, template_file):
    """
    Write the grouped data to the output file using the template file.
    args:
        grouped_data: The grouped data to be written.
        output_file: The output file to be generated.
        writeline: The line to start writing data to.
        template_file: The template file to be used.
    """
    wb = load_workbook(template_file)
    template_ws = wb.active

    for group_key, rows in grouped_data.items():
        ws_new = wb.copy_worksheet(template_ws)
        ws_new.title = str(group_key)[:31]

        # hard-coded values for the template file, please modify accordingly if needed
        # to replace the values in the template file, please modify the values in the code below
        ws_new.cell(row=3, column=writeline, value=group_key)

        ws_new.insert_rows(idx=writeline, amount=len(rows))
        for i, row in enumerate(rows, start=writeline):
            ws_new.cell(row=i, column=1, value=i - 4)
            for col_idx, value in enumerate(row, start=1):
                ws_new.cell(row=i, column=col_idx + 1, value=value)

    wb.remove(template_ws)
    wb.save(output_file)

    wb.close()


def main():
    """
    The main function to run the program.
    """
    args = get_args()

    grouped_data = extract_data(
        args.input_file,
        args.readline,
        args.date_column_index,
        args.read_columns
    )

    write_grouped_files(grouped_data, args.output_file, args.writeline, args.template_file)


if __name__ == "__main__":
    main()
