"""
这是一个脚本, 用于从一个 xlsx 文件中读取数据, 并按照指定的列进行分组和求和, 然后将结果写入到另一个 xlsx 文件中.

使用方法:
1. 运行 `pip install openpyxl` 安装 openpyxl 库.
2. 修改 `main.py` 中的 `get_args()` 函数, 使其能够正确解析命令行参数.
3. 运行 `python main.py` 即可.

命令行参数:
- `--input_file`: 输入 xlsx 文件路径, 默认为 `data/领料总表.xlsx`.
- `--output_file`: 输出 xlsx 文件路径, 默认为 `output.xlsx`.
- `--group_by`: 一个或多个列索引, 用空格分隔, 用于对数据进行分组.
- `--sum_col`: 一个列索引, 用于对数据进行求和.
- `--readline`: 一个整数, 用于指定从哪一行开始读取数据. 默认为 2.

示例:
python main.py --input_file data/input.xlsx --output_file output.xlsx --group_by 0 1 2 --sum_col 5 --readline 2

作者：小红书ID：@极客食堂

原创不易，@极客食堂，转载请注明出处！ 保留所有权利 原创教程：请查看原文链接
"""
import argparse
from openpyxl import load_workbook, Workbook
from collections import defaultdict


def get_args():
    """
    Get the command line arguments.
    args:
        input_file: The path to the input xlsx file.
        output_file: The path to the output xlsx file.
        group_by: A list of column indices to group the data by.
        sum_col: The column index to sum the data by.
        readline: The row index to start reading the data.
    """
    parser = argparse.ArgumentParser(description="Group and sum data from an xlsx file.")

    parser.add_argument("--input_file", default="data/领料总表.xlsx", help="The input file containing the data.")
    parser.add_argument("--output_file", default="output.xlsx", help="The output file to be generated.")
    parser.add_argument("--group_by", nargs='+', type=int, required=True, help="The column index to group the data by.")
    parser.add_argument("--sum_col", type=int, default=5, help="The column index to sum the data by.")
    parser.add_argument("--readline", type=int, default=2)

    return parser.parse_args()


def read_xlsx_file(xlsx_path, group_by, raadline: int, sum_col):
    """
    Read the xlsx file and return a dictionary containing the data.
    args:
        xlsx_path: The path to the xlsx file.
        group_by: A list of column indices to group the data by.
        raadline: The row index to start reading the data.
        sum_col: The column index to sum the data by.
    """
    wb = load_workbook(filename=xlsx_path, read_only=True)
    sheet = wb.active

    data = defaultdict(dict)
    for row in sheet.iter_rows(min_row=raadline, values_only=True):
        key = (row[i] for i in group_by)
        if key in data:
            data[key][sum_col] += int(row[sum_col])
        else:
            data[key] = row

    wb.close()

    return data


def main():
    """
    The main function to run the program.
    writes the output to xlsx file.
    The output file contains the data grouped by the specified columns and summed by the specified column.
    The output file contains the following columns:
        工单号, 单位, 物料编号, 总数
    The output file is saved to the specified output file.
    """
    args = get_args()

    # hard-coded row offsets for the output file, please adjust if necessary
    ROW_OFFSETS = {
        '工单号': 0,
        '单位': 1,
        '物料编号': 2,
        '总数': 5
    }
    # read the data from the xlsx file and group it by the specified columns
    # sum the data by the specified column
    data = read_xlsx_file(args.input_file, args.group_by, args.readline, args.sum_col)

    # write the output to xlsx file
    wb = Workbook()
    sheet = wb.active

    # write the header row
    for index, (title, _) in enumerate(ROW_OFFSETS.items()):
        sheet.cell(row=1, column=index + 1, value=title)

    # write the data rows
    for r, (_, row) in enumerate(data.items()):
        for c, (k, v) in enumerate(ROW_OFFSETS.items()):
            sheet.cell(row=r + 2, column=c + 1, value=row[v])

    # save the output file
    wb.save(args.output_file)
    wb.close()


if __name__ == "__main__":
    main()
