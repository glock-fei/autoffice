"""
这是一个脚本, 用于从一个 xlsx 文件中读取数据, 并按照指定列进行分组和求和, 然后使用 matplotlib 绘制图表.

使用方法:
1. 下载并安装 Python 3.x 环境
2. 安装 pandas, matplotlib 库: pip install pandas matplotlib
3. 运行命令行: python main.py
4. 根据提示输入参数, 按回车键确认
5. 等待程序运行完成, 然后会生成一个柱状图, 显示分组数据和总和

参数说明:
- input_file: 输入文件路径, 默认为 "销售数据.xlsx"
- sheet_name: 工作表名称, 默认为 0 (表示第一个工作表)
- header: 表头行数, 默认为 0 (表示第一行)
- group_column: 分组列序号, 默认为 2 (表示第三列)
- sum_column: 求和列序号, 默认为 8 (表示第九列)
- title: 图表标题, 默认为 "分组数据柱形图"
- xlabel: x 轴标签, 默认为 "类别组合"
- ylabel: y 轴标签, 默认为 "总和"

作者：小红书ID：@极客食堂

原创不易，@极客食堂，转载请注明出处！ 保留所有权利 原创教程：请查看原文链接
"""
import argparse

import pandas as pd
from matplotlib import pyplot as plt, rcParams


def get_args():
    """
    Get the arguments from command line.
    args:
        input_file: The input file containing the data.
        sheet_name: The sheet name of the input file.
        header: The row number of the header.
        group_column: The column number of the group column.
        sum_column: The column number of the sum column.
        title: The title of the chart.
        xlabel: The xlabel of the chart.
        ylabel: The ylabel of the chart.
    """
    parser = argparse.ArgumentParser(description="Group and sum data from an xlsx file.")

    parser.add_argument("--input_file", default="data/销售数据.xlsx", help="The input file containing the data.")
    parser.add_argument("--sheet_name", default=0, help="The sheet name of the input file.")
    parser.add_argument("--header", default=0, help="The row number of the header.")
    parser.add_argument("--group_column", type=int, default=2, help="The column number of the group column.")
    parser.add_argument("--sum_column", type=int, default=8, help="The column number of the sum column.")
    parser.add_argument("--title", default="分组数据柱形图", help="The title of the chart.")
    parser.add_argument("--xlabel", default="类别组合", help="The xlabel of the chart.")
    parser.add_argument("--ylabel", default="总和", help="The ylabel of the chart.")

    return parser.parse_args()


def create_matplotlib_pie(data, title, xlabel, ylabel):
    """
    Create a bar chart with the given data, title, xlabel, and ylabel.
    reference: https://matplotlib.org/stable/gallery/index.html
    The data should be a pandas Series object.

    Args:
        data: The data to be plotted.
        title: The title of the chart.
        xlabel: The xlabel of the chart.
        ylabel: The ylabel of the chart.
    """
    rcParams['font.sans-serif'] = ['SimHei', 'Arial Unicode MS']
    rcParams['axes.unicode_minus'] = False

    colors = plt.cm.tab20.colors

    plt.figure(figsize=(12, 8))
    bars = plt.bar(range(len(data)), data.values, color=colors[:len(data)])

    plt.legend(bars, data.index, bbox_to_anchor=(1.05, 1), loc='upper left', borderaxespad=0)
    plt.subplots_adjust(right=0.8)

    plt.title(title)
    plt.xlabel(xlabel)
    plt.ylabel(ylabel)

    plt.xticks([])
    plt.tight_layout()
    plt.show()


def read_xlsx_file(xlsx_path, header=0, sheet_name=0, group_column=2, sum_column=8):
    """
    Read data from a xlsx file.
    This function is used to read data from a xlsx file with the given header, sheet_name, group_column, and sum_column.
    The data is grouped by the group_column and summed up by the sum_column.

    Args:
        xlsx_path: The path of the xlsx file.
        header: The row number of the header.
        sheet_name: The sheet name of the input file.
        group_column: The column number of the group column.
        sum_column: The column number of the sum column.
    """
    df = pd.read_excel(xlsx_path, header=header, sheet_name=sheet_name)

    data = df.groupby([df.columns[group_column]])[df.columns[sum_column]].sum()

    return data


def main():
    """
    The main function of the program.
    """
    args = get_args()
    data = read_xlsx_file(args.input_file, args.header, args.sheet_name, args.group_column, args.sum_column)
    create_matplotlib_pie(data, args.title, args.xlabel, args.ylabel)


if __name__ == "__main__":
    main()
