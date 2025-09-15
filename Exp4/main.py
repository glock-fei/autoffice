"""
这是一个脚本，用于合并 PDF 文件。

使用方法：
1. 运行 `pip install pypdf` 安装 pypdf 库。
2. 修改 `main.py` 中的 `input_dir`、`output`、`pages` 参数。

参数说明：
- `input_dir`：输入目录，默认为 `./data`。
- `output`：输出文件路径，默认为 `./output/merged.pdf`。
- `pages`：要合并的页码
- `import_outline`：是否导入源文件的原有书签，默认为 `False`。

用法示例：
python main.py -i ./data -o ./output/merged.pdf -p 1 2 3 4 5 -n

作者：小红书ID：@极客食堂

原创不易，@极客食堂，转载请注明出处！ 保留所有权利 原创教程：请查看原文链接
"""
import argparse
import os
from pypdf import PdfWriter


def get_args():
    parser = argparse.ArgumentParser(description="Merge PDF files into one file.")

    parser.add_argument("-i", "--input_dir", default="./data", help="The directory of input data.")
    parser.add_argument("-o", "--output", default="./output/merged.pdf", help="The path of the output file.")
    parser.add_argument("-p", "--pages", nargs='+', type=int, required=True, help="The pages to be merged.")
    parser.add_argument("-n", "--import_outline", action="store_true", help="Import the outline from the input files.")
    return parser.parse_args()


def iter_pdf_files(input_dir):
    """
    Iterate over all PDF files in the input directory.
    args:
        input_dir: The directory of input data.
    """
    for root, _, files in os.walk(input_dir):
        for filename in files:
            if filename.lower().endswith('.pdf'):
                yield os.path.join(root, filename)


def check_output_dir(output):
    """
    Check if the output directory exists, and create it if not.
    args:
        output: The path of the output file.
    """
    output_dir = os.path.dirname(output)

    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir)

    return output


def main():
    """
    The main function of the program.
    It iterates over all PDF files in the input directory, and merges them into one file.
    The output file is saved to the output directory.
    """
    args = get_args()

    merger = PdfWriter()

    for pdf_file in iter_pdf_files(args.input_dir):
        merger.append(pdf_file, pages=args.pages, import_outline=args.import_outline)

    merger.write(check_output_dir(args.output))
    merger.close()


if __name__ == "__main__":
    main()
