import argparse
import os

from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side, Alignment
from openpyxl.utils import get_column_letter


def get_args():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data_dir", default="./data", help="The directory of data.")
    parser.add_argument("--read_sheet_name", default="info", help="The name of the data sheet.")
    parser.add_argument("--write_sheet_name", default="label", help="The name of the result sheet.")
    parser.add_argument("--readline", default=2, type=int, help="The line number to start reading data.")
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


def read_xlsx_file(xlsx_path, read_sheet_name, readline):
    """
    Read data from a xlsx file.
    args:
        xlsx_path: The path of the xlsx file.
        read_sheet_name: The name of the data sheet.
        readline: The line number to start reading data.
    returns:
        A list of dictionaries, each dictionary represents a row of data.
        The keys of the dictionary are the column names and the values are the corresponding values.
        The 'brand', 'typ', 'pn', 'lotno', 'date', and 'quantity' keys are required.
    """
    COL_MAPPING = {
        'brand': 'A',
        'typ': 'B',
        'pn': 'C',
        'lotno': 'D',
        'date': 'E',
        'quantity': 'F'
    }

    info_book = load_workbook(xlsx_path)
    ws = info_book[read_sheet_name]

    info = []
    for row in range(readline, ws.max_row + 1):
        row_data = {key: ws[f"{col}{row}"].value for key, col in COL_MAPPING.items()}

        if row_data['brand']:
            row_data['brand'] = row_data['brand'].upper()

        if row_data['date']:
            row_data['date'] = row_data['date'].date()

        row_data['quantity'] = f"{row_data['quantity']} pcs" if row_data['quantity'] else "0 pcs"

        info.append(row_data)

    return info


def write_xlsx_file(xlsx_path, write_sheet_name, data):
    """
    Write data to a xlsx file.
    The data is written to a new sheet or an existing sheet with the specified name.
    If the sheet does not exist, it will be created.

    args:
        xlsx_path: The path of the xlsx file.
        write_sheet_name: The name of the result sheet.
        data: A list of dictionaries, each dictionary represents a row of data.
              The keys of the dictionary are the column names and the values are the corresponding values.
    """
    ROW_OFFSETS = {
        'brand': 0,
        'typ': 1,
        'pn': 2,
        'lotno': 3,
        'date': 4,
        'quantity': 5
    }

    label_book = load_workbook(xlsx_path)
    ws = label_book[write_sheet_name] if write_sheet_name in label_book.sheetnames else label_book.create_sheet(write_sheet_name)

    # Set the column width and border for the header and data cells.
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_font = Font(bold=True, size=12)
    data_font = Font(name='Calibri', size=11)

    data_index = 0
    rows_needed = (len(data) + 2) // 3

    for col in range(2, 9, 3):
        for row in range(1, rows_needed * 7, 7):
            if data_index >= len(data):
                break

            current_data = data[data_index]
            for field, offset in ROW_OFFSETS.items():
                # fill in the header cells
                field_cell = ws.cell(row=row + offset, column=col - 1)
                field_cell.value = field.title()
                field_cell.font = header_font
                field_cell.alignment = Alignment(horizontal='right')
                field_cell.border = thin_border

                # fill in the data cells
                value_cell = ws.cell(row=row + offset, column=col)
                value_cell.value = current_data.get(field)
                value_cell.font = data_font
                value_cell.alignment = Alignment(horizontal='left')
                value_cell.border = thin_border

                if value_cell.value:
                    if field == "date":
                        value_cell.number_format = "YYYY-MM-DD"
                    elif field == "quantity":
                        value_cell.value = f"{value_cell.value} pcs"

            data_index += 1

    # Set the column width for all columns.
    for col in range(1, ws.max_column + 1):
        column_letter = get_column_letter(col)
        column_width = max(len(str(cell.value)) for cell in ws[column_letter]) + 3
        ws.column_dimensions[column_letter].width = column_width

    label_book.save(xlsx_path)


def main():
    """
    The main function of the program.
    It reads data from all xlsx files in the data directory and prints the result.
    """
    args = get_args()
    for xlsx_file in iter_xlsx_files(args.data_dir):
        data = read_xlsx_file(xlsx_file, args.read_sheet_name, args.readline)
        write_xlsx_file(xlsx_file, args.write_sheet_name, data)


if __name__ == "__main__":
    main()
