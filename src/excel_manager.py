from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment


BASE_DIR = Path(__file__).resolve().parent.parent

OUTPUT_DIR = BASE_DIR / "output"

OUTPUT_FILE = OUTPUT_DIR / "customers.xlsx"


def export_to_excel(customers):

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    data = []

    for index, customer in enumerate(customers, start=1):

        data.append({
            "ردیف": index,
            "نام و نام خانوادگی": customer["name"],
            "شماره تماس": customer["phone"],
            "آدرس": customer["address"]
        })

    df = pd.DataFrame(data)

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            index=False,
            sheet_name="مشتریان"
        )

    workbook = load_workbook(OUTPUT_FILE)
    worksheet = workbook.active

    worksheet.sheet_view.rightToLeft = True
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for cell in worksheet[1]:

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        cell.font = Font(
            name="Tahoma",
            bold=True,
            color="FFFFFF"
        )

        cell.alignment = Alignment(
            horizontal="center"
        )

    widths = {
        "A": 10,
        "B": 30,
        "C": 20,
        "D": 50
    }

    for column, width in widths.items():
        worksheet.column_dimensions[column].width = width

    for row in range(2, worksheet.max_row + 1):

        worksheet.cell(row, 3).number_format = "@"

        for cell in worksheet[row]:

            cell.font = Font(name="Tahoma", size=11)

            cell.alignment = Alignment(
                horizontal="right",
                vertical="center"
            )

    workbook.save(OUTPUT_FILE)

    return OUTPUT_FILE