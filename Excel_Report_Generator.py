import csv
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def read_csv(file_path):
    with open(file_path, "r", newline="", encoding="utf-8-sig") as file:
        reader = csv.DictReader(file)

        if not reader.fieldnames:
            raise ValueError("The CSV file has no column headers.")

        headers = [name.strip() for name in reader.fieldnames]

        if any(not name for name in headers):
            raise ValueError("The CSV contains an empty column name.")

        if len(set(headers)) != len(headers):
            raise ValueError("The CSV contains duplicate column names.")

        rows = []

        for row in reader:
            cleaned_row = {
                key.strip(): (value.strip() if value else "")
                for key, value in row.items()
                if key is not None
            }

            if any(cleaned_row.values()):
                rows.append(cleaned_row)

        return headers, rows


def calculate_summary(headers, rows):
    summary = []

    for header in headers:
        values = []

        for row in rows:
            value = row.get(header, "")

            if value:
                try:
                    values.append(float(value))
                except ValueError:
                    pass

        if values:
            summary.append([
                header,
                len(values),
                min(values),
                max(values),
                sum(values) / len(values)
            ])

    return summary


def style_sheet(sheet):
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column in sheet.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)

        for cell in column:
            value = str(cell.value) if cell.value is not None else ""
            max_length = max(max_length, len(value))

        sheet.column_dimensions[column_letter].width = min(
            max_length + 2, 35
        )


def generate_report(input_path):
    input_path = Path(input_path).expanduser()

    if not input_path.is_file():
        print("Error: CSV file not found.")
        return

    if input_path.suffix.lower() != ".csv":
        print("Error: Please select a CSV file.")
        return

    output_path = input_path.with_name(
        f"{input_path.stem}_report.xlsx"
    )

    if output_path.exists():
        print(f"Error: Report already exists: {output_path}")
        print("Rename or move it before running again.")
        return

    try:
        headers, rows = read_csv(input_path)

        if not rows:
            print("Error: No data rows found.")
            return

        summary = calculate_summary(headers, rows)

        workbook = Workbook()

        data_sheet = workbook.active
        data_sheet.title = "Data"
        data_sheet.append(headers)

        for row in rows:
            data_sheet.append([
                row.get(header, "") for header in headers
            ])

        style_sheet(data_sheet)

        summary_sheet = workbook.create_sheet("Summary")
        summary_sheet.append([
            "Column",
            "Numeric Values",
            "Minimum",
            "Maximum",
            "Average"
        ])

        for item in summary:
            summary_sheet.append(item)

        style_sheet(summary_sheet)

        for row in summary_sheet.iter_rows(
            min_row=2, min_col=3, max_col=5
        ):
            for cell in row:
                cell.number_format = "0.00"

        workbook.save(output_path)

        print("\nExcel report generated successfully!")
        print(f"Source file : {input_path.name}")
        print(f"Data rows   : {len(rows)}")
        print(f"Report      : {output_path}")

    except (OSError, ValueError, csv.Error) as error:
        print(f"Could not generate report: {error}")


def main():
    print("=" * 45)
    print("          EXCEL REPORT GENERATOR")
    print("=" * 45)

    file_path = input(
        "\nEnter the full path to your CSV file: "
    ).strip().strip('"')

    if not file_path:
        print("No file path entered.")
        return

    generate_report(file_path)


if __name__ == "__main__":
    main()
