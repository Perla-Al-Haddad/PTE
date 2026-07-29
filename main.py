import camelot
from pathlib import Path
from openpyxl import Workbook


input_dir = Path("data/input")
output_dir = Path("data/output")
output_dir.mkdir(exist_ok=True)


for input_pdf in input_dir.glob("*.pdf"):

    print(f"Processing {input_pdf.name}...")

    output_excel = output_dir / f"{input_pdf.stem}.xlsx"

    tables = camelot.read_pdf(str(input_pdf), pages="all", flavor="lattice")

    wb = Workbook()
    wb.remove(wb.active)

    for i, table in enumerate(tables):

        ws = wb.create_sheet(title=f"Table_{i+1}")

        df = table.df

        cleaned_rows = [
            row.tolist()
            for _, row in df.iterrows()
            if any(str(cell).strip() for cell in row)
        ]

        for row in cleaned_rows:
            ws.append(row)

        # Merge horizontally
        for r in range(1, ws.max_row + 1):
            c = 1

            while c <= ws.max_column:
                value = ws.cell(r, c).value

                if value not in (None, ""):
                    end = c

                    while end + 1 <= ws.max_column and ws.cell(r, end + 1).value in (
                        None,
                        "",
                    ):
                        end += 1

                    header_row = 1

                    header_end = c

                    while header_end + 1 <= ws.max_column and ws.cell(
                        header_row, header_end + 1
                    ).value in (None, ""):
                        header_end += 1

                    if end > c and header_end > c:
                        ws.merge_cells(
                            start_row=r,
                            start_column=c,
                            end_row=r,
                            end_column=min(end, header_end),
                        )

                    c = end + 1
                else:
                    c += 1

    wb.save(output_excel)

    print(f"  -> Saved to {output_excel.name}")

print("Done!")
