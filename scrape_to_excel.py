import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import sys


def scrape_table_to_excel(url: str, output_file: str = "output.xlsx", table_index: int = 0):
    """
    Scrapes an HTML table from a webpage and saves it to an Excel file.

    Args:
        url: The URL of the webpage to scrape.
        output_file: The name of the Excel file to save (default: output.xlsx).
        table_index: Which table to scrape if the page has multiple (0-based, default: 0).
    """
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        )
    }

    print(f"Fetching: {url}")
    response = requests.get(url, headers=headers, timeout=15)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    tables = soup.find_all("table")

    if not tables:
        print("No tables found on the page.")
        return

    if table_index >= len(tables):
        print(f"Table index {table_index} out of range. Found {len(tables)} table(s).")
        return

    print(f"Found {len(tables)} table(s). Using table index {table_index}.")
    table = tables[table_index]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Scraped Data"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_idx, row in enumerate(table.find_all("tr"), start=1):
        cells = row.find_all(["th", "td"])
        for col_idx, cell in enumerate(cells, start=1):
            text = cell.get_text(strip=True)
            excel_cell = ws.cell(row=row_idx, column=col_idx, value=text)

            if cell.name == "th" or row_idx == 1:
                excel_cell.font = header_font
                excel_cell.fill = header_fill
                excel_cell.alignment = center_align

    # Auto-fit column widths
    for column in ws.columns:
        max_length = max((len(str(cell.value or "")) for cell in column), default=0)
        ws.column_dimensions[column[0].column_letter].width = min(max_length + 4, 50)

    wb.save(output_file)
    print(f"Data saved to: {output_file}")
    print(f"Rows: {ws.max_row}, Columns: {ws.max_column}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python scrape_to_excel.py <URL> [output_file.xlsx] [table_index]")
        print("Example: python scrape_to_excel.py https://example.com/data output.xlsx 0")
        sys.exit(1)

    url = sys.argv[1]
    output = sys.argv[2] if len(sys.argv) > 2 else "output.xlsx"
    index = int(sys.argv[3]) if len(sys.argv) > 3 else 0

    scrape_table_to_excel(url, output, index)
