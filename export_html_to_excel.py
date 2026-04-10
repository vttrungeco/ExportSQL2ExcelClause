import pyodbc
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont


# =========================================================
# 1. DATABASE CONFIG
# =========================================================
CONNECTION_STRING = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    "SERVER=192.xxx.xxx.xxx;"
    "DATABASE=WordingsDb;"
    "UID=mahoausername;"
    "PWD=mahoamakhau"
)


# =========================================================
# 2. HTML CONTENT -> RICHTEXT (XUỐNG DÒNG ĐÚNG EXCEL)
# =========================================================
def html_to_richtext(html: str) -> CellRichText:
    """
    Convert HTML <div>...</div> to RichText
    mỗi div = 1 dòng (newline nằm trong TextBlock)
    """
    rich = CellRichText()
    font = InlineFont()

    if not html:
        return rich

    soup = BeautifulSoup(html, "html.parser")
    divs = soup.find_all("div")

    if divs:
        for div in divs:
            text = div.get_text(" ", strip=True)
            if text:
                rich.append(TextBlock(text=text + "\n", font=font))
    else:
        text = soup.get_text("\n", strip=True)
        if text:
            rich.append(TextBlock(text=text, font=font))

    return rich


# =========================================================
# 3. MAIN EXPORT
# =========================================================
def main():
    conn = pyodbc.connect(CONNECTION_STRING)
    cursor = conn.cursor()

    cursor.execute("""
        SELECT		
			cs.ID,
            cs.CountID,
            cs.T4997_ItemKey ClauseCode,
            cs.ShortCode,
            cv.HeadingEnglish,
            cv.HeadingVietnamese,
            cv.ContentEnglish,
            cv.ContentVietnamese
        FROM ClauseInSchedules cs 
		  inner join Clauses c ON cs.T4997_ItemKey = c.ClauseCode AND cs.DOCIDNUM = '00632275'
        INNER JOIN ClauseVersions cv
            ON c.ClauseID = cv.ClauseID
           AND cv.VersionActivate = 1
           ORDER BY cs.ID
    """)
    #00632079-PAR #00632275-PPL

    rows = cursor.fetchall()

    wb = Workbook()
    ws = wb.active
    ws.title = "Clauses"

    # -------------------------
    # HEADER
    # -------------------------
    headers = ["STT", "CLAUSE CODE", "CONTENT ENG", "CONTENT VNS"]
    for col, h in enumerate(headers, start=1):
        ws.cell(row=1, column=col, value=h)

    # -------------------------
    # DATA
    # -------------------------
    row_idx = 2
    stt = 1
    prev_clause_code = None

    header_font = InlineFont(b=True)  # Header đậm

    for r in rows:
        # ===== DÒNG 1: HEADER =====
        ws.cell(row=row_idx, column=1, value=r.CountID)

        if r.ShortCode != prev_clause_code:
            ws.cell(row=row_idx, column=2, value=r.ShortCode)
            prev_clause_code = r.ShortCode

        # Header ENG
        cell_h_en = ws.cell(row=row_idx, column=3)
        cell_h_en.value = CellRichText(
            TextBlock(text=r.HeadingEnglish or "", font=header_font)
        )

        # Header VNS
        cell_h_vi = ws.cell(row=row_idx, column=4)
        cell_h_vi.value = CellRichText(
            TextBlock(text=r.HeadingVietnamese or "", font=header_font)
        )

        row_idx += 1

        # ===== DÒNG 2: CONTENT =====
        cell_c_en = ws.cell(row=row_idx, column=3)
        cell_c_en.value = html_to_richtext(r.ContentEnglish)
        cell_c_en.alignment = cell_c_en.alignment.copy(wrap_text=True)

        cell_c_vi = ws.cell(row=row_idx, column=4)
        cell_c_vi.value = html_to_richtext(r.ContentVietnamese)
        cell_c_vi.alignment = cell_c_vi.alignment.copy(wrap_text=True)

        row_idx += 1
        stt += 1

    # -------------------------
    # COLUMN WIDTH
    # -------------------------
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 15
    ws.column_dimensions["C"].width = 120
    ws.column_dimensions["D"].width = 120

    wb.save("Clauses PPL.xlsx")
    cursor.close()
    conn.close()

    print("✅ Export Clauses.xlsx thành công")


# =========================================================
# ENTRY POINT
# =========================================================
if __name__ == "__main__":
    main()