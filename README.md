# Tóm tắt Project: ExportSQL2ExcelClause

## Tổng quan
Đây là project Python dùng để xuất dữ liệu điều khoản bảo hiểm từ cơ sở dữ liệu SQL Server ra file Excel với định dạng rich text. Script chính `export_html_to_excel.py` truy vấn database (`WordingsDb`), xử lý nội dung HTML từ các phiên bản điều khoản, và tạo file Excel được format đẹp (`Clauses Commercial General Liability.xlsx`) với tiêu đề và nội dung tiếng Anh/Việt (heading in đậm, xuống dòng từ HTML `<div>`).

## Các thành phần chính
### Script chính (`export_html_to_excel.py`): ~100 dòng
1. **Kết nối Database**: Dùng `pyodbc` kết nối SQL Server (`192.168.0.15`, `WordingsDb`, tài khoản: `userlocal`).
2. **Truy vấn SQL**: Lấy phiên bản điều khoản đang active từ bảng `Clauses` + `ClauseVersions`, lọc theo `ProductOfLine IN (24)` (ghi chú khác: 18,25,28,24). Các trường: ID, mã code, heading, nội dung HTML Anh/Việt.
3. **Xử lý HTML**: `BeautifulSoup` parse HTML để trích xuất text blocks (xử lý `<div>` với xuống dòng).
4. **Tạo Excel**: `openpyxl` tạo workbook:
   - Cột: ClauseID, ClauseCode, ShortCode, Heading+Nội dung Anh (cột D), Heading+Nội dung Việt (cột E).
   - Cell rich text: Heading đậm + nội dung thường, giữ format xuống dòng.
   - Tự động set độ rộng cột (tối đa 120 cho nội dung).
5. **Output**: Lưu vào `Clauses Commercial General Liability.xlsx`. In thông báo thành công.

### Dependencies (`requirements.txt`):
```
openpyxl>=3.1.2
beautifulsoup4>=4.12.0
pyodbc>=5.0.1
```

## Các file Excel (output hoặc sample)
- `Clauses.xlsx`, `Clauses 1.xlsx`, `Clauses 2.xlsx`, `Clauses Commercial General Liability.xlsx`: File dữ liệu điều khoản đã xuất.

## Mục đích/Sử dụng
Tự động hóa xuất điều khoản hợp đồng bảo hiểm (ví dụ: wordings Commercial General Liability) từ DB ra Excel, hỗ trợ song ngữ. Hardcode cho dòng sản phẩm cụ thể. Chạy bằng `python export_html_to_excel.py` (cần quyền truy cập DB và ODBC driver).

## Điểm mạnh
- Cấu trúc sạch, xử lý rich text tốt, hỗ trợ song ngữ.
## Gợi ý cải tiến
- Cấu hình DB creds/query linh hoạt.
- Xử lý lỗi.
- Hỗ trợ nhiều dòng sản phẩm.
