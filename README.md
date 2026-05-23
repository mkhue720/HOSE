# Tool tìm ngày chào sàn HOSE

Tool Python tự động tìm ngày chào sàn hoặc ngày niêm yết của cổ phiếu trên HOSE bằng Google Search/AI Search, sau đó ghi kết quả trực tiếp vào Excel hoặc Google Sheets.

## Tính năng

- Tự động quét dữ liệu theo từng dòng trong file Excel hoặc Google Sheets.
- Chỉ xử lý các mã có `exchange = HOSE`.
- Tự động tìm và chuẩn hóa ngày về định dạng `dd/mm/yyyy`.
- Ghi kết quả vào cột G (`test`).
- Hỗ trợ 2 chế độ chạy: Excel và Google Sheets.

## Cấu trúc dự án

- `find_listed_date.py`: bản làm việc với file Excel `Book1.xlsx`.
- `find_listed_date_gsheet.py`: bản làm việc với Google Sheets.
- `run_find_listed_date.bat`: chạy nhanh bản Excel.
- `run_gsheet.bat`: chạy nhanh bản Google Sheets.
- `HUONG_DAN.txt`: hướng dẫn tạo `credentials.json` cho Google Sheets.

## Cấu hình sẵn

- Sheet mặc định: sheet đầu tiên trong spreadsheet
- Cột kết quả: cột G (`test`)

## Yêu cầu

- Python 3.10+.
- Chrome cài sẵn trên máy.
- Với bản Google Sheets: có `credentials.json` và lần đầu sẽ tạo `token.json`.

## Cài đặt

Tạo môi trường ảo và cài thư viện:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Chạy bản Excel

1. Đặt file `Book1.xlsx` cùng thư mục với script.
2. Chạy:

```bash
python find_listed_date.py
```

Hoặc double-click `run_find_listed_date.bat`.

## Chạy bản Google Sheets

1. Tạo `credentials.json` theo hướng dẫn trong `HUONG_DAN.txt`.
2. Đặt `credentials.json` cùng thư mục với `find_listed_date_gsheet.py`.
3. Chạy:

```bash
python find_listed_date_gsheet.py
```

Hoặc double-click `run_gsheet.bat`.

## Cấu trúc Google Sheets

- A: `no`
- B: `ticker`
- C: `company_name`
- D: `exchange`
- E: `listed_year`
- F: `Nguon tim`
- G: `test`

## Luồng Google Sheets

1. Tải OAuth credentials từ Google Cloud Console và đổi tên thành `credentials.json`.
2. Chạy script lần đầu để cấp quyền truy cập Google Sheets.
3. Token đăng nhập sẽ được lưu vào `token.json` để dùng cho các lần sau.

## Ghi chú

- Nếu cột G đã có dữ liệu, script sẽ bỏ qua dòng đó.
- Khi chạy bản Google Sheets, trình duyệt sẽ mở để đăng nhập Google và cấp quyền.
- Kết quả được ghi trực tiếp vào file hoặc spreadsheet hiện có, không tạo cấu trúc dữ liệu mới.
