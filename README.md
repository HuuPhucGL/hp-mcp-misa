# hp-misa: MCP kết nối Claude với phần mềm kế toán MISA SME

`hp-misa` là một MCP server giúp Claude (Claude Code hoặc Claude desktop app) làm việc với dữ liệu
**MISA SME**, bản phần mềm kế toán cài trên máy tính. Anh chỉ cần nói bằng lời, ví dụ: "liệt kê chứng từ bán hàng
tháng 11 của khách hàng X, xuất ra Excel" hoặc "điền danh sách 30 khách hàng này vào file mẫu nhập khẩu MISA".

> ⚠️ **Tình trạng kiểm chứng:** đã kiểm thử 31/31 mục qua giao thức MCP thật, trên **SQL Server thật (LocalDB 2019)**
> với **một CSDL giả lập** (`tests/create_mock_db.sql`). **Chưa chạy trên dữ liệu MISA SME thật**, vì máy viết mã
> không cài MISA. MISA không công bố cấu trúc bảng nên MCP không cài sẵn tên bảng nào: Claude dò cấu trúc ngay
> trên máy khách bằng các tool `misa_list_tables`, `misa_describe_table` và `misa_search_columns`.

## Cách hoạt động

MISA SME **không có cổng lập trình (API) chính thức** cho bản cài trên máy. Dữ liệu kế toán nằm trong
**SQL Server** trên máy khách hoặc máy chủ (theo trang hỗ trợ MISA, bản SME 2023 dùng SQL Server 2014).

```
Claude ──MCP──► server.py (Python) ──► misa_worker.ps1 (PowerShell, System.Data.SqlClient) ──► SQL Server của MISA
```

- **Đọc:** truy vấn thẳng SQL Server, **chỉ đọc**, có 2 lớp bảo vệ:
  1. lọc câu lệnh: chỉ cho phép một câu `SELECT`/`WITH`, chặn `INSERT`, `UPDATE`, `DELETE`, `DROP`, `EXEC`, `INTO`…;
  2. câu lệnh chạy trong một giao dịch và **luôn được hoàn tác (rollback)**, nên dù lọt bộ lọc cũng không sửa được dữ liệu.
- **Ghi (cách chính, an toàn):** điền dữ liệu vào **file Excel mẫu nhập khẩu** tải từ MISA. Kế toán vào MISA, bấm
  *Nhập khẩu từ Excel* rồi chọn file. MISA tự kiểm tra và ghi sổ đúng nghiệp vụ.
- **Ghi thẳng SQL:** có, nhưng **tắt sẵn** (xem mục [Ghi thẳng SQL](#ghi-thẳng-sql-tắt-sẵn)).
- Kết nối dùng thư viện .NET có sẵn trong Windows, **không cần cài driver ODBC**.

## Yêu cầu trên máy khách

1. Máy có MISA SME, hoặc máy trạm kết nối được tới SQL Server của MISA.
2. Tài khoản Windows đang dùng **có quyền đọc** CSDL MISA. Nếu không, dùng tài khoản SQL do quản trị cấp
   (xem mục [Biến môi trường](#biến-môi-trường)).
3. Python 3.10 trở lên (python.org, khi cài nhớ tick "Add python.exe to PATH").
4. Claude desktop app (tab Code) hoặc Claude Code.

## Cài đặt

1. Tải mã về `C:\HP-MCP-MISA`:
   ```powershell
   git clone https://github.com/HuuPhucGL/hp-mcp-misa C:\HP-MCP-MISA
   ```
   Hoặc bấm *Code → Download ZIP* rồi giải nén.
2. Chạy script cài đặt:
   ```powershell
   powershell -ExecutionPolicy Bypass -File C:\HP-MCP-MISA\install.ps1
   ```
   Script tạo môi trường `.venv`, tìm SQL Server và ghi `hp-misa` vào `%USERPROFILE%\.claude.json`.
   File cấu hình cũ được sao lưu trước khi ghi. Nếu SQL Server nằm ở máy khác, thêm `-Server "TEN-MAY\TEN-INSTANCE"`.
3. Khởi động lại Claude, rồi gõ: **"kiểm tra kết nối MISA"**.
4. Muốn gỡ: `C:\HP-MCP-MISA\.venv\Scripts\python.exe C:\HP-MCP-MISA\register.py --remove`

## Danh sách công cụ

| Tool | Việc làm |
|---|---|
| `misa_ping` | Tìm MISA đã cài (registry, shortcut), các SQL Server trên máy, rồi kết nối thử |
| `misa_list_databases` | Liệt kê các CSDL (mỗi bộ dữ liệu kế toán MISA thường là một CSDL), kèm dung lượng |
| `misa_list_tables` | Liệt kê bảng, view kèm số dòng, có thể lọc theo tên |
| `misa_describe_table` | Cấu trúc bảng: cột, kiểu, khóa chính, khóa ngoại, vài dòng mẫu |
| `misa_search_columns` | Tìm cột theo tên trên mọi bảng, để dò cấu trúc MISA |
| `misa_query` | Truy vấn **chỉ đọc**, có tham số `@ten`. Số tiền giữ nguyên số lẻ |
| `misa_export_query` | Xuất kết quả truy vấn ra Excel `.xlsx` (số là số, ngày là ngày) hoặc `.csv` |
| `misa_read_import_template` | Đọc file mẫu nhập khẩu của MISA: sheet, dòng tiêu đề, cột bắt buộc `(*)` |
| `misa_fill_import_template` | **Ghi dữ liệu vào MISA (cách an toàn):** điền vào **bản sao** file mẫu, ghép theo tên cột, báo cột lạ và cột bắt buộc còn trống |
| `misa_backup_database` | Sao lưu CSDL `BACKUP … COPY_ONLY`, không làm xáo trộn lịch sao lưu của MISA |
| `misa_execute_write` | Ghi thẳng SQL. **TẮT SẴN**, tự sao lưu trước khi ghi |

Ví dụ câu lệnh cho Claude:
- "Kết nối MISA, liệt kê các bộ dữ liệu kế toán."
- "Tìm bảng chứa số chứng từ và ngày chứng từ, rồi cho anh tổng phát sinh Nợ TK 131 tháng 11/2026, xuất Excel."
- "Anh có file mẫu `Mau nhap khau khach hang.xlsx` tải từ MISA. Điền 20 khách hàng trong file `DS KH.xlsx` vào mẫu đó."

## Ghi thẳng SQL (tắt sẵn)

Ghi thẳng vào bảng MISA **bỏ qua mọi kiểm tra nghiệp vụ** của MISA, nên dễ lệch sổ sách (số dư, sổ cái, kho).
MISA cũng có thể từ chối hỗ trợ khi dữ liệu bị sửa ngoài phần mềm. Chỉ bật khi thật cần và đã hiểu rủi ro.
- **Cách bật:** thêm `"MISA_ALLOW_WRITE": "1"` vào mục `env` của `hp-misa` trong `%USERPROFILE%\.claude.json`.
- **Các lớp bảo vệ khi đã bật:**
  - mỗi lệnh phải có `confirm=True`, nghĩa là Claude phải hỏi và được anh đồng ý từng lệnh;
  - chỉ nhận **một** lệnh `INSERT`/`UPDATE`/`DELETE`/`MERGE`, và chặn `DROP`, `ALTER`, `EXEC`, `TRUNCATE`…;
  - **tự sao lưu CSDL** (`COPY_ONLY`) trước khi ghi;
  - lệnh chạy trong giao dịch: nếu số dòng bị ảnh hưởng vượt `max_affected` (mặc định 100) thì **hoàn tác** toàn bộ.

## Biến môi trường

| Biến | Ý nghĩa |
|---|---|
| `MISA_SQL_SERVER` | SQL Server của MISA, ví dụ `TEN-MAY\TEN-INSTANCE`. Không đặt thì tự chọn instance có chữ MISA |
| `MISA_SQL_USER`, `MISA_SQL_PASSWORD` | Đăng nhập bằng tài khoản SQL. Không đặt thì dùng tài khoản Windows. Mật khẩu chỉ nằm trong biến môi trường, không ghi ra file |
| `MISA_OUT_DIR` | Thư mục xuất Excel. Mặc định `Documents\HP-MISA-Ket-qua` |
| `MISA_ALLOW_WRITE` | `1` = bật ghi thẳng SQL. Mặc định tắt |

## Giới hạn (đọc kỹ)

- **Chưa chạy trên MISA thật.** Cấu trúc bảng MISA không được công bố và khác nhau giữa các bản (2019, 2020, 2022, 2023…).
  Claude sẽ dò ngay trên máy khách; kết quả tổng hợp số liệu **cần kế toán đối chiếu** với báo cáo trong MISA.
- **Tên instance SQL** của MISA: **cần kiểm tra** trên máy khách bằng `misa_ping`. Mã nguồn không giả định tên cố định.
- **Mẫu nhập khẩu:** chỉ đọc được `.xlsx`/`.xlsm`. Mẫu `.xls` cũ phải mở bằng Excel rồi *Lưu thành* `.xlsx`.
  Tên menu nhập khẩu trong MISA có thể khác theo phiên bản.
- **Sao lưu:** file `.bak` nằm **trên máy chủ SQL**, trong thư mục mà dịch vụ SQL Server ghi được.
- **Phạm vi:** MCP này không dùng cho MISA AMIS (bản online) hay MISA meInvoice; các bản đó có API riêng.

## Kiểm thử (cho người phát triển)

Cần SQL Server LocalDB, instance `HPMISATEST`:
```powershell
SqlLocalDB.exe create HPMISATEST -s
```
Chạy `tests/create_mock_db.sql` để tạo CSDL giả lập `HPMISA_GiaLap`. Đây **không phải cấu trúc MISA**.
Sau đó chạy bộ kiểm thử:
```powershell
C:\HP-MCP-MISA\.venv\Scripts\python.exe C:\HP-MCP-MISA\tests\smoke_test.py
```
Bộ kiểm thử gồm 31 mục: kết nối, cấu trúc, truy vấn tiếng Việt, độ chính xác số tiền, chặn lệnh ghi, rollback lớp 2,
xuất Excel/CSV, đọc và điền mẫu nhập khẩu (file mẫu gốc không bị sửa), sao lưu, và các lớp bảo vệ ghi thẳng.

## Bản quyền

Mã nguồn MIT. MISA, MISA SME là nhãn hiệu của Công ty Cổ phần MISA. Repo này không chứa phần mềm, dữ liệu
hay file mẫu nào của MISA.
