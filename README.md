# Phân công giảng dạy Trí tuệ nhân tạo

**THPT Ngô Quyền – Đà Nẵng**

Ứng dụng đọc bảng phân công giáo viên của trường và đề xuất lịch dạy chuyên đề **Trí tuệ nhân tạo (TTNT)** cho khối 10, 11 và 12, mỗi khối 12 tiết. Kết quả cho biết từng bài, nhóm phụ trách và số lớp nhóm đó nhận. Nhà trường xem đề xuất, xác nhận điều kiện dạy thay và chọn giáo viên cụ thể.

## Cài đặt và chạy trên Windows

Dùng **Python 3.12**. Lần đầu cài đặt, mở PowerShell trong thư mục dự án và chạy hai lệnh sau để tạo môi trường Python riêng và cài thư viện.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Mở [`mo_giao_dien.cmd`](mo_giao_dien.cmd) để chạy chương trình. Giao diện sẽ mở trong trình duyệt. Nếu cần tự mở trình duyệt, chạy lệnh dưới đây và truy cập địa chỉ hiện trong terminal.

```powershell
.\.venv\Scripts\python.exe gui_ttnt.py --no-browser
```

## Dùng giao diện

1. Bấm **Chọn tệp phân công** và tải bảng phân công hiện tại của trường. Có thể bấm **Tải tệp mẫu** để thử với Excel minh họa.
2. Chọn **Tự cân bằng** để ưu tiên nhóm phù hợp với từng bài rồi cân đối theo tải dạy. Nếu trường đã có mục tiêu riêng, chọn **Theo tỷ lệ của trường** và nhập tỷ lệ cho **Tin**, **Khoa học tự nhiên** và **Khoa học xã hội**. Chương trình tìm phương án gần tỷ lệ đó trong phạm vi nhóm có thể đảm nhiệm.
3. Bấm **Tạo đề xuất**. Xem số tiết theo nhóm, bảng **Giáo viên và tải đang dạy** và **Lịch dạy tổng quát**. Dùng bộ lọc để xem riêng từng khối.
4. Bấm **Tải bảng Excel** khi phương án đã xếp đủ tiết. Tệp có một trang **Tổng quát** và một trang cho mỗi khối có trong phương án. Các trang theo khối có thêm mã yêu cầu cần đạt (YCCĐ) và mạch nội dung.

## Tệp đầu vào và API key

Giao diện nhận tệp tối đa **12 MB** khi chạy trên máy.

| Loại tệp | Cách chương trình đọc |
| --- | --- |
| Excel `.xlsx` đúng bố cục bảng phân công hoặc theo mẫu `Giao_vien` và `Phan_cong` | Đọc trực tiếp trên máy. |
| PDF có lớp văn bản và bảng kẻ ô theo mẫu THPT Ngô Quyền | Đọc trực tiếp trên máy bằng `pdfplumber`. |
| PDF dạng ảnh scan, Excel khác bố cục, Word, CSV, TSV, TXT hoặc ảnh PNG, JPG, WebP | Có thể đọc bằng **Trích xuất bằng OpenAI**. |

API key chỉ dùng cho **Trích xuất bằng OpenAI**. Nhập key trên giao diện hoặc đặt biến môi trường `OPENAI_API_KEY` trước khi chạy. Tệp được gửi đến OpenAI khi bấm nút trích xuất. Có thể đặt `OPENAI_TTNT_MODEL` để chọn model khác hỗ trợ định dạng tệp đang dùng và đầu ra có cấu trúc.

Nếu có mục cần kiểm tra, mở **Chi tiết đối chiếu** và **Xem dữ liệu đã đọc**. Khi bảng trích xuất đang chờ xác nhận, bấm **Dùng dữ liệu này** để tiếp tục. Muốn chỉnh lại dữ liệu, bấm **Tải bảng đã đọc**, sửa trong Excel rồi chọn lại tệp đã sửa.

## Cách đọc kết quả

- **Ưu tiên** là số tiết giao cho nhóm được chọn đầu tiên về chuyên môn trong [rulebase](rulebase_chuyen_de_ai.md). **Dạy thay** là số tiết giao theo phương án thay thế. Cột **Ghi chú/yêu cầu** ghi điều kiện của nhóm dạy thay và cho biết trường có cần xác nhận hay không.
- Bảng **Giáo viên và tải đang dạy** ghi tải hiện tại theo đơn vị của tệp đầu vào. Số tiết TTNT đề xuất tính theo **năm học**. Với đầu vào theo tuần, nhà trường cần chốt quỹ tiết trước khi áp dụng phương án.
- Lịch tổng quát gộp theo khối. Ví dụ, nếu một tiết của khối 10 được giao cho nhóm Tin ở 10 lớp thì được tính là **10 tiết phân công**. Các dòng **Chưa phân công** ghi số lớp còn thiếu và lý do.

## Cấu trúc repo

| Tệp hoặc thư mục | Vai trò |
| --- | --- |
| [`gui/`](gui/) | Giao diện HTML, CSS và JavaScript. |
| [`gui_ttnt.py`](gui_ttnt.py) | Máy chủ cục bộ, nhận tệp và trả kết quả cho giao diện. |
| [`app.py`](app.py), [`vercel.json`](vercel.json) | Điểm khởi chạy và cấu hình Vercel, dùng cùng backend xử lý tệp với bản cục bộ. |
| [`nhap_bang_tuan.py`](nhap_bang_tuan.py), [`nhap_pdf.py`](nhap_pdf.py) | Đọc Excel theo tuần, đọc PDF theo mẫu của trường và chuẩn hóa dữ liệu. |
| [`trich_xuat_openai.py`](trich_xuat_openai.py) | Đọc tệp qua OpenAI khi người dùng chọn tính năng trích xuất. |
| [`rulebase_chuyen_de_ai.md`](rulebase_chuyen_de_ai.md) | Quy tắc cho 36 tiết, gồm căn cứ chọn nhóm ưu tiên và điều kiện của từng nhóm dạy thay. |
| [`phan_cong_ttnt.py`](phan_cong_ttnt.py) | Đọc rulebase, tối ưu phương án bằng SciPy và xuất Excel. |
| [`outputs/ttnt-20261201/`](outputs/ttnt-20261201/) | [Tệp đầu vào minh họa](outputs/ttnt-20261201/mau_phan_cong.xlsx) và [kết quả Excel mẫu](outputs/ttnt-20261201/khung_ttnt_minh_hoa.xlsx). |

## Chạy bằng dòng lệnh

Dùng các lệnh sau nếu cần tạo hoặc xử lý bảng Excel theo mẫu năm học.

```powershell
.\.venv\Scripts\python.exe phan_cong_ttnt.py mau mau_phan_cong.xlsx
.\.venv\Scripts\python.exe phan_cong_ttnt.py chay mau_phan_cong.xlsx khung_ttnt.xlsx
```

Trong mẫu này, **`Giao_vien`** chứa nhóm và mức tiết tối đa năm học của từng giáo viên. **`Phan_cong`** chứa môn, lớp và số tiết đã giao trong năm. Trang **`Dieu_kien`** dùng `Có` để xác nhận hoặc `Không` để loại một cặp mã tiết và nhóm. Lệnh `chay` chỉ xét nhóm dạy thay được xác nhận `Có`.

## Triển khai web

Kết nối dự án Vercel với repo GitHub này và chọn nhánh sản xuất `main`. Trong phần cài đặt Vercel, đặt **Root Directory** là thư mục gốc của repo, chọn **Flask** và dùng thiết lập mặc định cho **Build Command** và **Output Directory**. Điểm khởi chạy là `app.py`. Nếu bản cũ trỏ vào thư mục `gui/`, cập nhật cài đặt rồi triển khai lại để Vercel đưa các API Python vào bản dựng.

Bản web đọc PDF theo mẫu trường và lập bảng trên máy chủ Vercel bằng cùng rulebase với bản cục bộ. Giới hạn tải lên mặc định của bản web là **4,5 MB**, còn bản cục bộ nhận tối đa **12 MB**. API key dùng riêng cho nút **Trích xuất bằng OpenAI**, nhập qua giao diện hoặc cấu hình bằng biến `OPENAI_API_KEY` của môi trường triển khai.
