# Tool Tự Động Phân Chia Hồ Sơ Theo Ngày

Ứng dụng Streamlit tự động phân chia hồ sơ theo ngày và tra cứu cán bộ quản lý (CBQL) dựa trên mã số thuế.

## Tính năng

- ✅ Tự động tra cứu cán bộ quản lý (CBQL) từ mã số thuế trong file danh bạ phân công
- ✅ Phân chia hồ sơ theo ngày nhận
- ✅ Hỗ trợ upload nhiều file hồ sơ cùng lúc
- ✅ Hiển thị thống kê và phân bổ theo CBQL
- ✅ Tải xuống kết quả theo từng ngày hoặc tất cả

## Cài đặt

1. Cài đặt các thư viện cần thiết:
```bash
pip install -r requirements.txt
```

## Sử dụng

1. Chạy ứng dụng:
```bash
streamlit run app.py
```

2. Trong giao diện web:
   - **Bước 1:** Upload file danh bạ phân công (.xls hoặc .xlsx) ở sidebar
   - **Bước 2:** Chọn phương thức nhập file hồ sơ:
     - Upload file: Tải file hồ sơ từ máy tính
     - Chọn từ thư mục: Chọn file hồ sơ có sẵn trong thư mục hiện tại
   - **Bước 3:** Nhấn nút "Xử lý và Phân chia"
   - **Kết quả:** Xem và tải xuống hồ sơ đã được phân chia theo ngày và gán CBQL

## Cấu trúc file

- `app.py`: Ứng dụng Streamlit chính
- `requirements.txt`: Danh sách các thư viện Python cần thiết
- `danh bạ phân công.xls`: File danh bạ chứa thông tin mã số thuế và CBQL
- `hồ sơ ngày *.XLSX`: Các file hồ sơ cần phân chia

## Lưu ý

- File danh bạ phân công phải có cột chứa mã số thuế và cột CBQL
- File hồ sơ phải có cột chứa mã số thuế và cột ngày nhận
- Ứng dụng tự động nhận diện các tên cột phổ biến

