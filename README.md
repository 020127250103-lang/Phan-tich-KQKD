# 📊 Web App Phân Tích Hiệu Quả Kinh Doanh E-commerce (Streamlit)

Ứng dụng web tương tác được xây dựng bằng **Streamlit** dựa trên notebook `Phan_tich_hieu_qua_kinh_doanh_Ecommerce.ipynb`, giúp tự động đọc bảng kê chi tiết hóa đơn (`.xlsx`, `.xls`, `.csv`), phân tích doanh thu theo nhãn hàng/sàn, xếp hạng Top SKU theo kỳ, theo dõi xu hướng theo tháng, sinh nhận xét/cảnh báo tự động và xuất báo cáo Excel chuẩn hóa.

## ✨ Tính năng nổi bật

- **Đọc file thông minh & tương thích dữ liệu thực tế:**
  - Tự động nhận diện định dạng thật của file Excel (xử lý được cả file `.xlsx` đổi đuôi `.xls` như `TOP 5 MA HANG.xls` lẫn file `.xls` cũ và `.csv` tiếng Việt).
  - Tự động dò đúng **sheet dữ liệu** (ví dụ `Bảng kê chi tiết HĐ đã sử dụng`) và **dòng tiêu đề** (ví dụ dòng 5).
  - Tự động ánh xạ tên cột (hỗ trợ cả tiếng Việt có dấu/không dấu và tiếng Anh), kèm giao diện ghi đè thủ công ở thanh bên nếu file có tên cột đặc biệt.
- **Lọc & làm sạch linh hoạt:**
  - Mặc định lọc theo cột `Sử dụng làm data phân tích` (nếu có).
  - Tùy chọn loại trừ dòng hàng khuyến mại (`Hàng KM`) hoặc tách riêng dòng đã phân loại sàn.
  - Bộ lọc tương tác theo **khoảng thời gian**, **sàn/kênh bán**, **nhãn hàng**, và **tìm nhanh SKU / tên sản phẩm**.
- **5 khu vực báo cáo trực quan (Plotly):**
  1. **Tổng quan & Cơ cấu:** KPI doanh thu, sản lượng, SKU, nhãn hàng, sàn, hóa đơn; biểu đồ Top 10 nhãn hàng, cơ cấu sàn và phân bổ Nhãn hàng × Sàn.
  2. **Top SKU bán chạy:** Xếp hạng theo tháng, quý, bán niên, năm (tùy chọn Top `3–20` và xếp hạng theo **Số lượng bán** hoặc **Doanh thu**).
  3. **Xu hướng doanh thu:** Biểu đồ đường doanh thu theo tháng, tăng trưởng MoM (%) và cột chồng theo sàn hoặc nhãn hàng.
  4. **Nhận xét & Cảnh báo tự động:** Cảnh báo tập trung nhãn hàng (≥ 50%), tập trung kênh bán (≥ 70%), biến động tháng đầu/cuối, đỉnh/đáy doanh thu, lưu ý dòng chưa phân loại và hàng khuyến mại doanh thu = 0.
  5. **Dữ liệu & Xuất báo cáo:** Tải báo cáo Excel `.xlsx` gồm đầy đủ các sheet như notebook (có định dạng tiêu đề, auto-filter, freeze panes, định dạng số) và file `.csv` (UTF-8-SIG).

## 📁 Cấu trúc thư mục khi đẩy lên GitHub

```text
your-repo/
├── app.py
├── requirements.txt
├── README.md
└── TOP 5 MA HANG.xls   # (Tùy chọn - xem lưu ý bảo mật bên dưới)
```

> **⚠️ Lưu ý bảo mật quan trọng:** File hóa đơn gốc (`TOP 5 MA HANG.xls`) có thể chứa thông tin khách hàng (tên, địa chỉ, CCCD/MST...). **Không nên tải file dữ liệu thật lên GitHub Public.**
> - Nếu repository là **Public**: chỉ tải `app.py`, `requirements.txt`, `README.md`, sau đó **tải file dữ liệu trực tiếp trên giao diện web** khi sử dụng.
> - Nếu bạn muốn ứng dụng tự nạp file sẵn khi mở, hãy để repository ở chế độ **Private** hoặc ẩn danh/xóa các cột thông tin cá nhân trước khi upload.

## 🚀 Chạy thử trên máy cá nhân (Local)

1. Cài đặt Python **3.10+** (khuyến nghị Python 3.11 hoặc 3.12).
2. Cài đặt các thư viện cần thiết:
   ```bash
   pip install -r requirements.txt
   ```
3. Khởi chạy ứng dụng Streamlit:
   ```bash
   streamlit run app.py
   ```
4. Trình duyệt sẽ tự động mở tại địa chỉ `http://localhost:8501`.

## ☁️ Hướng dẫn Deploy lên Streamlit Community Cloud

1. **Tạo repository trên GitHub** (chọn *Public* hoặc *Private* tùy chính sách bảo mật dữ liệu).
2. **Tải 3 file lên repository:** `app.py`, `requirements.txt`, và `README.md` (nhấn **Add file → Upload files → Commit changes**).
3. Truy cập [Streamlit Community Cloud](https://share.streamlit.io/) và đăng nhập bằng tài khoản GitHub.
4. Nhấn **New app** / **Create app**, sau đó chọn:
   - **Repository:** tên repository bạn vừa tạo
   - **Branch:** `main`
   - **Main file path:** `app.py`
5. Nhấn **Deploy!** và chờ khoảng 1–2 phút để hệ thống cài thư viện và khởi chạy.
6. Khi ứng dụng mở lên, dùng mục **Tải lên file dữ liệu** ở thanh bên trái để nạp file `.xlsx`, `.xls` hoặc `.csv` và bắt đầu phân tích.

## 📝 Lưu ý khi đọc kết quả phân tích

- **Top SKU** mặc định xếp theo **tổng số lượng bán** (đồng bộ với notebook); có thể chuyển sang xếp theo **Doanh thu** ngay trong ứng dụng.
- Doanh thu trong bảng kê hiện là chỉ tiêu doanh thu thực tế; để đánh giá **lợi nhuận ròng**, nên kết hợp thêm giá vốn, phí sàn, chi phí quảng cáo, hoàn/hủy và chi phí fulfillment.
- Nếu file Excel có chứa công thức (ví dụ `XLOOKUP`, `IFS`), hãy đảm bảo file đã được mở và lưu bằng Microsoft Excel ít nhất một lần để lưu sẵn giá trị kết quả (cached value) trong các ô công thức.
