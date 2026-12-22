# Tra cứu & Quản trị điểm học phần — Đại đội c27

Trang web tĩnh cho phép học viên các đơn vị **b7, b8, b9** (Đại đội c27, Năm học thứ 2) tra cứu nhanh bảng điểm học phần và điểm trung bình hiện tại, kèm **Bảng điều khiển quản trị (`admin.html`)** để vận hành dữ liệu trực tiếp trên trình duyệt và xuất bản lên GitHub Pages.

## Tính năng chính

### 1. Trang tra cứu học viên (`index.html`)
- **Tra cứu đơn giản, bảo mật cá nhân**: Chọn đơn vị và nhập họ và tên (hỗ trợ có dấu, không dấu, tên viết tắt/alias, tự động xử lý khoảng trắng thừa).
- **Bảng điểm học phần chính (nhóm cột R–Y)**: Hiển thị đầy đủ các học phần, hệ số, điểm từng môn và **Điểm trung bình hiện tại** khớp 100% với công thức bảng tính gốc (làm tròn half-up 2 chữ số thập phân).
- **Xếp loại học lực tự động**: Theo quy ước của c27 (`Không đạt < 5,0` · `Đạt 5,0 – < 7,0` · `Khá 7,0 – < 8,0` · `Giỏi ≥ 8,0`).
- **Mục mở rộng bảng điểm bổ sung (nhóm cột C–H)**: Xem thêm các môn tham khảo không tham gia tính Điểm TB.
- **Tối ưu cho điện thoại & hỗ trợ in/lưu PDF**.

### 2. Bảng điều khiển quản trị (`admin.html`)
- **Chỉnh sửa điểm trực tiếp trên bảng tính**: Nhập điểm ngay tại từng ô (hỗ trợ cả `7.8` và `7,8`), điều hướng bàn phím (`Enter`, `Tab`, `↑/↓`, `Esc`), tự động tính lại Điểm TB và xếp loại tức thì.
- **Quản lý học viên**: Thêm từng học viên hoặc dán danh sách hàng loạt, sửa họ tên & alias, chuyển học viên sang đơn vị khác (tự ánh xạ điểm theo mã học phần), xóa học viên.
- **Quản lý học phần & hệ số**: Thêm học phần chính (R–Y) hoặc tham khảo (C–H) cho 1 đơn vị hoặc toàn bộ đại đội, thêm/sửa/xóa hệ số (VD gắn hệ số cho `G11`), sắp xếp lại thứ tự cột, xóa học phần với cảnh báo tác động rõ ràng.
- **Cập nhật & Xuất bảng điểm bằng file Excel (`.xlsx`)**:
  - Đọc trực tiếp file `.xlsx` nhiều sheet (`b7`, `b8`, `b9`..., tự bỏ qua sheet `Tổng hợp`) hoặc file 1 sheet trên trình duyệt mà không cần thư viện ngoài hay kết nối mạng.
  - Hỗ trợ 3 chế độ: **Cập nhật các đơn vị trong file**, **Chỉ cập nhật điểm & thêm mới (không xóa học viên/môn cũ)**, hoặc **Thay thế toàn bộ dữ liệu**, kèm bảng đối chiếu chi tiết từng ô điểm thay đổi, ánh xạ tên sheet, tự giữ lại bảng tham khảo (C–H) và alias học viên.
  - **Xuất toàn bộ bảng điểm ra `.xlsx`** giữ nguyên công thức Excel (`SUMPRODUCT`/`SUMIF`, sheet `Tổng hợp`) để chỉnh sửa ngoài Excel rồi tải ngược lại bất cứ lúc nào.
- **Nhập điểm nhanh từ Excel**: Dán 1 cột điểm theo thứ tự STT hoặc dán 2 cột `Họ tên [Tab] Điểm` kèm bảng xem trước trước khi áp dụng.
- **Quản lý đơn vị & cấu hình**: Cập nhật tên đại đội / năm học, thêm đơn vị mới (VD `b10`, tự đồng bộ sang trang tra cứu), sửa tên hoặc xóa đơn vị.
- **Hoàn tác / Làm lại (Undo / Redo)** và tự lưu bản nháp cục bộ để xem trước trên `index.html`.
- **Xuất bản & Sao lưu vận hành**:
  - **Xuất bản trực tiếp lên GitHub** (`dungsamaa/diem-hp`, nhánh `main`) bằng Fine-grained Personal Access Token (`Contents: Read and write`) ngay trên trình duyệt — GitHub Pages tự cập nhật cho toàn bộ học viên sau ~1–2 phút.
  - **Tải file `data.js` / Sao chép nội dung `data.js`** để cập nhật thủ công nếu không dùng Token.
  - **Xuất CSV (UTF-8 BOM mở chuẩn trên Excel)** theo từng đơn vị, sao lưu & khôi phục `.json` / `data.js`.

## Kích hoạt GitHub Pages

1. Truy cập **Settings → Pages** của repository.
2. Tại mục **Build and deployment → Source**, chọn **Deploy from a branch**.
3. Chọn nhánh `main` và thư mục `/ (root)`, sau đó nhấn **Save**.
4. Sau khoảng 1–2 phút, trang web sẽ hoạt động tại:
   - Trang tra cứu: `https://dungsamaa.github.io/diem-hp/`
   - Trang quản trị: `https://dungsamaa.github.io/diem-hp/admin.html`

## Kiểm thử tự động

Chạy bộ kiểm thử đơn vị bằng Node.js:

```bash
node --test tests/grade-core.test.js tests/xlsx-io.test.js tests/e2e-browser.test.js
```