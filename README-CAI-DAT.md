# Công cụ Excel — Add-in thanh bên cho Excel

Thanh bên (task pane) hiện bên phải trong Excel như Claude trong Excel.
Bạn ra lệnh tiếng Việt, panel xử lý và xem trước, bấm **Áp dụng** mới ghi vào file.
Xử lý bằng quy tắc ngay trong panel: **không cần API, không gửi dữ liệu ra ngoài**.

## Giới hạn thật, đọc trước khi cài

Office Add-in không chạy trực tiếp từ file trên máy như macro VBA.
Giao diện panel (các file `taskpane.html`, `taskpane.js`, `taskpane.css`, `logic.js`,
`commands.html`, `commands.js`, thư mục `assets/`) **bắt buộc được host qua HTTPS**,
và `manifest.xml` phải trỏ tới đúng địa chỉ HTTPS đó.
Vì vậy gói này **chưa cài một chạm được** cho tới khi bạn host các file trên.
Hai cách host dưới đây đều miễn phí. Dữ liệu Excel của bạn không đi qua máy chủ host:
máy chủ chỉ phục vụ file giao diện, việc đọc/ghi dữ liệu diễn ra trong Excel trên máy bạn.

---

## Cách 1 (khuyên dùng): host miễn phí rồi cài

### Bước 1. Đưa file giao diện lên HTTPS

Chọn một trong các dịch vụ tĩnh miễn phí: GitHub Pages, Netlify, Cloudflare Pages, Vercel.

Ví dụ GitHub Pages:
1. Tạo tài khoản GitHub, tạo repository mới, ví dụ tên `excel-add-in`, để Public.
2. Tải lên các file: `taskpane.html`, `taskpane.js`, `taskpane.css`, `logic.js`,
   `commands.html`, `commands.js` và thư mục `assets/` (giữ nguyên cấu trúc).
3. Vào Settings → Pages → Branch: `main`, thư mục `/ (root)` → Save.
4. Địa chỉ của bạn sẽ dạng `https://<tên-github>.github.io/excel-add-in/`.
   Mở thử `https://<tên-github>.github.io/excel-add-in/taskpane.html` thấy panel
   (báo đang mở ngoài Excel) là host đúng.

### Bước 2. Sửa manifest

Mở `manifest.xml` bằng Notepad, thay **toàn bộ** chữ `YOUR-HOST` bằng địa chỉ host của bạn
không kèm `https://` ở đầu phần thay thế đã có sẵn.
Ví dụ dòng `https://YOUR-HOST/taskpane.html` thành
`https://<tên-github>.github.io/excel-add-in/taskpane.html`.
Lưu lại. Không sửa các phần khác.

### Bước 3. Cài vào Excel

**Excel trên web (dễ nhất để thử):**
1. Mở https://office.com → Excel → mở file `mau-du-lieu.xlsx` kèm theo.
2. Thẻ **Trang chủ (Home)** → **Add-ins** → **More Add-ins** → thẻ **MY ADD-INS** →
   **Upload My Add-in** → chọn `manifest.xml` đã sửa → Upload.
3. Nút **Ra lệnh xử lý** xuất hiện trên ribbon Trang chủ, bấm để mở thanh bên.

**Excel Windows Microsoft 365 (sideload qua thư mục chia sẻ):**
1. Tạo một thư mục, ví dụ `C:\ExcelAddin`, chép `manifest.xml` đã sửa vào đó.
2. Chia sẻ thư mục: chuột phải → Properties → Sharing → Share, cấp quyền đọc cho chính bạn.
   Ghi lại đường dẫn mạng dạng `\\<TÊN-MÁY>\ExcelAddin`.
3. Trong Excel: File → Options → Trust Center → Trust Center Settings →
   Trusted Add-in Catalogs → dán đường dẫn mạng vào Catalog Url → Add catalog →
   tick **Show in Menu** → OK. Đóng và mở lại Excel.
4. Insert → My Add-ins → thẻ **SHARED FOLDER** → chọn **Công cụ Excel** → Add.
5. Nút **Ra lệnh xử lý** hiện trên ribbon Trang chủ.

Lưu ý: Excel Windows bản mua đứt cũ (2016/2019) hỗ trợ add-in hạn chế;
Microsoft 365 hoặc Excel web là chắc chắn nhất. Excel trên điện thoại không hiện thanh bên.

### Gỡ add-in
- Excel web: Add-ins → quản lý → xoá Công cụ Excel.
- Excel Windows: xoá `manifest.xml` khỏi thư mục chia sẻ, hoặc bỏ catalog trong
  Trusted Add-in Catalogs, rồi khởi động lại Excel.

---

## Cách 2: chạy thử bằng máy chủ cục bộ (cho người rành kỹ thuật)

Dùng `manifest-localhost.xml` (đã trỏ sẵn `https://localhost:3000`).
Cần máy chủ HTTPS cục bộ có chứng chỉ được máy tin cậy, ví dụ:

```bash
npm install -g office-addin-dev-certs http-server
office-addin-dev-certs install
http-server . -S -C ~/.office-addin-dev-certs/localhost.crt -K ~/.office-addin-dev-certs/localhost.key -p 3000 --cors
```

Sau đó sideload `manifest-localhost.xml` như Bước 3 ở trên.
Tắt máy chủ là panel không mở được nữa; cách này chỉ để thử, dùng lâu dài nên host Cách 1.

---

## Cách dùng

1. Mở sheet chứa bảng dữ liệu, hàng đầu là tiêu đề cột.
2. Bấm **Ra lệnh xử lý** trên ribbon → panel hiện bên phải.
3. Bấm **Đọc dữ liệu từ Excel** (hoặc tick "Chỉ lấy vùng đang chọn" nếu chỉ muốn một phần).
4. Gõ lệnh tiếng Việt, có dấu hay không dấu đều được, rồi bấm **Chạy**.
5. Xem trước kết quả, chọn ghi ra sheet mới (mặc định, không phá dữ liệu gốc)
   hoặc ghi đè vùng đang chọn, rồi bấm **Áp dụng vào Excel**.
   Ghi đè có nút **Hoàn tác** khôi phục dữ liệu trước khi ghi.

### Lệnh mẫu
- `lọc Khách hàng = KH A` · `lọc Số lượng > 10` · `lọc Tỉnh thành ở Hải Dương`
- `lọc Ngày bán từ 01/02/2026 đến 28/02/2026`
- `tổng Doanh thu theo Khách hàng` · `tổng Doanh thu theo tháng` · `trung bình Doanh thu theo Sản phẩm`
- `thêm cột Thành tiền bằng Số lượng nhân Đơn giá` · `thêm cột VAT 10% của Doanh thu`
- `xoá dòng trùng` · `xoá dòng trống` · `chuẩn hoá ngày` · `chuẩn hoá số` · `làm sạch dữ liệu`
- `sắp xếp theo Đơn giá giảm dần` · `10 Sản phẩm bán chạy nhất` · `tạo dashboard`

Lệnh mơ hồ (nhiều cột cùng khớp, ví dụ hai cột "Mã...") panel sẽ hỏi chọn cột.
Lệnh ngoài phạm vi trên panel báo không hiểu kèm lệnh mẫu, không tự đoán.

## Kiểm thử đã làm

Logic lệnh (`logic.js`) tách riêng khỏi Office.js và đã chạy kiểm thử tự động
bằng số liệu giả định có đáp án tính tay: **22/22 đạt** (xem `tests/test-logic.js`,
chạy lại bằng `node tests/test-logic.js` nếu có Node).
Manifest đã kiểm tra XML hợp lệ cấu trúc cơ bản.

**Chưa kiểm thử trực tiếp được:** cài add-in và chạy trong Excel thật,
đọc/ghi dữ liệu qua Excel JS API thật, biểu đồ dashboard trong Excel thật.
Bạn cài theo hướng dẫn trên và thử với `mau-du-lieu.xlsx` trước;
lỗi ở bước nào chụp màn hình gửi lại để sửa đúng chỗ.
