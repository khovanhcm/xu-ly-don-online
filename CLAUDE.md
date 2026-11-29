# Ghi chú dự án cho Claude – Xử lý đơn Online theo kho

Đọc file này trước khi sửa dashboard.

## Bối cảnh
- Người dùng: quản lý kho vận HCM. Trả lời tiếng Việt, ngắn gọn, thẳng vào việc.
- Dashboard một file `index.html`, chạy trên GitHub Pages: https://khovanhcm.github.io/xu-ly-don-online/
- Bản tương ứng trong Claude là artifact "Xử lý đơn Online theo kho" (có nhúng file mẫu 18/11/2026 09:07). Bản GitHub không nhúng dữ liệu.
- Mỗi lần sửa: cập nhật cả artifact và `index.html` trên repo, giữ hai bản giống nhau (khác nhau duy nhất ở dữ liệu nhúng và cách tải file).

## Dữ liệu đầu vào
- File Excel "Chi tiết yêu cầu xuất" xuất từ hệ thống, tên dạng `Chi_tiết_yêu_cầu_xuất_YYYYMMDD_HHMM.xlsx`. Thời điểm dữ liệu lấy từ tên file.
- Cột dùng: Mã đơn hàng, Siêu thị xuất, Thời gian hẹn giao, Hình thức giao hàng, Trạng thái xuất / giao hàng / hủy / duyệt, Loại YCX, Mã sản phẩm, Tên sản phẩm, Số lượng.
- Không đọc thông tin khách hàng (tên, SĐT, địa chỉ, email).
- 3 kho: ĐMX_HCM - kho Online TT Tân Bình, HCM - Kho Online Bình Chánh, HCM - Kho Online Thủ Đức 1.

## Đã chốt với người dùng
- **Lọc trước khi chạy:** bỏ hẳn dòng có "Đã hủy" ở cột P (Trạng thái hủy) và "Đã trả" ở cột AS (Tình trạng nhập trả của sản phẩm đổi với sản phẩm chính). Không có công tắc tính lại đơn hủy. Thẻ "Dòng đã loại khi nhập" hiện số dòng đã bỏ.
- Mặc định đếm theo **đơn** (mã đơn duy nhất), không tính phiếu "Yêu cầu xuất trả hàng mua" (có công tắc bật lại). Bảng Pivot cũ của họ đếm theo dòng SP và tính cả đơn hủy.
- Mã nguồn: sửa `template.html` rồi chạy `build.py` để ra cả 2 bản (lưu ngoài repo); repo chỉ giữ bản GitHub.
- Cần xử lý = chưa xuất, chưa hủy. Đang giao = đã xuất, chưa giao. Trễ hẹn = giờ hẹn trước thời điểm dữ liệu, chưa giao, chưa hủy.
- Hạn xuất kho: **Ahamove trước giờ hẹn 1 giờ**, **GHTK trước giờ hẹn 72 giờ** (cố định, không có ô chỉnh).
- Báo cáo trễ Ahamove: 4 mức (Trễ giao, Trễ xuất, Cần xuất hôm nay, Trong hạn). Báo cáo trễ GHTK: **không có mức Trễ giao** (3 mức).
- Bảng "Lịch xử lý Ahamove theo khung giờ": mỗi kho một con số (tổng), cột Tổng và Chưa xuất; không dùng dạng "x / y".
- Các file Excel xuất: Cần xử lý trong ngày, Trễ hẹn khách, Trễ đơn Ahamove (có sheet khung giờ), Trễ đơn GHTK.
- Giao diện: nền chàm đậm, thẻ màu oải hương, nút chàm, font Lexend (theo mẫu báo cáo NCC của họ).

- Trang có 3 tab: "Xử lý hằng ngày", "Báo cáo LINE tự động" (tạo tin LINE từ file đang mở + thông tin thiết lập), "Trợ lý AI" (hỏi đáp, viết nhận xét, phân loại đơn trễ theo nguyên nhân kho/vận chuyển).
- Trợ lý AI: bản artifact dùng capability `sample` (Claude, không cần key); bản GitHub dùng Gemini (`gemini-flash-latest`) với API key người dùng tự dán, lưu localStorage. Chỉ gửi số liệu tổng hợp, mã đơn, giờ hẹn, tên SP — không gửi thông tin khách.

## Việc còn mở
- Chưa có.

## Báo cáo LINE tự động (từ 20/11/2026)
- Tin vào nhóm lúc 8g30, 11g, 13g, 15g, 17g, 19g (chốt 21/11/2026). 2 scheduled task trên máy chạy (Windows, app Claude desktop): "…8g30" chạy 8g25 và "…11g-13g-15g-17g-19g" chạy 10g55/12g55/14g55/16g55/18g55. Lịch + nội dung task + cách chuyển máy: `tools/scheduled_task.md`. Tạm chạy trên máy hiện tại (83281-NTQui) cho ổn định, sau đó người dùng và Claude cùng chuyển sang máy mới; người dùng tự lo đăng nhập. Gửi nhóm LINE "Kho Online Miền HCM".
- Luồng: report.mwgroup.vn/home/dashboard/77 (đăng nhập QR DMXWork, phiên 12 giờ) → xuất Excel 3 kho 15698/36703/36813, Tìm theo = Kho xuất, ngày tạo N-3..N+1, mã kho trong tools/kho.txt → ManagerDownload: chạy `tools/lay_file_excel.js` trong trang (đọc file Excel ngay trong trình duyệt, KHÔNG bấm "Tải Excel" vì sẽ bật hộp thoại Save as che LINE, và không cần quyền thư mục Downloads) → danh sách đơn Ahamove chưa giao hẹn hôm nay → `tools/tao_tin.py` (gọi `bao_cao_line.py`) → dán vào LINE desktop bằng computer use.
- 21/11/2026: bỏ cách tải file về Downloads (task không có quyền thư mục + hộp thoại Save as làm kẹt). Người dùng muốn chạy tự động 100%, không phải ngồi canh.
- Hai chế độ (29/11/2026): **tự động** = 2 task theo lịch, chỉ bật khi người dùng cho phép (đang tắt); **theo yêu cầu** = task "…– theo yêu cầu" (trig_01G9PAsjbNxR6chgEE6m1w9M), gọi bằng fire_trigger khi người dùng cần báo cáo bổ sung. Chi tiết trong tools/scheduled_task.md.
- Mẫu tin (người dùng chốt): mỗi kho, Đơn Hoả Tốc (Ahamove): Hạn giao, Cảnh báo trễ, Đơn trễ, Danh sách đơn trễ.
- Đơn trễ / cảnh báo trễ chỉ tính đơn hẹn giao trong ngày N; hẹn N-1 trở về trước coi là lỗi dữ liệu, không báo.
