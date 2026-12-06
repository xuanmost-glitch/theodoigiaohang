# ONDIA DIGITAL – Web app Theo dõi giao hàng (Google Apps Script)

## 1. Nội dung bàn giao

Thư mục `gas/` chứa 4 file, dán/tạo đúng tên trong Apps Script:

| File | Vai trò |
|---|---|
| `Code.gs` | Toàn bộ backend: cơ sở dữ liệu Google Sheet, đồng bộ KiotViet, thống kê, nhân sự, PIN, trigger |
| `T11Seed.gs` | Dữ liệu **cố định tháng 11/2026**: 283 dòng hàng hoá NVGH rút từ `t11ondiadigitaltp.xlsx` |
| `index.html` | Giao diện (HTML Service, một file) |
| `appsscript.json` | Múi giờ Asia/Ho_Chi_Minh, quyền, kiểu triển khai web app |

## 2. Đối chiếu yêu cầu

| # | Yêu cầu | Cách đáp ứng |
|---|---|---|
| 1 | Dữ liệu Excel tháng 11 cố định | `T11Seed.gs` tự nạp vào sheet `GiaoHang` (Nguon=T11) ở lần mở đầu tiên. Có khoá: đã có dòng T11 thì không cho nhập lại. KiotViet chỉ ghi dòng Nguon=KV, không bao giờ đụng dòng T11 |
| 2 | Cập nhật liên tục từ KiotViet (từ 01/12/2026) | `syncKiotViet()` lấy hoá đơn từ `KV_START` (mặc định 2026-12-01), cắt từng khoảng 3 ngày, mỗi lần gối đầu 2 ngày để bắt đơn bị sửa/hủy. Có trigger tự động 1/5/10/15/30 phút và nút Đồng bộ ngay |
| 3 | Thống kê theo kỳ: thời gian thực / tuần / từ ngày đến ngày | Bộ chọn: Thời gian thực (hôm nay, tự làm mới mỗi 60 giây), Tuần, Tháng, Từ ngày – đến ngày, thêm lọc chi nhánh |
| 4 | NVGH lọc từ chi tiết hoá đơn, đếm theo người | Hàng hoá có tên bắt đầu `NVGH` (không phân biệt hoa thường) được lọc, mỗi đơn tính 1 lần cho mỗi nhân viên. Chỉ đơn trạng thái "Hoàn thành" được tính (sửa được trong Cấu hình) |
| 5 | Cài đặt nhân sự: gán tên cho hàng hoá NVGH | Cài đặt → Nhân sự giao hàng: nhập tên cho từng mã hàng, nhiều mã có thể gộp 1 tên. Mã NVGH mới xuất hiện tự được thêm vào danh sách |
| 6 | Giao diện hợp công ty | Tông xanh navy + cam, KPI, xếp hạng, biểu đồ cột theo ngày, theo chi nhánh, xem chi tiết đơn, dùng được trên điện thoại |
| 7 | Google Sheet làm cơ sở dữ liệu | Tự tạo 4 sheet: `GiaoHang`, `NhanSu`, `CauHinh`, `NhatKy` |
| 8 | Dạng web app GAS | `doGet()` + `index.html`, `appsscript.json` đã khai báo `webapp` |

## 3. Triển khai (khoảng 10 phút)

1. Mở Google Sheet cơ sở dữ liệu → **Tiện ích mở rộng → Apps Script**. Tài khoản triển khai phải có quyền **Chỉnh sửa** trên Sheet.
2. Tạo các file `Code.gs`, `T11Seed.gs`, `index.html` (loại HTML); bật **Cài đặt dự án → Hiện tệp kê khai appsscript.json** và dán nội dung `appsscript.json`.
3. Chạy hàm `setupDatabase` một lần, cấp quyền khi Google hỏi.
4. **Triển khai → Triển khai mới → Ứng dụng web**: Thực thi bằng "Tôi", Ai có quyền truy cập tuỳ nhu cầu (nội bộ nên chọn tài khoản trong tổ chức nếu dùng Google Workspace). Mở link web app.
5. Vào **Cài đặt → Bảo mật** đặt **PIN quản trị** trước tiên. Không đặt PIN thì ai có link đều sửa được cài đặt.
6. **Cài đặt → Kết nối KiotViet**: nhập Retailer (tên cửa hàng), Client ID, Client Secret (lấy trong KiotViet: Thiết lập cửa hàng → Thiết lập kết nối API) → *Kiểm tra kết nối* → *Đồng bộ ngay* → *Bật* tự động đồng bộ.
7. Mỗi lần sửa code phải **Triển khai → Quản lý triển khai → Chỉnh sửa → Phiên bản mới**, nếu không link web app vẫn chạy bản cũ.

## 4. Quy tắc tính (cần biết khi đối chiếu số)

- Đếm theo **đơn × nhân viên**: một đơn có 2 NVGH (ví dụ KIÊN + NINH) thì mỗi người +1, nên **Tổng lượt giao** (261 ở tháng 11) lớn hơn **Số đơn có giao** (227).
- Gộp nhiều mã cùng một tên: nếu hai mã cùng nằm trên một đơn thì chỉ tính 1. Ví dụ VUI 6666 (21) + VỸ 6666 (18) gộp thành "Vỹ" ra 35 vì có 4 đơn trùng.
- Đơn "Đã hủy" không tính; được đếm riêng ở thẻ "Đơn hủy / khác". Đơn hoàn thành sau đó bị hủy trên KiotViet sẽ tự bị loại ở lần đồng bộ kế tiếp (cập nhật trạng thái theo mã đơn).
- Thời gian theo giờ Việt Nam, tính theo ngày bán (Thời gian) của hoá đơn.

## 5. Số liệu tháng 11 để đối chiếu

KIÊN 8888: 74 · ĐÔ 9999: 48 · CẢNH 8383: 38 · NINH 3979: 31 · VUI 6666: 21 · VỸ 6666: 18 · XUÂN 8888: 15 · HUY 8888: 12 · THẮNG 9999: 4. Tổng 261 lượt, 227 đơn; 20 đơn hủy không tính.

## 6. Kết quả kiểm thử đã chạy

- Backend chạy trên môi trường giả lập Apps Script (Node), 21 kiểm tra đều đạt: nạp T11, tổng và từng người khớp Excel, gộp tên, khoá T11, upsert KiotViet (thêm / cập nhật trạng thái / chạy lại không trùng), đơn hủy không tính, PIN sai bị chặn.
- Giao diện chạy trên trình duyệt với backend giả lập: xếp hạng tháng 11, gán tên và lưu, chi tiết đơn, tuần W48 (81), 10–15/11 (41), 05–20/11 (126), chi nhánh Hiệp Hòa (18). Các số này khớp với tính độc lập từ Excel.

## 7. Phần CHƯA kiểm chứng (cần làm khi triển khai thật)

1. **Chưa chạy trên Google Apps Script thật** và chưa gọi KiotViet thật (không có thông tin đăng nhập). Giao diện và logic đã chạy qua giả lập, không phải môi trường Google.
2. **API KiotViet đã thử thật** với thông tin cửa hàng `onka68`: lấy token thành công, `/invoices` trả đúng các trường `code`, `purchaseDate`, `branchName`, `status`/`statusValue`, `invoiceDetails[].productCode/productName/quantity`, và danh sách hoá đơn có sẵn chi tiết hàng. Lưu ý tên hàng trên KiotViet có dấu "." cuối (ví dụ `NVGH ĐÔ 9999.`), code đã tự bỏ dấu này. Phần **chưa chạy** là hàm đồng bộ ghi vào Google Sheet thật.
3. Giới hạn của Apps Script: một lần đồng bộ chạy tối đa ~4,5 phút; nếu chưa xong sẽ báo "Chưa xong (chạy tiếp)" và lần sau tự chạy tiếp từ mốc đã lưu. Sheet càng lớn đọc càng chậm; với vài chục nghìn dòng nên cân nhắc lưu trữ năm cũ.

## 8. Bảo mật

- Client ID/Secret và hash PIN lưu trong Script Properties, không nằm trong Sheet hay mã nguồn.
- PIN chỉ chặn thao tác ghi (cài đặt, nhân sự, kết nối, đồng bộ tay). Xem thống kê không cần PIN. Nếu cần hạn chế người xem, giới hạn quyền truy cập khi triển khai.
