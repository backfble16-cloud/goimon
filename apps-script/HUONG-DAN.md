# Cài backend GọiMón cho một quán

Làm 1 lần cho mỗi quán, mất khoảng 10 phút. Dùng **Gmail cá nhân** (tài khoản công ty có thể chặn Apps Script).

## 1. Tạo Google Sheet

1. Vào sheets.new, đặt tên file, ví dụ `GọiMón - Quán nhậu`.
2. Menu **Tiện ích mở rộng → Apps Script**. Một tab mới mở ra.

## 2. Dán code

1. Mở file [Code.gs trên GitHub](https://github.com/backfble16-cloud/goimon/blob/main/apps-script/Code.gs).
2. Bấm nút **Copy raw file** (biểu tượng 2 ô vuông chồng nhau, góc phải phía trên khung code).
3. Quay lại tab Apps Script, chọn file `Code.gs` bên trái, xóa hết code có sẵn, dán code vừa copy.
4. Bấm **Cmd + S** để lưu.

## 3. Tạo dữ liệu mẫu

1. Trên thanh công cụ, ô chọn hàm (cạnh nút **Gỡ lỗi**), chọn `setupNhau` (quán nhậu) hoặc `setupCafe` (quán cafe).
2. Bấm **Chạy**.
3. Lần đầu Google hỏi quyền: **Xem xét quyền** → chọn Gmail của anh → **Nâng cao** → **Đi tới … (không an toàn)** → **Cho phép**. Cảnh báo này xuất hiện vì script do anh tự viết, chưa được Google duyệt.
4. Quay lại Google Sheet, thấy các tab: Config, Tables, Categories, Menu, OptionGroups, Options, Staff, Shifts, Orders, OrderItems, Payments, Expenses, Log.

## 4. Sửa thông tin quán

- Tab **Config**: điền `shopName`, `bankBin` (mã ngân hàng), `bankAccount`, `accountName` (HOA, không dấu).
- Tab **Staff**: đổi mã PIN. Mặc định: chủ quán `9999`, nhân viên `1111`.
- Tab **Menu / Categories / Options**: đang là dữ liệu mẫu, sẽ thay bằng menu thật sau.

## 5. Xuất bản thành Web App

1. Trong Apps Script, bấm **Triển khai → Tùy chọn triển khai mới**.
2. Bấm bánh răng cạnh **Chọn loại**, chọn **Ứng dụng web**.
3. Mô tả: `v1`. **Thực thi với tư cách**: Tôi. **Người có quyền truy cập**: Bất kỳ ai.
4. Bấm **Triển khai**, copy **URL ứng dụng web** (dạng `https://script.google.com/macros/s/.../exec`).

## 6. Kiểm tra

Dán vào trình duyệt:

| Dán | Kết quả đúng |
| --- | --- |
| `URL?action=ping` | `{"ok":true,"data":{"shop":"Quán Nhậu",...}}` |
| `URL?action=menu&table=B5` | Danh sách món, cuối có `"table":{"id":"B5","name":"Bàn 5","open":false}` |
| `URL?action=login&pin=0000` | `{"ok":false,"error":"Mã PIN không đúng"}` |

## Khi có code mới

Dán code mới vào `Code.gs`, lưu, rồi **Triển khai → Quản lý các bản triển khai → biểu tượng bút chì → Phiên bản: Phiên bản mới → Triển khai**. URL giữ nguyên, app không cần đổi gì.

## Lưu ý

- Không xóa hay đổi tên các cột hàng 1 trong các tab: code đọc theo tên cột.
- Các tab Orders, OrderItems, Payments, Shifts, Log là dữ liệu bán hàng: không sửa tay.
- URL Web App không phải mật khẩu nhưng đừng đăng công khai; mọi thao tác của nhân viên vẫn cần PIN.
