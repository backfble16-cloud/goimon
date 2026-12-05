# GọiMón

Web app gọi món cho quán ăn: nhân viên order tại bàn, khách quét QR tự gọi món, tính tiền bằng VietQR / MoMo / tiền mặt, báo cáo doanh thu theo ca, ngày, tuần, tháng.

## Trạng thái

Phase 1, đang thiết kế (chưa có code). Tài liệu đề xuất sản phẩm nằm trong Claude Docs.

## Phase 1 làm gì

- 2 quán: 1 quán cafe, 1 quán nhậu. Mỗi quán chạy một bản riêng, dữ liệu riêng.
- Bán tại chỗ và mang đi. Đặt online để Phase 2.
- Nhân viên tạo đơn trên điện thoại hoặc tablet ở quầy.
- Khách quét QR tại bàn để gọi món (bàn phải được nhân viên mở trước).
- Thanh toán: VietQR có sẵn số tiền, MoMo, tiền mặt; nhân viên xác nhận tay.
- Báo cáo theo ca (mỗi ca một nhân viên), theo ngày, tuần, tháng.

## Cách hệ thống chạy

```
Trình duyệt (GitHub Pages)  →  Apps Script (API)  →  Google Sheet (dữ liệu)
```

- Giao diện: HTML/CSS/JS tĩnh, đặt trên GitHub Pages, tên miền `order.trungtrucnguyen.com`.
- Mỗi quán có Google Sheet và Apps Script riêng.
- Một bộ code cho cả hai quán; mỗi quán khác nhau ở một file cấu hình.

## Cấu trúc thư mục (dự kiến)

```
app/          Code giao diện dùng chung
cafe/         Cấu hình quán cafe   → order.trungtrucnguyen.com/cafe
nhau/         Cấu hình quán nhậu   → order.trungtrucnguyen.com/nhau
apps-script/  Code Apps Script (dán vào Google Sheet của từng quán)
```

## Lưu ý bảo mật

Repo này là public. Không đưa số tài khoản, mã PIN, dữ liệu khách hay dữ liệu quán vào code; những thứ đó chỉ nằm trong Google Sheet.
