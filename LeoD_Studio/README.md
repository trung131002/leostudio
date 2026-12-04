# LEOD STUDIO — Frontend độc lập

Phiên bản này đã loại bỏ hoàn toàn backend Node/Express, MySQL và Prisma. Website chạy bằng React + Vite, lưu dữ liệu tại trình duyệt (localStorage) và hỗ trợ nhập/xuất Excel bằng SheetJS.

## Chạy website

Yêu cầu Node.js 20 trở lên (khuyến nghị).

```bash
npm install
npm run dev
```

Mở địa chỉ Vite hiển thị trong terminal (thường là http://localhost:5173).

Tạo bản production:

```bash
npm run build
npm run preview
```

## Đăng nhập mặc định

- Email: `admin@leodstudio.vn`
- Mật khẩu: `admin`

Đây là đăng nhập demo phía frontend, không phải xác thực bảo mật. Không dùng để bảo vệ dữ liệu nhạy cảm khi đưa website công khai.

## Các phân hệ

- Tổng quan
- Lịch đặt chụp / booking
- Khách hàng
- Concept & album
- Dịch vụ & bảng giá
- Nhân viên
- Ca làm việc và nghỉ phép
- Thanh toán
- Chi phí
- Bảng lương (có trường công theo số khách, đơn giá mặc định mẫu 200.000đ/khách)
- Đánh giá khách hàng
- Báo cáo kinh doanh
- Trung tâm Excel

## Làm việc với Excel

1. Vào **Dữ liệu Excel** và chọn **Xuất toàn bộ Excel**.
2. Workbook có các sheet: `customers`, `bookings`, `concepts`, `services`, `staff`, `payments`, `expenses`, `payroll`, `feedback`, `timeoff`, `shifts` và `HuongDan`.
3. Giữ nguyên tên sheet và tên cột khi chỉnh sửa.
4. Chọn **Nhập file Excel** để cập nhật dữ liệu vào website.

Website cũng có nút nhập/xuất Excel ngay trong từng phân hệ. File Excel không tự đồng bộ với trình duyệt: sau khi chỉnh sửa file cần nhập lại. Dữ liệu trình duyệt chỉ có trên thiết bị và profile trình duyệt đó; hãy xuất Excel định kỳ để sao lưu.

## Lưu ý kỹ thuật

- Không còn API server, database server, Prisma, JWT hoặc ZaloPay thực tế.
- Dữ liệu hiện lưu bằng `localStorage`; xóa dữ liệu website / đổi trình duyệt / đổi thiết bị có thể làm mất dữ liệu nếu chưa sao lưu Excel.
- Chức năng thanh toán chỉ là ghi nhận thủ công, không thực hiện giao dịch tiền thật.
- Đăng nhập frontend chỉ nhằm phân luồng giao diện, không cung cấp bảo mật thực sự.
