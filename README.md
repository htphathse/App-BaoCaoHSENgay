# Báo cáo HSE ngày

Web app cho dự án lập báo cáo HSE ngày trên điện thoại, xuất thành ảnh để gửi nhóm Zalo trước 12:00.

1. Trưởng Nhóm An Toàn lập kế hoạch bằng 5 câu hỏi, nói hoặc gõ, AI xếp vào form.
2. Giám sát An toàn chụp hình các khu vực thi công theo kế hoạch.
3. Xuất ảnh báo cáo và chia sẻ.

## Các tệp

- `index.html`: giao diện, chạy trên GitHub Pages. Một link dùng cho mọi dự án, chọn dự án ngay trong app. Thêm `?da=<tên dự án>` để mở thẳng một dự án.
- `Code.gs`: máy chủ, dán vào Google Apps Script. Lưu dữ liệu vào Google Sheet, ảnh vào Google Drive và gọi Gemini.

## Cài máy chủ

1. Dán `Code.gs` vào dự án Apps Script, thêm thuộc tính tập lệnh `GEMINI_KEY`.
2. Chạy hàm `caiDat` một lần để tạo Sheet và thư mục ảnh.
3. Triển khai thành Ứng dụng web, người có quyền truy cập: Bất kỳ ai. Nếu link thay đổi thì sửa hằng `API` trong `index.html`.
4. Thêm dự án: ghi tên vào tab `DuAn` của Sheet. Mã PIN ở cột B tự tạo, sửa được. Mã của phòng HSE ở tab `PhongHSE`, mở mọi dự án.

Máy chủ kiểm mã PIN ở mọi yêu cầu xem, sửa dữ liệu. Sai 10 lần thì dự án đó bị khóa 15 phút.

Không ghi key Gemini hay mã PIN vào kho này.
