# Hướng dẫn Report Tools 3.0 trên Windows

## Mở ứng dụng

Tải `ReportTools.exe` từ [trang phát hành](https://github.com/NDCLI/worklog-report-tools/releases). Kiểm tra mã SHA-256 theo [README](README.md) rồi mở tệp ở thư mục có quyền ghi. Ứng dụng dùng Microsoft Edge WebView2. Nếu phần mềm bảo mật đang kiểm tra tệp, hãy đợi kết quả trước khi mở lại.

Khi đã có dữ liệu, ứng dụng mở thẳng báo cáo. Với nguồn SharePoint, ứng dụng đọc bản lưu trước và kiểm tra thay đổi trên máy chủ ở chế độ nền. Bấm **Đổi nguồn** để chọn dữ liệu khác.

## Chọn nguồn

- **SharePoint** — Kiểm tra liên kết Work Log, Inspection & Rework và Distribution Sheet. Bấm **Đăng nhập**, hoàn tất xác thực trong cửa sổ Microsoft rồi chọn **Đồng bộ SharePoint**. Khi phiên hết hạn, đăng nhập lại. Chỉ nhập mã xác thực trong cửa sổ Microsoft.
- **OneDrive** — Chọn **Tìm trên OneDrive** để tìm các tệp trong thư mục đã đồng bộ. Đảm bảo các tệp cần dùng đã có trên máy.
- **Tệp trên máy** — Chọn hoặc kéo thả từng tệp `.xlsx` vào thẻ tương ứng rồi bấm **Mở báo cáo**. Cần có Work Log hoặc Inspection & Rework. Thêm Distribution Sheet để kiểm tra phân công, Job ID và khoảng frame.

## Xem và đối chiếu

1. Chọn tháng, **Cả tháng**, một tuần từ thứ Hai đến Chủ nhật hoặc khoảng ngày cụ thể. Tuần cuối tháng có thể bao gồm ngày của tháng sau.
2. Chọn **Review** hoặc **Work Log** làm nguồn tính. Chọn task và nhân sự ở cột bên trái. Nhấp đúp vào một tên để xem riêng người đó. Bấm **Hiện lại tất cả** để bỏ lọc riêng.
3. Xem **Task**, **Annotator** hoặc **Inspector**. Nhấp đúp một dòng để chuyển đến **Kiểm tra dữ liệu**. Bảng trên nhóm theo người. Bảng dưới hiển thị ngày, task, Job ID, khoảng frame, số liệu và lý do chênh lệch.
4. Dùng bộ lọc **Không khớp** để xem sai lệch. **Chưa có data / BBOX** cho biết dữ liệu còn thiếu. Khi cần, kiểm tra ghi chú trong Work Log và dòng tương ứng trong Review trước khi sửa tệp nguồn.
5. Chọn **Xuất Excel** và đánh dấu các sheet cần lưu. Có thể xuất riêng từng sheet trong năm sheet `Task`, `Annotator`, `Inspector`, `Xep_Hang` và `Audit_&_Notes`. Mở tệp bằng Excel để tính lại công thức.

| Phím | Thao tác |
| --- | --- |
| F5 | Nạp lại dữ liệu. Với SharePoint, yêu cầu tải bản mới |
| Ctrl + F | Tìm Annotator hoặc Inspector |
| Ctrl + C | Sao chép bảng đã chọn để dán vào Excel |
| Ctrl + E | Mở hộp thoại xuất Excel |

## Cập nhật và dữ liệu đã lưu

Bấm số phiên bản trên thanh công cụ để kiểm tra bản chính thức. Bản thử có hậu tố `-rc` được tải riêng. Bản Python [v2.20](https://github.com/NDCLI/worklog-report-tools/releases/tag/v2.20) vẫn có sẵn nếu cần quay lại.

Cả hai phiên bản dùng thiết lập và tệp SharePoint trong `%APPDATA%\WorklogReportPro`. Thư mục này có dữ liệu nội bộ và thông tin phiên đăng nhập. Không gửi thư mục đó cho người khác. Chọn **Đăng xuất** khi cần kết thúc phiên SharePoint trên ứng dụng. Từ v3.0.1, khi WebView2 còn khóa thư mục, ứng dụng sẽ thử dọn lại khi đăng nhập và dùng hồ sơ mới nếu thư mục cũ vẫn bị khóa. Các bảng tính đã đồng bộ vẫn được giữ lại.

Khi cập nhật từ v3.0.1 trở đi, ứng dụng giữ bản trước trong lúc khởi động. Nếu bản mới không mở được hoặc thoát với mã lỗi trước khi hiện cửa sổ hay trong 10 giây đầu sau khi hiện cửa sổ, trình cập nhật sẽ thử khôi phục bản trước. Nếu bạn đóng cửa sổ bình thường, ứng dụng giữ bản mới.
