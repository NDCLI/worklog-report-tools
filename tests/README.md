# Kiểm tra tương thích v2.20

Trong GitHub Actions, chọn **CI → Run workflow**, chọn nhánh và bật **Upload the offline parity helper** để tạo `parity-windows`. Tùy chọn **Upload a portable Windows integration build** tạo bản kiểm tra `desktop-check`. Mặc định cả hai đều tắt. Khi cần đối chiếu, tải artifact của đúng commit và giải nén vào `target/parity`. Không cần biên dịch Rust tại máy.

```powershell
gh run download <run-id> -n parity-windows -D target/parity
python tests/parity_diff.py
```

Script cần Python, openpyxl, python-calamine và đối tượng Git của commit `371ed60`. Mặc định script đọc ba đường dẫn đã lưu trong thiết lập v2.20. Có thể chỉ định rõ bằng `--files <worklog> <rework> <distribution>`. Dùng `--exe` để chọn file thực thi khác.

Script sao chép ba đầu vào vào thư mục tạm riêng, đọc cùng bản sao bằng cả hai engine, so sánh dữ liệu vừa đọc rồi so sánh các trường của ReportResult. Hai chế độ Review và Work Log đều được kiểm tra cho tháng 10, tháng 11, ngày 1–28 tháng 12 và cả năm 2026. Mỗi lần chạy đều tắt cache. Dữ liệu đi qua stdout nội bộ, kết quả chẩn đoán chỉ in đường dẫn trường và số khác biệt. Sai số tuyệt đối tối đa khi so sánh số là 1e-9. Mã thoát khác 0 nếu thiếu đầu vào, báo cáo rỗng hoặc có sai khác.

Chỉ chạy bước đối chiếu trên máy có dữ liệu. Không đính kèm workbook, kết quả JSON, cookie hoặc thư mục cache vào issue hay artifact. CI dùng duy nhất các tệp `sample-*.xlsx` được tạo bằng `python tests/fixtures/generate.py` từ hằng số giả lập. Bộ kiểm thử tích hợp xác nhận dữ liệu ô, ghi chú, phân công, bộ nhớ đệm, công thức và lựa chọn sheet. Kiểm tra bố cục trực tiếp trong Microsoft Excel vẫn thuộc bước nghiệm thu bản RC.
