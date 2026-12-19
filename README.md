# PIMS

PIMS theo dõi danh mục cổ phiếu và ETF. Google Sheets lưu giao dịch và giá đóng cửa. Apps Script tính vốn, lãi/lỗ và cảnh báo theo ngưỡng. Dashboard HTML hiển thị chi tiết, còn báo cáo Gmail có nút mở dashboard.

## Cài đặt

1. Tạo một Google Sheet mới và đặt múi giờ `Asia/Ho_Chi_Minh`. Tạo tab `Raw`, nhập hàng tiêu đề từ `samples/Raw.csv`. Tạo tab `DIM_ASSET` với hai cột `asset_code` và `asset_class`. Có thể để trống dữ liệu tab này nếu mã được nhận diện tự động.
2. Tạo dự án Google Apps Script. Dán `Code.gs` vào tệp script và `Dashboard.html` vào tệp HTML tên `Dashboard`. Dùng runtime V8 và cùng múi giờ với Sheet.
3. Trong Script Properties, đặt `MASTER_SS_ID` thành ID Sheet mới và `ADMIN_EMAIL` thành email Google của bạn. Chạy `setupPims` để tạo `PRICE_HISTORY`, `CONFIG` và `EMAIL_LOG`. `CONFIG` mặc định tắt gửi thư.
4. Thử thêm giao dịch từ tệp mẫu. Thay `YYYY-MM-DD` bằng ngày giao dịch phù hợp và nhập ô đó dưới dạng ngày của Sheet. Giá và số lượng phải là ô kiểu số. Với ví dụ giữ FPT, thêm một dòng `PRICE_HISTORY` có mã `FPT`, ngày giá gần đây, giá close tính bằng VND, URL nguồn HTTPS và thời điểm lấy giá. Nếu dùng số minh họa, ghi rõ dữ liệu giả lập. Khi dùng dữ liệu thật, chạy `backfillPimsHistory` để tải lịch sử từ nguồn tích hợp.
5. Deploy dạng **Web app**, chạy dưới tài khoản người truy cập, yêu cầu đăng nhập Google. Thử bằng `ADMIN_EMAIL`. Người xem khác phải khớp email trong `CONFIG`, có quyền đọc Sheet và hoàn thành cấp quyền Google. Giữ Sheet ở chế độ truy cập hạn chế. Điền URL `/exec` của bản deploy vào `CONFIG.dashboard_url`.
6. Kiểm tra dashboard trước. Để thử luồng Gmail, điền email của bạn vào `CONFIG.email`, bật `active` và chạy `runPimsTestEmail`. Hàm này gọi nguồn giá và gửi thư thật tới địa chỉ cấu hình.
7. Khi muốn tự động hóa, chạy `installPimsTrigger` để đặt lịch khoảng 15:45 thứ Hai đến thứ Sáu theo giờ Việt Nam. `installPimsRawAutoFetch` bật kiểm tra giá khi người dùng sửa giao dịch. Kiểm tra lịch và kết quả tại Triggers, Executions và `EMAIL_LOG`.

## Quy ước và giới hạn

- PnL tổng gồm lãi/lỗ đã thực hiện, chưa thực hiện và cổ tức tiền mặt. Biểu đồ vẽ PnL tổng tại từng ngày.
- Ngưỡng mặc định là 10% theo mã và 5% toàn danh mục, tính trên lỗ chưa thực hiện so với vốn còn đầu tư.
- Bảng hỗ trợ một người nhận. Lịch có thể lệch khoảng 15 phút và chưa loại ngày nghỉ lễ. Phạm vi hiện tại gồm cổ phiếu và ETF, chưa tự xử lý chia tách và cổ tức bằng cổ phiếu.

## Kiểm tra trên máy

Chạy `node tests/rollover.cjs` để kiểm tra PnL khi sang tháng hoặc năm mới. Bài kiểm tra chạy bằng dữ liệu giả lập, không cần kết nối Google.
