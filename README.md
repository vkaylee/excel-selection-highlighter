# Excel Selection Highlighter

Office.js add-in mẫu cho Excel Windows, Mac và Web. Khi chọn ô/vùng, add-in tô màu hàng, cột và vùng chọn. Màu vùng chọn được áp dụng sau cùng nên dễ nhìn hơn màu hàng/cột.

Manifest dùng icon PNG HTTPS tại `assets/icon-32.png` và `assets/icon-80.png`. SourceLocation trỏ tới GitHub Pages.

## Phát triển trên Linux

Cài Node.js nếu muốn chạy kiểm tra cú pháp:

```bash
node --check src/taskpane.js
```

Để chạy local, cần static HTTPS server. Có thể dùng GitHub Pages để test bản đã publish; không cần Node server trên máy người dùng.

## Sideload

Trong Excel Web: mở **Insert > Office Add-ins > Manage My Add-ins > Upload My Add-in**, chọn `manifest.xml`.

Trong Excel desktop Windows hoặc Mac: mở **Insert > Get Add-ins > Manage My Add-ins > Upload My Add-in**, chọn `manifest.xml`.

Mở task pane **Selection Highlighter**, bật hiệu ứng, chọn màu. Chọn vùng trên worksheet để xem hiệu ứng.

## Publish GitHub Pages

Tạo public repository, push branch `main`, rồi bật Pages từ `main` và thư mục root. Manifest đã trỏ tới repository `vkaylee/excel-selection-highlighter`; đổi URL trong `manifest.xml` nếu dùng repository khác.

## Giới hạn mẫu

Add-in xóa fill cũ của vùng chọn trước đó khi chuyển selection. Vì vậy không dùng trên vùng có màu nền thủ công nếu muốn giữ nguyên fill. Nâng cấp production: dùng conditional formatting hoặc lưu/khôi phục fill gốc theo từng vùng.
