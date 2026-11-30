# 🐕 Shiba Import Worklog

Web tĩnh (chạy trên GitHub Pages) để **import worklog (log time) từ file Excel lên Redmine**.

- Đọc file Excel (.xlsx, .xls, .csv) và tự nhận diện cột theo tên tiếng Việt hoặc tiếng Anh.
- Kiểm tra trước khi import: issue có tồn tại không, ngày và số giờ có hợp lệ không, hoạt động có đúng tên không.
- Phát hiện dòng **đã có trên Redmine** (cùng issue, ngày, số giờ, ghi chú) để tránh log trùng.
- Cảnh báo khi tổng giờ trong một ngày vượt 8h (đã tính cả giờ đang có trên Redmine).
- Import hàng loạt, có thanh tiến độ và nút dừng. Có thể chạy lại các dòng bị lỗi.
- Xuất file Excel kết quả, gồm ID time entry và lỗi của từng dòng.

## Cách dùng

### Cách A: Bookmarklet (khuyên dùng, không cần CORS)

1. Mở trang GitHub Pages của repo: `https://ducminhtran.github.io/Shiba-s-import-worklog/`.
2. Kéo nút **🐕 Import Worklog** lên thanh Bookmark.
3. Mở Redmine, đăng nhập, rồi bấm bookmark. Giao diện import hiện ngay trên trang Redmine. API key được lấy tự động.

Bookmark chạy trong chính trang Redmine nên trình duyệt coi đây là request cùng nguồn. Cách này dùng được cả với Redmine nội bộ chạy http.

> Nếu bookmark báo lỗi "không tải được script", Redmine đang bật Content-Security-Policy và chặn script ngoài. Hãy nhờ admin cho phép domain `ducminhtran.github.io` và `cdn.sheetjs.com`.

### Cách B: Dùng trực tiếp trên trang GitHub Pages

Cách này chỉ chạy khi Redmine dùng **https** và admin đã bật CORS. Ví dụ cấu hình Nginx đặt trước Redmine:

```nginx
location / {
    if ($request_method = OPTIONS) {
        add_header Access-Control-Allow-Origin  "https://ducminhtran.github.io";
        add_header Access-Control-Allow-Methods "GET, POST, OPTIONS";
        add_header Access-Control-Allow-Headers "X-Redmine-API-Key, Content-Type";
        add_header Access-Control-Max-Age 86400;
        return 204;
    }
    add_header Access-Control-Allow-Origin "https://ducminhtran.github.io" always;
    proxy_pass http://redmine_upstream;
}
```

## Định dạng file Excel

Bấm **Tải file mẫu** trong web để có file đúng định dạng. File mẫu có sẵn danh sách Hoạt động của Redmine sau khi bạn đã kết nối.

| Cột | Bắt buộc | Cách nhập |
|---|---|---|
| Issue ID | Có | `1234`, `#1234`, hoặc link `.../issues/1234` |
| Ngày | Có | `dd/mm/yyyy`, hoặc ô kiểu Date của Excel |
| Số giờ | Có | `4`, `1,5`, `1.5h`, `1:30`, `1h30`, `90p` |
| Hoạt động | Không | Tên hoặc ID hoạt động. Bỏ trống thì dùng hoạt động mặc định |
| Ghi chú | Không | Nội dung công việc |
| User | Không | Bỏ trống thì log cho chính bạn. Để log thay người khác, ghi User ID hoặc login (cần quyền *Log time for other users*) |
| Dự án | Không | Chỉ dùng khi log time không gắn issue: ghi identifier của dự án |

- Web đọc sheet tên `Worklogs` nếu có, nếu không thì đọc sheet đầu tiên.
- Dòng tiêu đề có thể nằm trong 10 dòng đầu. Thứ tự cột không quan trọng.
- Ngày dạng chữ luôn được hiểu là **ngày/tháng/năm**.

## Yêu cầu phía Redmine

- Admin bật **Administration → Settings → API → Enable REST web service**.
- Người dùng có quyền *Log spent time* trong dự án.

## Bảo mật

- Web không có server riêng. Trình duyệt của bạn gọi thẳng tới Redmine.
- API key chỉ được lưu trong `localStorage` của trình duyệt khi bạn chọn "Ghi nhớ".

## Cấu trúc mã nguồn

| File | Vai trò |
|---|---|
| `index.html` | Trang chính, gồm nút bookmarklet và cách B |
| `js/core.js` | Hàm thuần: nhận diện cột, đọc ngày và số giờ, so khớp hoạt động. Có unit test |
| `js/app.js` | Giao diện và các lệnh gọi Redmine REST API |
| `js/inject.js` | Loader cho bookmarklet: chạy trong trang Redmine và hiện giao diện dạng overlay |
| `css/style.css` | Giao diện. Mọi class có tiền tố `swi-` để không lẫn với CSS của Redmine |
| `tests/core.test.js` | Unit test, chạy bằng `node --test` trên GitHub Actions |

## Bật GitHub Pages

Vào **Settings → Pages → Build and deployment**, chọn *Deploy from a branch*, branch `main`, thư mục `/ (root)`, rồi bấm **Save**.

