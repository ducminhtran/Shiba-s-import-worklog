# 🐕 Shiba Import Worklog

Công cụ **log work hàng loạt từ file Excel lên Redmine FIS** (https://redmine.fis.com.vn). Redmine FIS dùng plugin **FIS Worklogs**, công cụ này làm việc với plugin đó.

- Đọc file Excel (.xlsx, .xls, .csv) và tự nhận diện cột theo tên tiếng Việt hoặc tiếng Anh.
- Kiểm tra trước khi import: issue có mở được form Log Work không, Phase và Type of work có đúng danh sách của issue đó không, ngày và số giờ có hợp lệ không.
- Hỗ trợ log theo khoảng ngày (Period), OT và X-Jobs.
- Phát hiện dòng trùng trong file. Khi có API key, công cụ còn so với time entry đã có trên Redmine và cảnh báo nếu một ngày vượt 8h.
- Import hàng loạt, có thanh tiến độ và nút dừng. Cuối cùng xuất file Excel kết quả.

## Cách dùng

1. Mở trang `https://ducminhtran.github.io/Shiba-s-import-worklog/`.
2. Kéo nút **🐕 Import Worklog** lên thanh Bookmark.
3. Tải file mẫu và điền worklog.
4. Mở Redmine, đăng nhập, rồi bấm bookmark. Chọn file, kiểm tra, rồi bấm Import.

## Định dạng file Excel

### Tạo issue mới (khi Issue ID để trống)

Các dòng có **cùng Dự án, Subject và Start date** sẽ dùng chung một issue. Issue được tạo ở dòng đầu tiên, các dòng sau dùng lại ID đó. Subject khác nhau, hoặc Start date khác nhau, sẽ tạo issue khác.

| Cột | Bắt buộc | Mặc định khi bỏ trống |
|---|---|---|
| Subject | Có | |
| Dự án | Có* | *Dự án của trang đang mở khi bấm bookmark. Có thể ghi identifier (vd `pqa_activity_2020`) hoặc tên dự án |
| Tracker | Không | Tracker mặc định của form |
| Mô tả issue | Không | Lấy theo Subject |
| Start date | Không | Ngày log sớm nhất của issue |
| Due date | Không | Ngày log muộn nhất của issue |
| Assignee | Không | Giao cho chính bạn |
| Original Estimate | Không | Tổng số giờ log của issue |
| Component và các cột khác | Tùy form | Tên cột phải trùng **tên nhãn** trong form tạo issue (vd Component, Status, Priority, Security Level, Module). Bỏ trống thì giữ mặc định của form |

Trước khi import, web mở form tạo issue của dự án để kiểm tra. Nếu thiếu trường bắt buộc, hoặc giá trị không có trong danh sách, web sẽ báo lỗi.

### Cột worklog

| Cột | Bắt buộc | Cách nhập |
|---|---|---|
| Issue ID | Có, trừ khi tạo issue mới | `186611`, `#186611`, hoặc link `.../issues/186611` |
| Ngày | Có | `dd/mm/yyyy`, hoặc ô kiểu Date của Excel |
| Đến ngày | Không | Chỉ điền khi log theo khoảng ngày (Period). Khi đó Số giờ là số giờ **mỗi ngày** |
| Số giờ | Có | `4`, `1,5`, `1.5h`, `1:30`, `1h30`, `90p` |
| Phase | Có | Tên Phase đúng như trong form Log Work, ví dụ `Daily Activity`. Mỗi dự án có danh sách riêng |
| Type of work | Có | Ví dụ `Create`, `Correct`, `Study`, `Review`, `Test` |
| Mô tả | Có | Description |
| OT | Không | Ghi `x` nếu là làm thêm giờ |
| X-Jobs | Không | Ghi `x` nếu là X-Jobs |

- Web đọc sheet tên `Worklogs` nếu có, nếu không thì đọc sheet đầu tiên. Dòng tiêu đề có thể nằm trong 10 dòng đầu. Thứ tự cột không quan trọng.
- Ngày dạng chữ luôn được hiểu là **ngày/tháng/năm**.

## Cách hoạt động

Công cụ chạy **ngay trong trang Redmine**. Bookmark chèn script vào trang, nên request là cùng nguồn và không cần CORS. Công cụ gửi đúng các request mà form "Log Work" vẫn gửi:

| Bước | Request |
|---|---|
| Đọc form, danh sách Phase/Type of work và token | `GET /issues/:id/fis_worklogs/new` |
| Ghi worklog | `POST /issues/:id/fis_worklogs`, gửi form data `worklog[...]` kèm `authenticity_token` |
| Đọc form tạo issue (giá trị mặc định, nhãn, danh sách lựa chọn) | `GET /projects/:p/issues/new[?issue[tracker_id]=X]` |
| Tạo issue | `POST /projects/:p/issues`, gửi giống nút Create. Redmine trả 302 tới `/issues/:id` và web lấy ID từ đó |
| Đọc Phase/Type of work của dự án trước khi tạo issue | Lấy 1 issue bất kỳ trong dự án, rồi `GET /issues/:id/fis_worklogs/new` |
| Kiểm tra trùng (nếu có API key) | `GET /time_entries.json` |

Công cụ dùng phiên đăng nhập hiện tại. API key chỉ để đọc dữ liệu kiểm tra trùng và được lấy tự động từ `/my/api_key`.

## Cấu trúc mã nguồn

| File | Vai trò |
|---|---|
| `index.html` | Trang hướng dẫn, nút bookmarklet, tải file mẫu |
| `js/inject.js` | Loader cho bookmarklet: chạy trong trang Redmine và hiện giao diện dạng overlay |
| `js/app.js` | Giao diện, đọc Excel, tạo issue, gọi plugin FIS Worklogs |
| `js/forms.js` | Đọc form tạo issue của Redmine và dựng dữ liệu gửi đi (giữ mặc định, ghi đè theo Excel) |
| `js/core.js` | Hàm thuần: nhận diện cột, đọc ngày, giờ, cờ, so khớp lựa chọn, đọc lỗi. Có unit test |
| `css/style.css` | Giao diện. Mọi class có tiền tố `swi-` để không lẫn với CSS của Redmine |
| `tests/core.test.js` | Unit test, chạy bằng `node --test` trên GitHub Actions |
