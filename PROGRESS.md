# PROGRESS – Shiba Import Worklog

## Quyết định
- 30/11/2026: Chỉ import **Worklog** vào issue có sẵn, không tạo task. Host trên **GitHub Pages**, web tĩnh.
- 30/11/2026: Redmine FIS **không bật CORS**, nên chỉ dùng **bookmarklet** (`js/inject.js`) chạy trong trang Redmine. Đã bỏ chế độ "kết nối trực tiếp".
- 30/11/2026: Redmine FIS log time qua plugin **FIS Worklogs**, không dùng `/time_entries.json`. Code đã chuyển sang plugin này.
- Máy dev không có Node/Git. Code được upload qua giao diện web GitHub và kiểm tra bằng GitHub Actions (`ci.yml`).

## Plugin FIS Worklogs (đọc từ DevTools ngày 30/11/2026)
- `GET /issues/:id/fis_worklogs/new` (XHR) trả HTML `<form class="fis-wl-form" action="/issues/:id/fis_worklogs">` gồm:
  - `authenticity_token`, `worklog[period]` (0/1), `worklog[start_date]`, `worklog[end_date]` (khi period=1), `worklog[hours]` (Hour per day)
  - `worklog[overtime]` (0/1), `worklog[xjob]` (0/1)
  - `select worklog[phase]` (id `fis_wl_phase`), `select worklog[activity_id]` (id `fis_wl_activity`), `textarea worklog[comments]`
  - Tên issue nằm trong `[data-field="issue"] .fis-wl-static`.
- `POST /issues/:id/fis_worklogs` trả 200 kèm JSON 21 byte khi thành công, 422 kèm JSON khi lỗi. **Chưa thấy nội dung JSON** trả về; code đang đọc lỗi theo nhiều định dạng (`C.flattenErrors`).
- Phase của issue #186611: 176 Daily Activity, 183 Training, 184 Meeting, 185 Seminar, 186 Presales, 187 Research, 188 Others.
- Type of work: 11 Create, 12 Correct, 21 Study, 20 Review, 19 Test.
- Theo người dùng: Phase **khác nhau giữa các dự án**; Type of work **có thể** đổi theo Phase (chưa xác định được endpoint); **cần** log theo khoảng ngày.

## Redmine FIS (kiểm tra ngày 30/11/2026)
- REST API bật, không có CORS, không có CSP, nginx, Redmine cài ở thư mục gốc.

## Tạo issue (30/11/2026)
- Người dùng xác nhận: import worklog vào issue có sẵn đã chạy được.
- Yêu cầu mới: dòng để trống Issue ID và có Subject thì tạo issue mới. Các dòng cùng **Subject + Start date** (thêm điều kiện cùng dự án) dùng chung issue tạo ở dòng đầu tiên.
- Form tạo issue của FIS (`POST /projects/pqa_activity_2020/issues` trả 302) có các trường bắt buộc: Tracker, Subject, Description, Status, Priority, Start date, Due date, Component, Original Estimate, Security Level (mặc định Internal). Có link "Assign to me".
- Cách làm (`js/forms.js`): đọc form `/projects/:p/issues/new`, giữ mọi giá trị mặc định, ghi đè theo Excel bằng cách ghép tên cột với **nhãn** trong form. Gửi POST giống trình duyệt, rồi lấy ID từ URL sau khi chuyển hướng.
- Mặc định khi bỏ trống: Description = Subject; Start/Due = ngày log sớm nhất/muộn nhất; Assignee = bản thân; Original Estimate = tổng số giờ log.
- Phase/Type of work của issue mới được kiểm tra trước, bằng form worklog của một issue có sẵn trong cùng dự án. Sau khi tạo issue, web kiểm tra lại với form thật của issue đó.
- Chưa xác minh: nhãn "Original Estimate" là custom field hay `estimated_hours` (code xử lý được cả hai); nhãn Component có thể ứng với `issue[category_id]`.

## Trạng thái
- [x] v1 theo API chuẩn: sai với Redmine FIS.
- [x] v2 theo plugin FIS Worklogs: Phase/Type of work đọc riêng cho từng issue, có Period, OT, X-Jobs.
- [x] Người dùng thử v2: log work vào issue có sẵn chạy được.
- [x] v3: tạo issue từ Excel (`js/forms.js`), gom nhóm theo Dự án + Subject + Start date.
- [x] Người dùng thử v3: tạo issue được, nhưng issue ở trạng thái **Open không nhận worklog**.
- [x] v3.1: sau khi tạo issue, web đổi Status qua form sửa trên trang `/issues/:id` (`setIssueStatus`, chỉ ghi đè `issue[status_id]`), rồi mới log work. Trạng thái đích nhập trên giao diện, mặc định "In Progress", lưu trong localStorage `swi.newStatus`.
- [x] v3.2 (người dùng muốn issue mới kết thúc ở **Closed**): đổi trạng thái 2 bước. ① Ngay sau khi tạo: "In Progress" (`swi.newStatus`). ② Khi **mọi** dòng của issue đã log thành công: "Closed" (`swi.finalStatus`). Không đặt Closed ngay từ đầu vì issue Closed có thể không nhận worklog (chưa xác minh).
- [x] v3.3: workflow FIS phải đi **Completed rồi mới Closed**. Ô ② nhận chuỗi trạng thái cách nhau bởi dấu phẩy, mặc định "Completed, Closed" (key `swi.finalStatuses`). Web chuyển lần lượt; nếu lỗi giữa chừng, lần Import sau tiếp tục từ bước bị lỗi (`g.finalStep`).
- [ ] Người dùng thử v3.1–v3.3. Chưa xác minh tên trạng thái thật của FIS và workflow có bắt điền thêm trường nào khi chuyển trạng thái không.
- [ ] Chưa xử lý: issue **có sẵn** đang ở Open (hiện chỉ đổi trạng thái cho issue mới tạo).

## Việc có thể làm tiếp
- Nếu Type of work phụ thuộc Phase: lấy request phát sinh khi đổi Phase trong form, rồi kiểm tra theo cặp Phase/Type.
- Kiểm tra trùng dựa trên bảng WorkLog của issue, vì worklog ở trạng thái "Pending" có thể chưa thành time entry.
