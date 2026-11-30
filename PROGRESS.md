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

## Trạng thái
- [x] v1 theo API chuẩn: sai với Redmine FIS.
- [x] v2 theo plugin FIS Worklogs: Phase/Type of work đọc riêng cho từng issue, có Period, OT, X-Jobs.
- [ ] Người dùng thử v2 với Redmine thật.

## Việc có thể làm tiếp
- Nếu Type of work phụ thuộc Phase: lấy request phát sinh khi đổi Phase trong form, rồi kiểm tra theo cặp Phase/Type.
- Kiểm tra trùng dựa trên bảng WorkLog của issue, vì worklog ở trạng thái "Pending" có thể chưa thành time entry.
