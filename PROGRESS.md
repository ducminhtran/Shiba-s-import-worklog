# PROGRESS – Shiba Import Worklog

## Quyết định (30/11/2026)
- Chỉ import **Worklog** (time entries) vào issue có sẵn, không tạo task.
- Host trên **GitHub Pages**, web tĩnh, không có backend.
- Không chắc Redmine có bật CORS, nên có 2 chế độ:
  - **Bookmarklet** (`js/inject.js`): chạy trong trang Redmine, cùng nguồn, không cần CORS. Tự lấy API key từ `/my/api_key`.
  - **Trực tiếp** (`index.html`): chỉ chạy khi Redmine dùng https và đã bật CORS.
- Xác thực bằng **API key** của từng người.
- Máy dev không có Node/Git. Code được upload qua giao diện web GitHub và kiểm tra bằng GitHub Actions (`.github/workflows/ci.yml`).

## Kiểm tra Redmine công ty (30/11/2026): https://redmine.fis.com.vn
- REST API **đã bật**: `/users/current.json` trả 401 kèm `WWW-Authenticate: Basic realm="Redmine API"`.
- **Không có CORS**: preflight OPTIONS trả 404, không có `Access-Control-Allow-Origin`. Chế độ trực tiếp không chạy được.
- **Không có Content-Security-Policy**, có `#top-menu` và `#main`. Bookmarklet chạy được.
- Redmine cài ở thư mục gốc (không có sub-path). Server là nginx.
- `DEFAULT_REDMINE_URL` trong `js/app.js` đặt là địa chỉ này.

## Trạng thái
- [x] v1: đọc Excel, kiểm tra, phát hiện trùng, import, xuất kết quả, file mẫu.
- [ ] Chờ upload lên GitHub, bật Pages và thử với Redmine thật.

## Việc có thể làm tiếp
- Hỗ trợ custom field của time entry.
- Thêm import task (issue) nếu cần.
