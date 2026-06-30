# Thiết kế công cụ tạo hồ sơ báo giá trên Coolify

## Mục tiêu

Xây dựng web tool nội bộ cho phép:

1. Đăng nhập bằng một mật khẩu dùng chung.
2. Upload một file dữ liệu `.xlsx` theo cấu trúc `new_format/fix.xlsx`.
3. Phân tích số liệu và kiểm tra địa chỉ của từng đơn vị.
4. Chặn tạo hồ sơ nếu còn thiếu địa chỉ.
5. Cho phép bổ sung/sửa địa chỉ và lưu lâu dài vào SQLite.
6. Tạo ba hồ sơ cho mỗi đơn vị bằng bộ template cố định hiện tại.
7. Trả về `output.zip` tương thích Windows.
8. Tự xóa file upload và output sau 24 giờ.

## Phạm vi MVP

### Bao gồm

- Một bộ template cố định được đóng gói cùng ứng dụng:
  - Báo giá Excel.
  - Hợp đồng dịch vụ Word.
  - Biên bản nghiệm thu Word.
- Upload duy nhất file dữ liệu `.xlsx`.
- Quản lý database địa chỉ.
- Tạo, kiểm tra và tải ZIP.
- Docker/Coolify deployment.

### Chưa bao gồm

- Upload hoặc quản lý phiên bản template từ giao diện.
- Tài khoản nhiều người dùng, phân quyền hoặc nhật ký theo người dùng.
- Tạo hồ sơ từ định dạng dữ liệu khác.
- Tự động tin cậy mọi địa chỉ thu thập được từ Internet mà không có trạng thái xác minh.

## Kiến trúc

Ứng dụng chạy trong một container:

- FastAPI cung cấp HTTP API, session, giao diện HTML và orchestration.
- Node.js chạy generator báo giá Excel hiện tại.
- Python chạy generator Word, validator và ZIP packager.
- LibreOffice và font tiếng Việt phục vụ render/kiểm tra tài liệu.
- SQLite lưu địa chỉ, alias và trạng thái job.
- Persistent volume `/data` lưu SQLite.
- Working volume `/work` lưu upload/output tạm thời.

Không tách worker/service ở MVP. Một semaphore toàn cục giới hạn chỉ một job generator chạy tại một thời điểm.

## Xác thực

- Trang `/login` yêu cầu mật khẩu chung.
- Mật khẩu lấy từ biến môi trường `APP_PASSWORD`, mặc định `Pass@123`.
- Secret ký session lấy từ `SECRET_KEY`; production bắt buộc cấu hình giá trị riêng.
- So sánh mật khẩu constant-time.
- Session cookie đặt `HttpOnly`, `Secure` khi chạy HTTPS và `SameSite=Lax`.
- Tất cả trang, API, file upload và download ngoài `/login` và `/health` đều yêu cầu session hợp lệ.

## Luồng người dùng

1. Người dùng đăng nhập.
2. Upload `.xlsx`.
3. Hệ thống lưu file vào thư mục job riêng và chạy parser ở chế độ chỉ đọc.
4. Hệ thống hiển thị:
   - Số đơn vị.
   - Ngày và tên đơn vị.
   - Tổng trước thuế, VAT và sau thuế.
   - Lỗi cấu trúc/công thức nếu có.
   - Trạng thái địa chỉ.
5. Tên đơn vị được chuẩn hóa Unicode NFC, chữ hoa/thường và tiền tố `UBND` để tìm:
   - Tên chính trong bảng `addresses`.
   - Các cách viết khác trong `address_aliases`.
6. Nếu thiếu địa chỉ:
   - Job chuyển sang trạng thái `missing_addresses`.
   - Nút tạo ZIP bị khóa.
   - Giao diện hiển thị form nhập địa chỉ cho từng đơn vị còn thiếu.
7. Khi lưu địa chỉ:
   - Tạo hoặc cập nhật bản ghi địa chỉ.
   - Tạo alias cho đúng chuỗi tên trong file upload.
   - Đánh dấu nguồn là `manual`.
   - Kiểm tra lại toàn job.
8. Khi đủ địa chỉ, người dùng bấm “Tạo hồ sơ”.
9. Backend tạo báo giá, hợp đồng, biên bản, đối soát số liệu và đóng ZIP.
10. Người dùng tải `output.zip`.
11. Upload, thư mục làm việc và ZIP bị xóa sau 24 giờ; database địa chỉ được giữ lại.

## Giao diện

### `/login`

- Một ô mật khẩu.
- Nút đăng nhập.
- Thông báo sai mật khẩu không tiết lộ chi tiết.

### `/`

- Khu vực kéo/thả hoặc chọn file `.xlsx`.
- Mô tả ngắn cấu trúc file được hỗ trợ.
- Danh sách job gần đây chưa hết hạn.

### `/jobs/{id}`

- Trạng thái job: `uploaded`, `invalid`, `missing_addresses`, `ready`, `generating`, `completed`, `failed`, `expired`.
- Bảng đơn vị và số liệu tổng.
- Danh sách lỗi parser.
- Form bổ sung địa chỉ còn thiếu.
- Nút tạo hồ sơ chỉ bật khi `ready`.
- Nút tải ZIP khi `completed`.

### `/addresses`

- Tìm kiếm theo tên chính hoặc alias.
- Thêm, sửa địa chỉ.
- Xem nguồn, trạng thái xác minh và ngày cập nhật.
- Không xóa cứng; cho phép đánh dấu inactive để giữ audit.

## Database

### `addresses`

- `id`
- `canonical_name`
- `normalized_name` unique
- `address`
- `source_type`: `official`, `secondary`, `manual`
- `source_url`
- `verification_status`: `verified`, `needs_review`
- `active`
- `created_at`
- `updated_at`

### `address_aliases`

- `id`
- `address_id`
- `alias`
- `normalized_alias` unique
- `created_at`

### `jobs`

- `id` UUID
- `status`
- `original_filename`
- `upload_path`
- `output_path`
- `unit_count`
- `error_message`
- `created_at`
- `expires_at`

### `job_units`

- `id`
- `job_id`
- `source_row`
- `unit_name`
- `normalized_name`
- `address_id` nullable
- `address_snapshot` nullable
- `pre_tax`
- `vat`
- `after_tax`

`address_snapshot` được chốt khi bắt đầu generate để hồ sơ có thể audit ngay cả khi database địa chỉ được sửa sau đó.

## Nguồn dữ liệu địa chỉ

Database được seed:

- Danh sách 168 phường, xã và đặc khu của TP.HCM sau sắp xếp.
- Các địa chỉ đã sử dụng trong generator hiện tại.
- Dữ liệu địa điểm công khai có nguồn và ngày thu thập.

Mỗi bản ghi phải lưu URL nguồn và trạng thái xác minh. Địa điểm trung tâm hành chính công/một cửa không mặc định được coi là trụ sở UBND. Bản ghi không đủ chắc chắn được đặt `needs_review`; job sử dụng bản ghi này vẫn hiển thị cảnh báo để người dùng xác nhận trước khi generate.

Nguồn nền:

- Cổng thông tin TP.HCM về 168 đơn vị cấp xã: https://www.hochiminhcity.gov.vn/vi/web/hcm/-/tpho-chi-minh-cong-bo-168-bi-thu-phuong-xa-ac-khu-1
- Thông báo 243/TB-UBND về địa điểm bộ phận một cửa, được tổng hợp tại: https://thuvienphapluat.vn/phap-luat-doanh-nghiep/bai-viet/danh-sach-cac-trung-tam-phuc-vu-hanh-chinh-cong-cap-xa-tai-tp-hcm-tu-01-7-2025-13158.html
- Nghị quyết 1685/NQ-UBTVQH15 và danh mục mã đơn vị hành chính hiện hành dùng để xác nhận tên đơn vị.

Không thực hiện live scraping trong luồng upload. Việc cập nhật seed là tác vụ quản trị riêng, có kiểm tra và cho phép review trước khi ghi database.

## Generator và kiểm tra số liệu

- Tái sử dụng parser nguồn, generator Excel, generator Word, validator và packager hiện tại.
- `fix.xlsx` upload là nguồn chuẩn cho số liệu.
- Không cộng cả dòng subtotal và dòng chi tiết.
- Mỗi job chạy trong thư mục riêng để không dùng chung `manifest.json` hoặc output.
- Generator nhận đường dẫn input/output/database snapshot qua tham số hoặc biến môi trường; không dùng đường dẫn tuyệt đối của máy phát triển.
- Trước khi tạo ZIP:
  - Kiểm tra đủ ba file mỗi đơn vị.
  - Tổng tiền trong Excel, hợp đồng và biên bản khớp manifest.
  - Số tiền bằng chữ khớp tổng sau VAT.
  - Không còn dữ liệu template Xóm Chiếu trong đơn vị khác.
  - Không có lỗi công thức Excel phổ biến.
- ZIP chuẩn hóa mọi tên sang NFC, bật cờ UTF-8 và kiểm tra CRC.

## Xử lý lỗi

- File không phải `.xlsx`, vượt giới hạn hoặc workbook hỏng: từ chối trước khi tạo job.
- Cấu trúc sheet không hợp lệ: job `invalid`, hiển thị lỗi và vị trí dòng/cột khi có thể.
- Thiếu địa chỉ: job `missing_addresses`, không chạy generator.
- Generator thất bại: job `failed`, giữ thông báo an toàn cho người dùng và log chi tiết phía server.
- Validation thất bại: không phát hành ZIP.
- Download hết hạn: trả `410 Gone`.
- App restart khi job đang `generating`: chuyển job về `failed` khi khởi động để tránh trạng thái treo.

## Lưu trữ và cleanup

- `RETENTION_HOURS=24`.
- Cleanup chạy khi app khởi động và định kỳ mỗi giờ.
- Chỉ xóa file thuộc thư mục `/work/jobs/<job-id>`.
- Xóa job/job_units đã hết hạn sau khi xóa file thành công.
- Không xóa SQLite, template hoặc seed.
- Download không kéo dài thời hạn job.

## Bảo mật và giới hạn

- Giới hạn dung lượng upload, mặc định 20 MB.
- Tên upload không được dùng trực tiếp làm path.
- UUID cho thư mục job.
- Không giải nén file người dùng.
- Kiểm tra MIME và chữ ký ZIP/XLSX.
- CSRF token cho các form thay đổi dữ liệu.
- Rate limit nhẹ cho login và upload.
- Header bảo mật cơ bản.
- Không lưu mật khẩu mặc định trong database.

## Coolify

Một `Dockerfile` cài:

- Python runtime và dependencies.
- Node runtime và dependencies.
- LibreOffice headless.
- Font Unicode tiếng Việt.

Biến môi trường:

- `APP_PASSWORD=Pass@123`
- `SECRET_KEY=<random-secret>`
- `DATABASE_PATH=/data/app.db`
- `WORK_ROOT=/work/jobs`
- `RETENTION_HOURS=24`
- `MAX_UPLOAD_MB=20`

Mount:

- Persistent volume: `/data`
- Persistent hoặc ephemeral volume: `/work`; cleanup 24 giờ vẫn là nguồn kiểm soát chính.

Health check:

- `GET /health` trả trạng thái app và khả năng truy cập SQLite, không yêu cầu login.

## Kiểm thử và tiêu chí hoàn thành

- Login đúng/sai mật khẩu.
- Upload file hợp lệ/không hợp lệ/quá lớn.
- Parser giữ đúng số liệu nguồn.
- Thiếu địa chỉ phải chặn generate.
- Thêm địa chỉ lưu SQLite và mở khóa job.
- Alias tên đơn vị hoạt động.
- Generator tạo đủ ba file cho mỗi đơn vị.
- Cross-document totals khớp.
- ZIP UTF-8/NFC và CRC hợp lệ trên Windows.
- Cleanup xóa file/job sau 24 giờ nhưng giữ địa chỉ.
- Container build thành công.
- Smoke test upload → bổ sung địa chỉ → generate → download.
- Tài liệu hướng dẫn deploy Coolify và backup SQLite.
