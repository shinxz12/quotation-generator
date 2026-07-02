# Deploy công cụ báo giá lên Coolify

## Tạo application

1. Push source code lên Git repository.
2. Trong Coolify, tạo **Application → Dockerfile**.
3. Chọn repository và branch.
4. Port ứng dụng: `8000`.

## Biến môi trường

```text
APP_PASSWORD=Pass@123
SECRET_KEY=<chuỗi ngẫu nhiên dài tối thiểu 32 ký tự>
DATABASE_PATH=/data/app.db
TEMPLATE_ROOT=/data/templates
WORK_ROOT=/work/jobs
RETENTION_HOURS=24
MAX_UPLOAD_MB=20
SECURE_COOKIE=1
```

Nên đổi `APP_PASSWORD` ngay sau lần deploy đầu.

## Persistent storage

Tạo hai volume:

```text
/data
/work
```

`/data` chứa SQLite và các bộ template đã lưu, bắt buộc phải persistent.
`/work` chứa upload, snapshot template của từng job và output tối đa 24 giờ; nên
persistent để job không mất khi container restart.

## Health check

```text
GET /health
```

Kết quả:

```json
{"status":"ok"}
```

## Backup

Backup đồng thời:

```text
/data/app.db
/data/templates/
```

Database chứa địa chỉ và metadata template; thư mục `templates` chứa ba file
Office thực tế của từng bộ. Cần khôi phục cả hai cùng nhau.

## Quy trình sử dụng

1. Đăng nhập bằng mật khẩu cấu hình.
2. Chọn bộ template hoặc giữ **Template mặc định**.
3. Upload `fix.xlsx`; có thể thay riêng báo giá, hợp đồng hoặc biên bản.
4. Bổ sung các địa chỉ còn thiếu.
5. Bấm **Tạo hồ sơ ZIP**.
6. Chờ trạng thái `completed` và tải `output.zip`.
7. Nếu muốn dùng lại bộ ba file đã resolve, nhập tên tại **Lưu bộ template**.
   Khi trùng tên, xác nhận ghi đè toàn bộ ba file.

Tên file trong ZIP được chuẩn hóa NFC và UTF-8 để mở đúng trên Windows.
