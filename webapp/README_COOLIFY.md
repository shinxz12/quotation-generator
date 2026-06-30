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

`/data` chứa SQLite và bắt buộc phải persistent. `/work` chứa upload/output tối đa
24 giờ; nên persistent để job không mất khi container restart.

## Health check

```text
GET /health
```

Kết quả:

```json
{"status":"ok"}
```

## Backup

Backup file:

```text
/data/app.db
```

Đây là database địa chỉ đã bổ sung từ giao diện.

## Quy trình sử dụng

1. Đăng nhập bằng mật khẩu cấu hình.
2. Upload `fix.xlsx`.
3. Bổ sung các địa chỉ còn thiếu.
4. Bấm **Tạo hồ sơ ZIP**.
5. Chờ trạng thái `completed`.
6. Tải `output.zip`.

Tên file trong ZIP được chuẩn hóa NFC và UTF-8 để mở đúng trên Windows.
