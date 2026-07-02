# Hướng dẫn tạo bộ 3 file (Hợp đồng / Biên bản / Báo giá) cho từng UBND

## Dùng template tùy chỉnh trên giao diện web

Khi upload file dữ liệu, chọn một bộ trong mục **Bộ template**. Nếu không chọn
bộ đã lưu, hệ thống dùng ba file mặc định trong `generator/`.

Có thể tải lên riêng từng file:

- báo giá `.xlsx`;
- hợp đồng `.docx`;
- biên bản nghiệm thu `.docx`.

File được tải lên sẽ thay riêng file tương ứng. File không tải lên được kế thừa
từ bộ đang chọn. Hệ thống chụp một bản đủ ba file cho job, nên việc ghi đè bộ đã
lưu sau đó không làm thay đổi job đang chạy.

Sau khi job ở trạng thái `completed`, nhập tên tại **Lưu bộ template** để dùng
lại. Nếu tên đã tồn tại, hệ thống yêu cầu xác nhận trước khi thay cả ba file.
`Template mặc định` không thể bị ghi đè.

Template tùy chỉnh vẫn phải giữ các vị trí bảng và chuỗi mẫu mà generator dùng
để điền dữ liệu. File đúng định dạng nhưng thay đổi cấu trúc không tương thích
sẽ làm job chuyển sang `failed` và hiển thị lỗi.

## Cấu trúc thư mục

```
baogia/
├── data.xlsx              ← File dữ liệu nguồn (KHÔNG đổi tên)
├── hop_dong.docx          ← Template hợp đồng (KHÔNG sửa)
├── bien_ban_nghiem_thu.docx  ← Template biên bản (KHÔNG sửa)
├── bao_gia.xlsx           ← Template báo giá (KHÔNG sửa)
├── generate.py            ← Script tạo file (file này)
└── output/                ← Kết quả xuất ra ở đây
    ├── 2. Cáp quang/      ← UBND từ sheet "2. Cáp quang" (30 UBND)
    │   ├── 1206_UBND An Hội Tây/
    │   │   ├── hop_dong.docx
    │   │   ├── bien_ban_nghiem_thu.docx
    │   │   └── bao_gia.xlsx
    │   └── ...
    └── 3. Fix/            ← UBND từ sheet "3. Fix" (23 UBND)
        └── ...
```

---

## Cách chạy lần đầu (cài đặt môi trường)

Chỉ cần cài một lần duy nhất:

```bash
pip install openpyxl
```

---

## Cách chạy script

1. Mở terminal / command prompt
2. `cd` vào thư mục chứa `generate.py`
3. Chạy:

```bash
python generate.py
```

Script sẽ tự động:
- Đọc dữ liệu từ `data.xlsx` (các sheet "2. Cáp quang" và "3. Fix")
- Đánh số hợp đồng theo ngày (01, 02, 03… cho mỗi ngày)
- Tạo 3 file cho từng UBND vào thư mục `output/`

Sau khi chạy xong, chạy thêm lệnh sau để phân loại output theo sheet:

```bash
python organize.py
```

Hoặc nói với Claude: _"Move các folder output vào đúng thư mục sheet như cũ"_

---

## Khi có đợt mới (data mới)

### Bước 1 – Cập nhật data.xlsx

Thêm UBND mới vào `data.xlsx` theo đúng định dạng cũ:
- **Màu vàng + bold** ở cột B = tên UBND (dòng header)
- **Cột A** = ngày (dạng datetime, dùng merge cell theo ngày)
- Cột C = tên hạng mục, D = ĐVT, E = SL, F = đơn giá

### Bước 2 – Thêm địa chỉ (nếu có UBND mới)

Mở `generate.py`, tìm phần `ADDRESSES = {` và thêm dòng:

```python
'UBND Tên Mới': 'Số X Đường Y, Phường Z, Quận W, TP. Hồ Chí Minh',
```

Tên phải khớp chính xác với tên UBND trong data.xlsx (sau khi đã bỏ số thứ tự đầu dòng như `"1. "` và ghi chú cuối như `"(HỖ TRỢ)"`).

### Bước 3 – Xóa output cũ và chạy lại

```bash
# Xóa output cũ
rm -rf output/

# Tạo lại toàn bộ
python generate.py
```

Sau khi generate xong, nói với Claude _"Move output vào đúng thư mục sheet"_ — Claude sẽ phân loại 53 folder vào `output/2. Cáp quang/` và `output/3. Fix/` dựa theo data.xlsx.

> **Lưu ý địa chỉ:** Địa chỉ UBND dùng format mới sau khi bỏ cấp quận: `Số X Đường Y, Phường/Xã Z, TP. Hồ Chí Minh`. Các UBND thuộc tỉnh Bình Dương (Dĩ An, Lái Thiêu…) đã được đổi sang `TP. Hồ Chí Minh` theo quy hoạch mới.

---

## Cấu trúc số hợp đồng

Format: `{STT}{DDMM}/2026/HDDV/SUNEDU -TECHINO`

- `STT` = số thứ tự của UBND trong ngày đó (01, 02, 03…)
- `DDMM` = ngày + tháng (ví dụ: 1206 = ngày 12 tháng 06)

Ví dụ: UBND thứ 3 trong ngày 12/06 → `031206/2026/HDDV/SUNEDU -TECHINO`

---

## Logic tính tiền

| Dòng | Công thức |
|------|-----------|
| TỔNG TIỀN | Σ (Nhân công + Vật tư) |
| PHÍ DỊCH VỤ | TỔNG TIỀN × 12% |
| TỔNG TIỀN TRƯỚC THUẾ | TỔNG TIỀN + PHÍ DỊCH VỤ |
| THUẾ VAT (8%) | TRƯỚC THUẾ × 8% (làm tròn) |
| THÀNH TIỀN SAU THUẾ | TRƯỚC THUẾ + THUẾ VAT |

---

## Lưu ý khi dùng lại với Claude

Nếu muốn Claude chạy lại script này trong phiên làm việc mới, cần đảm bảo:

1. Thư mục `baogia/` được kết nối (selected folder)
2. File `generate.py` nằm trong thư mục đó
3. Script `unpack.py` có sẵn trong plugin của Claude (tự động có nếu dùng Cowork)

Nói với Claude: _"Chạy lại script generate.py trong thư mục baogia để tạo bộ 3 file cho từng UBND"_

---

## Troubleshooting

| Lỗi | Nguyên nhân | Cách sửa |
|-----|-------------|----------|
| `KeyError: 'UBND Tên X'` | UBND chưa có địa chỉ | Thêm vào dict `ADDRESSES` trong `generate.py` |
| Tên UBND không được thay thế trong file | Tên không khớp chính xác | Kiểm tra khoảng trắng, dấu, viết hoa/thường |
| Số tiền sai | Dữ liệu SL hoặc đơn giá trống | Kiểm tra cột E, F trong data.xlsx |
| File output bị lỗi khi mở | Template bị chỉnh sửa | Dùng lại template gốc |
| File bị "Permission denied" khi chạy | File đang mở trong Word | Đóng file Word rồi chạy lại |
| Folder không được move vào đúng sheet | Tên UBND có suffix lạ (không phải HỖ TRỢ) | Nhờ Claude move thủ công |
