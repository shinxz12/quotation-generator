# Hướng dẫn tạo lại 21 bộ hồ sơ

## Yêu cầu

Đọc file này trước khi chạy lại quy trình.

File dữ liệu nguồn:

```text
generator/fix.xlsx
```

Ba file mẫu nằm cùng thư mục `generator`:

- `BG_Xóm Chiếu.xlsx`
- File hợp đồng `.docx` bắt đầu bằng `2.`
- File biên bản nghiệm thu `.docx` bắt đầu bằng `3.`

`fix.xlsx` là nguồn số liệu chuẩn tuyệt đối. Không lấy số tiền từ output cũ hoặc `generate.py` cũ.

## Khi nào cần tạo lại?

Chạy lại sau khi sửa một trong các nội dung sau trong `fix.xlsx`:

- Tên đơn vị
- Ngày
- Hạng mục
- Đơn vị tính
- Số lượng
- Đơn giá
- Phí dịch vụ
- VAT
- Tổng tiền

## Yêu cầu dành cho Codex/Claude

Có thể gửi yêu cầu:

> Đọc `generator/HUONG_DAN_GEN_LAI.md`, sau đó tạo lại toàn bộ hồ sơ từ `generator/fix.xlsx`. Phải kiểm tra số liệu và render đầu ra trước khi báo hoàn tất.

## Quy trình chạy

Đứng tại thư mục gốc `baogia`:

```bash
cd /Users/riley/workspaces/baogia
```

### 1. Kiểm tra parser nguồn

```bash
node --test generator/tests/generator.test.mjs
```

Kết quả yêu cầu: tất cả test đều `pass`.

### 2. Tạo báo giá Excel và manifest

```bash
node generator/generate_quotes.mjs
```

Script này:

- Đọc `generator/fix.xlsx`
- Tính và đối chiếu số liệu theo công thức nguồn
- Tạo báo giá `.xlsx`
- Tạo `generator/output/manifest.json`

### 3. Tạo hợp đồng và biên bản nghiệm thu

```bash
python3 generator/generate_docs.py
```

Script này đọc `manifest.json` rồi tạo:

- Hợp đồng dịch vụ `.docx`
- Biên bản nghiệm thu `.docx`

### 4. Kiểm tra đối chiếu

```bash
python3 generator/validate_outputs.py
```

Kết quả đúng phải có dạng:

```text
Validated 21/21 sets, 63/63 deliverables, zero cross-document total mismatches.
```

Số lượng có thể thay đổi nếu thêm hoặc xóa đơn vị trong `fix.xlsx`. Khi đó phải cập nhật test/validator để dùng số lượng mới, không được bỏ qua kiểm tra.

## Output

Kết quả được lưu tại:

```text
generator/output/
```

Mỗi đơn vị có một thư mục:

```text
DDMM_Tên đơn vị/
├── DDMM_Tên đơn vị_BG.xlsx
├── DDMM_Tên đơn vị_HDDV.docx
└── DDMM_Tên đơn vị_BBNT.docx
```

## Lưu ý khi dữ liệu thay đổi

Nếu chỉ sửa giá trị của đơn vị hiện có, có thể chạy lại trực tiếp.

Nếu xóa hoặc đổi tên đơn vị, phải dọn `generator/output` cũ trước khi chạy để không còn thư mục thừa. Chỉ xóa output sau khi xác nhận đây là dữ liệu được sinh tự động; không xóa `fix.xlsx` hoặc ba file mẫu.

Nếu thêm một đơn vị mới:

1. Bổ sung dữ liệu và công thức đúng cấu trúc trong `fix.xlsx`.
2. Bổ sung địa chỉ đơn vị vào biến `ADDRESSES` trong `generator/generate_docs.py`.
3. Cập nhật số lượng kỳ vọng trong test và validator.
4. Chạy toàn bộ quy trình từ bước 1.

## Quy tắc số liệu bắt buộc

- Dòng chi tiết: `Thành tiền = Số lượng × Đơn giá`.
- Phí dịch vụ: lấy theo công thức và giá trị của `fix.xlsx`.
- VAT: lấy theo công thức và giá trị của `fix.xlsx`.
- Tổng sau VAT trong báo giá, hợp đồng và biên bản phải giống nhau.
- Số tiền bằng chữ phải khớp tổng sau VAT.
- Không tự suy đoán số tiền từ script hoặc output cũ.
- Không được dùng công thức tổng cộng cả dòng tiêu đề nhóm và dòng chi tiết vì sẽ gây cộng trùng.

## Kiểm tra trực quan bắt buộc

Sau khi validation đạt, cần render và xem:

- Toàn bộ 21 báo giá Excel
- Toàn bộ hợp đồng Word
- Toàn bộ biên bản nghiệm thu Word

Kiểm tra:

- Bảng không bị vỡ hoặc mất viền
- Nội dung không bị cắt
- Không còn tên hoặc địa chỉ Xóm Chiếu trong hồ sơ đơn vị khác
- Không sai ngắt trang
- Tổng tiền hiển thị rõ và đúng

Không báo hoàn tất nếu chỉ chạy script mà chưa kiểm tra số liệu và render.

## Các file thực thi

```text
generator/generate_quotes.mjs
generator/generate_docs.py
generator/validate_outputs.py
generator/lib/source.mjs
generator/lib/naming.mjs
generator/tests/generator.test.mjs
```

Không sửa ba file mẫu hoặc `fix.xlsx` trong quá trình sinh output.

## Đóng gói ZIP để mở trên Windows

Không nên dùng lệnh `zip` cũ hoặc công cụ nén không ghi tên file bằng UTF-8.
Sau khi tạo và kiểm tra hồ sơ, chạy:

```bash
python3 generator/package_for_windows.py
```

Kết quả:

```text
generator/ho_so_21_don_vi_windows.zip
```

Script chuẩn hóa tên thư mục/file tiếng Việt sang Unicode NFC, bật cờ UTF-8,
loại file hệ thống macOS và kiểm tra CRC trước khi bàn giao.
