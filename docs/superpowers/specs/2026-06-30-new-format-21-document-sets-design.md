# Thiết kế tạo 21 bộ hồ sơ từ `new_format/fix.xlsx`

## Mục tiêu

Tạo 21 bộ hồ sơ trong `new_format/output/`. Mỗi đơn vị có một thư mục riêng chứa:

- Báo giá `.xlsx`
- Hợp đồng dịch vụ `.docx`
- Biên bản nghiệm thu `.docx`

## Nguồn dữ liệu chuẩn

`new_format/fix.xlsx` là nguồn chuẩn duy nhất cho:

- Thứ tự đơn vị
- Ngày lập hồ sơ
- Tên đơn vị
- Nhóm hạng mục và chi tiết hạng mục
- Đơn vị tính, số lượng, đơn giá
- Thành tiền trước VAT của từng hạng mục
- Phí dịch vụ 12%
- VAT 8%
- Tổng tiền sau VAT

Không lấy lại số tiền đã tính từ `generate.py` hoặc các file đầu ra cũ. Script cũ chỉ được tham khảo về cách nhận diện nhóm dữ liệu và cách thay nội dung trong biểu mẫu.

## Quy tắc tạo hồ sơ

1. Đọc từng dòng tiêu đề đơn vị trong `fix.xlsx` và lần theo chính các dòng được công thức tổng của đơn vị tham chiếu.
2. Giữ nguyên các nhóm hạng mục thực tế của từng đơn vị; không giả định chỉ có Nhân công và Vật tư.
3. Lấy giá trị tài chính từ công thức của nguồn và kiểm tra lại bằng phép tính độc lập:
   - Thành tiền chi tiết = Số lượng × Đơn giá.
   - Phí dịch vụ = 12% tổng các nhóm chịu phí theo đúng công thức nguồn.
   - VAT = 8% giá trị trước thuế, làm tròn theo công thức nguồn.
   - Sau VAT = Trước VAT + VAT.
4. Đánh số hợp đồng lại theo từng ngày, bắt đầu từ `01`, theo thứ tự đơn vị xuất hiện trong nguồn.
5. Giữ nguyên bố cục, font, bảng biểu, header/footer và định dạng của ba mẫu Xóm Chiếu.
6. Thay toàn bộ dữ liệu đặc thù của Xóm Chiếu bằng dữ liệu đơn vị tương ứng, gồm tên, ngày, số hợp đồng, địa chỉ (nếu có nguồn đáng tin cậy trong tài liệu hiện có), hạng mục và số tiền bằng chữ/số.

## Cấu trúc đầu ra

```text
new_format/output/
└── <DDMM>_<Tên đơn vị>/
    ├── <DDMM>_<Tên đơn vị>_BG.xlsx
    ├── <DDMM>_<Tên đơn vị>_HDDV.docx
    └── <DDMM>_<Tên đơn vị>_BBNT.docx
```

Tên file sẽ được làm sạch các ký tự không hợp lệ nhưng giữ nguyên dấu tiếng Việt.

## Kiểm tra chất lượng

- Đúng 21 thư mục và 63 file đầu ra.
- Mỗi đơn vị có đủ ba loại tài liệu.
- Tổng tiền trong báo giá, hợp đồng và biên bản khớp `fix.xlsx`.
- Số tiền bằng chữ khớp tổng tiền sau VAT.
- Không còn dữ liệu Xóm Chiếu trong hồ sơ của đơn vị khác.
- Không có lỗi công thức Excel phổ biến.
- Render và kiểm tra trực quan toàn bộ sheet báo giá và toàn bộ trang Word; sửa lỗi tràn bảng, mất chữ, sai ngắt trang hoặc lệch định dạng.
- Xuất bảng đối soát tổng hợp cho quá trình QA nội bộ; không coi bảng này là một phần của bộ hồ sơ giao người dùng.

## Phạm vi

Không sửa `fix.xlsx` và ba file mẫu gốc. Luồng tạo mới phải có thể chạy lại để tái tạo đầu ra từ nguồn.
