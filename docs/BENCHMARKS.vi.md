# Kết quả benchmark

[English](BENCHMARKS.md)

Trang này có hai phần. Phần 1 dùng dữ liệu tự tạo và script có sẵn trong repo, ai cũng chạy lại được. Phần 2 gom các lần đo trước đây trong lúc làm bộ công cụ. Phần lớn dùng file riêng nên không chia sẻ được.

Mọi lần đo chạy trên cùng một máy Linux: Intel Core i5-12400, RAM 32 GB, LibreOffice 26.8.3.1. Nếu không ghi khác, thời gian là trung vị và tính cả lúc khởi động. Bên dưới có hai cách đo bộ nhớ khác nhau, không so trực tiếp với nhau được:

- **Đỉnh cgroup:** bộ nhớ tính cho cả cây tiến trình.
- **Đỉnh RSS:** bộ nhớ thường trú của tiến trình lớn nhất, gồm cả thư viện dùng chung.

## Tóm tắt

- **Đọc an toàn khi sheet bị kéo giãn.** Với sheet có 300 giá trị nhưng khai vùng tới hàng 50.000, bộ công cụ mất 0,14 giây và 29 MiB. Vòng lặp ô thông thường của openpyxl mất 2,77 giây và 287 MiB.
- **Sửa Excel vẫn ra kết quả đúng.** Sau khi chèn hàng, tổng của bộ công cụ đúng. openpyxl không cập nhật tham chiếu trong công thức nên tổng sai, kể cả khi đã tính lại.
- **Sửa Excel mất vài giây.** Phần lớn là thời gian LibreOffice tính lại. Nên gộp thay đổi liên quan vào một lô: sửa ba lần riêng lâu gấp khoảng ba lần sửa một lô.
- **Thư viện gốc nhanh hơn khi chỉ sửa vài chữ.** Với file nhỏ, python-docx và python-pptx mất khoảng 0,1 giây, bộ công cụ mất 0,1–0,2 giây. Với file Word dài là 0,12 giây so với 0,53 giây. Bộ công cụ chậm hơn vì còn kiểm tra file nguồn, ghi ra file mới và kiểm lại kết quả.

## 1. Bản 0.6.0, chạy lại được

Đo ngày 25/12/2026, mỗi ca năm lượt, mỗi lượt là một tiến trình mới có trần 2 GiB và không dùng swap. Bộ nhớ là đỉnh cgroup. Lúc đo, máy vẫn chạy một số việc nhẹ khác.

| Việc | Cách làm | Thời gian | Bộ nhớ | Kết quả |
|---|---|---:|---:|---|
| Đọc 300 giá trị, vùng khai `A1:Z50000` | Bộ công cụ | 0,140 giây | 28,6 MiB | |
| | openpyxl, `iter_rows()` | 2,773 giây | 286,9 MiB | |
| Tạo file 40.000 ô, chưa tính lại | Bộ công cụ | 0,175 giây | 46,0 MiB | |
| Sửa 3 ô trong file có 20.001 công thức | Bộ công cụ, một lô | 3,402 giây | 156,5 MiB | Tổng đúng |
| | Bộ công cụ, ba lô | 9,928 giây | 157,5 MiB | Tổng đúng |
| | openpyxl rồi tính lại | 3,572 giây | 188,4 MiB | Tổng đúng |
| | openpyxl, chỉ lưu | 0,538 giây | 47,3 MiB | File không còn giá trị đã tính |
| Chèn một hàng vào cùng file | Bộ công cụ | 3,074 giây | 159,5 MiB | Tổng đúng |
| | openpyxl, chưa tính lại | 0,606 giây | 48,9 MiB | Tổng sai sau khi tính lại |
| Thay chữ trong file Word nhỏ | Bộ công cụ | 0,137 giây | 32,0 MiB | |
| | python-docx | 0,082 giây | 22,8 MiB | |
| Thay chữ trong file PowerPoint nhỏ | Bộ công cụ | 0,214 giây | 41,4 MiB | |
| | python-pptx | 0,116 giây | 28,6 MiB | |

Ca đọc bằng openpyxl là vòng lặp `for row in sheet.iter_rows()` quen thuộc ở chế độ thường. Chế độ `read_only=True` của openpyxl không bị tăng bộ nhớ như vậy.

Số liệu gốc, có mức thấp nhất và cao nhất của từng ca: [2026-12-25-v0.6.0.json](benchmarks/2026-12-25-v0.6.0.json).

Để tự chạy, cần Linux có phiên systemd của người dùng. Mất khoảng hai phút:

```sh
.venv/bin/python -P verification/bench_public.py --output my-results.json --runs 5
```

## 2. Các lần đo trước

Các số này thuộc những bản cũ và chưa đo lại trên 0.6.0. File đo là file riêng nên chỉ ghi quy mô.

### Sheet thật từng làm đứng máy (24/12/2026, bản 0.5)

Một file Excel chỉ có 309 ô có dữ liệu nhưng khai vùng `A1:AME1048576`. Script duyệt sheet này bằng openpyxl chiếm khoảng 18 GB RAM và làm đứng máy. Lệnh `read` của bộ công cụ trả đủ 309 ô trong 0,2 giây, đỉnh 29 MB. Từ sự cố này, `read` chỉ duyệt những ô thật sự tồn tại.

### Sửa file Excel lớn (13/12/2026, bản 0.4)

File có khoảng 120.000 ô và 78.082 công thức. Số của bộ công cụ đo một lượt. Số của openpyxl đo trước đó một ngày, tối đa ba lượt mỗi ca, cộng thời gian sửa và tính lại.

| Việc | Bộ công cụ | openpyxl + tính lại |
|---|---:|---:|
| Sửa một ô | 5,910 giây | 6,813 giây |
| Sửa ba ô trong một lô | 5,888 giây | 6,836 giây |
| Sửa hai ô trong file nhỏ hơn | 2,435 giây | 2,871 giây |

- **Gộp lô:** sửa ba lần riêng mất 16,963 giây và ghi 66,31 MiB. Một lô mất 5,888 giây và ghi 22,09 MiB.
- **File lớn hơn:** file có 390.082 công thức mất 23,038 giây, đỉnh RSS 689,79 MiB.

### Từ bản 0.3 lên 0.4 (13/12/2026)

Trung vị ba lượt chạy trọn lệnh, riêng Excel gồm cả tính lại.

| File | Bản 0.3 | Bản 0.4 | Đỉnh RSS bản 0.4 |
|---|---:|---:|---:|
| Excel, 78.082 công thức | 7,543 giây | 5,803 giây | 440,2 MiB |
| Excel, bảng ngân sách nhỏ | 1,361 giây | 1,360 giây | 339,2 MiB |
| Word, 1.653 đoạn và 49 bảng | 0,602 giây | 0,496 giây | 49,9 MiB |
| Word, bản tóm tắt ngắn | 0,169 giây | 0,159 giây | 29,8 MiB |
| PowerPoint, 7 slide | 0,304 giây | 0,287 giây | 46,8 MiB |
| PowerPoint, dashboard 2 slide | 0,232 giây | 0,236 giây | 41,9 MiB |

### Word và PowerPoint so với thư viện gốc (12/12/2026, bản 0.3)

Trung vị ba đến năm lượt mỗi ca, tổng cộng 30 lượt.

| File | Bộ công cụ | python-docx / python-pptx | Đỉnh RSS, bộ công cụ / thư viện |
|---|---:|---:|---:|
| Word, 9 đoạn | 0,142 giây | 0,071 giây | 29,7 / 28,7 MiB |
| Word, 1.653 đoạn và 49 bảng | 0,532 giây | 0,121 giây | 50,0 / 48,8 MiB |
| PowerPoint, 2 slide | 0,191 giây | 0,107 giây | 41,9 / 38,1 MiB |
| PowerPoint, 7 slide | 0,253 giây | 0,114 giây | 46,8 / 40,4 MiB |

### Tạo file mới

| File | Bản | Số lượt | Thời gian | Đỉnh RSS |
|---|---|---:|---:|---:|
| Excel, bảng ngân sách nhỏ | 0.4 | 5 | 0,047 giây | 19,0 MiB |
| Word, 2 trang | 0.4 | 3 | 0,047 giây | 19,0 MiB |
| PowerPoint, 2 slide | 0.4 | 3 | 0,135 giây | 71,4 MiB |
| Excel, 120.641 ô và 78.082 công thức, khai theo dòng lặp | 0.2 | 3 | 0,294 giây | 14,3 MiB |

Với file cuối, LibreOffice tính lại mất thêm 2,403 giây và đẩy đỉnh của cả quy trình lên 441 MiB. Khai các dòng lặp theo khối giúp JSON đầu vào giảm từ 14,5 MB xuống 48 KB.

### Trước khi có bộ công cụ: Python so với Rust (04/12/2026)

Bộ công cụ phát triển từ một chương trình chuyên tạo đúng file 78.082 công thức kể trên, ban đầu viết bằng openpyxl rồi chuyển sang Rust. Các số này cho thấy lý do chọn Rust, không phải số đo của bộ công cụ. Trung vị ba lượt:

| Bước | Python + openpyxl | Rust |
|---|---:|---:|
| Dựng file | 4,303 giây | 0,209 giây |
| Đỉnh RSS khi dựng | 92,62 MiB | 5,47 MiB |
| Dựng, tính lại và kiểm tra | 6,971 giây | 2,871 giây |

Đỉnh bộ nhớ của cả quy trình đều khoảng 227 MiB (cgroup), vì phần này do LibreOffice quyết định.

### Độ an toàn trên file thật (24/12/2026)

Chèn rồi xóa một hàng trên bản chép của 91 file Excel thật, để xem file có trở về như cũ không:

| Kết quả | Số file |
|---|---:|
| Giống hệt | 67 |
| Cùng nội dung, chỉ khác cách ghi tương đương | 4 |
| Từ chối có nêu lý do | 19 |
| Đã hỏng từ trước khi thử | 1 |

Sau đó bản 0.6.0 hỗ trợ thêm comment dạng hội thoại và một số tính năng Excel đời mới. Chưa chạy lại cả bộ 91 file, nhưng có thử hai nhóm nhỏ hơn:

- **12 file từng bị từ chối:** 11 file đã sửa ô được, 9 file trở về như cũ sau khi chèn rồi xóa hàng.
- **23 file khác:** 21 file đạt phép thử chèn và xóa hàng, 2 file bị từ chối.

Phần đọc được kiểm riêng ở bản 0.5: trên 60 file Excel với 413.684 ô, `read` khớp openpyxl về giá trị, công thức, chữ đậm, màu chữ RGB và việc ô có màu nền.

## Chưa đo

- Windows, macOS và Microsoft Office.
- Các công cụ Office khác cho agent, và số token agent phải dùng.
