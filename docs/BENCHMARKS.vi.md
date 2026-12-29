# Kết quả benchmark

[English](BENCHMARKS.md)

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="benchmarks/summary-vi-dark.svg">
  <img src="benchmarks/summary-vi-light.svg" width="960" alt="Đọc 300 giá trị trên sheet bị kéo giãn: toolkit 0,10 giây và 29 MiB, openpyxl 2,46 giây và 287 MiB. Tổng sau khi chèn hàng: toolkit đúng, openpyxl sai.">
</picture>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="benchmarks/tasks-vi-dark.svg">
  <img src="benchmarks/tasks-vi-light.svg" width="960" alt="Sửa 3 ô: toolkit 3,01 giây trong một lô, openpyxl kèm tính lại 3,43 giây, toolkit 8,78 giây khi chia ba lô. Thay chữ: Word 0,13 giây so với 0,08 giây của python-docx, PowerPoint 0,20 giây so với 0,11 giây của python-pptx.">
</picture>

| | Kết quả |
|---|---|
| 🟢 **Đọc sheet bị kéo giãn** | **Nhanh gấp 25 lần, RAM ít hơn 10 lần** so với vòng lặp ô thông thường của openpyxl |
| 🟢 **Chèn một hàng** | **Tổng đúng.** openpyxl không cập nhật tham chiếu trong công thức nên tổng sai, kể cả khi đã tính lại |
| 🟢 **Sheet lớn có XML dạng tiền tố** | 1 triệu ô vẫn dưới 260 MiB, kể cả khi tính lại. Với 200.000 ô, đổi độ rộng cột **nhanh gấp 10 lần** bản 0.6.0 |
| 🟡 **Sửa ô rồi tính lại** | Nhanh hơn openpyxl kèm tính lại khoảng 12%. Phần lớn là thời gian của LibreOffice |
| 🟡 **Chia một lần sửa thành ba** | Lâu gấp khoảng ba lần, nên gộp thay đổi liên quan vào một lô |
| 🔴 **Sửa vài chữ trong Word, PowerPoint** | Chậm hơn python-docx và python-pptx: 0,13 giây so với 0,08 giây với file Word nhỏ, 0,53 giây so với 0,12 giây với file dài (bản 0.3). Toolkit còn kiểm tra file nguồn, ghi ra file mới và kiểm lại kết quả |

> [!NOTE]
> Trang này có hai phần. Phần 1 dùng dữ liệu tự tạo và script có sẵn trong repo, ai cũng chạy lại được. Phần 2 gom các lần đo trước đây trong lúc làm bộ công cụ. Phần lớn dùng file riêng nên không chia sẻ được.
>
> Mọi lần đo chạy trên cùng một máy Linux: Intel Core i5-12400, RAM 32 GB, LibreOffice 26.8.3.1. Nếu không ghi khác, thời gian là trung vị và tính cả lúc khởi động. Bên dưới có hai cách đo bộ nhớ khác nhau, không so trực tiếp với nhau được:
>
> - **Đỉnh cgroup:** bộ nhớ tính cho cả cây tiến trình.
> - **Đỉnh RSS:** bộ nhớ thường trú của tiến trình lớn nhất, gồm cả thư viện dùng chung.

## 1. Bản 0.6.2, chạy lại được

Tốc độ như bản 0.6.1. Hai bản được đo xen kẽ hai vòng trong cùng ngày, từ hai bản sao giống nhau. Ở vòng máy rảnh, mọi ca lệch không quá 3% về thời gian. Ở vòng máy bận hơn, thời gian lệch tới 21%, kể cả các ca chỉ dùng openpyxl.

### So với openpyxl, python-docx và python-pptx

Đo ngày 29/12/2026, mỗi ca năm lượt, mỗi lượt là một tiến trình mới có trần 2 GiB và không dùng swap. Bộ nhớ là đỉnh cgroup. Lúc đo, máy vẫn chạy một số việc nhẹ khác.

| Việc | Cách làm | Giây | MiB | Kết quả |
|---|---|---:|---:|---|
| Đọc 300 giá trị, vùng khai `A1:Z50000` | Bộ công cụ | 0,098 | 28,8 | |
| | openpyxl, `iter_rows()` | 2,465 | 287,1 | |
| Tạo file 40.000 ô, chưa tính lại | Bộ công cụ | 0,129 | 46,4 | |
| Sửa 3 ô trong file có 20.001 công thức | Bộ công cụ, một lô | 3,007 | 161,0 | Tổng đúng |
| | Bộ công cụ, ba lô | 8,779 | 161,5 | Tổng đúng |
| | openpyxl rồi tính lại | 3,433 | 194,1 | Tổng đúng |
| | openpyxl, chỉ lưu | 0,520 | 47,3 | File không còn giá trị đã tính |
| Chèn một hàng vào cùng file | Bộ công cụ | 2,931 | 165,1 | Tổng đúng |
| | openpyxl, chưa tính lại | 0,560 | 49,4 | Tổng sai sau khi tính lại |
| Thay chữ trong file Word nhỏ | Bộ công cụ | 0,131 | 32,2 | |
| | python-docx | 0,076 | 22,6 | |
| Thay chữ trong file PowerPoint nhỏ | Bộ công cụ | 0,199 | 41,3 | |
| | python-pptx | 0,112 | 28,7 | |

Ca đọc bằng openpyxl là vòng lặp `for row in sheet.iter_rows()` quen thuộc ở chế độ thường. Chế độ `read_only=True` của openpyxl không bị tăng bộ nhớ như vậy.

Số liệu gốc, có mức thấp nhất và cao nhất của từng ca: [2026-12-29-v0.6.2.json](benchmarks/2026-12-29-v0.6.2.json). Các lần đo trước: [2026-12-26-v0.6.1.json](benchmarks/2026-12-26-v0.6.1.json), [2026-12-25-v0.6.0.json](benchmarks/2026-12-25-v0.6.0.json).

Để tự chạy, cần Linux có phiên systemd của người dùng. Mất khoảng hai phút:

```sh
.venv/bin/python -P verification/bench_public.py --output my-results.json --runs 5
```

### Sheet lớn có XML dạng tiền tố

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="benchmarks/prefixed-vi-dark.svg">
  <img src="benchmarks/prefixed-vi-light.svg" width="960" alt="Đổi độ rộng cột trên sheet có XML dạng tiền tố: 100.000 ô mất 7,20 giây ở bản 0.6.0 và 1,34 giây ở bản 0.6.2, 200.000 ô mất 26,95 giây và 2,57 giây. Đỉnh RAM của bản 0.6.2: 39 MiB với 100.000 ô, 131 MiB với 1 triệu ô.">
</picture>

Một số phần mềm ghi worksheet dạng `<x:worksheet>` thay vì `<worksheet>`. Bộ công cụ phải bỏ tiền tố này trước khi sửa. Bản 0.6.0 làm việc đó bằng cây XML, nên sheet lớn gấp đôi thì lâu gấp bốn. Từ bản 0.6.1, bộ công cụ ghi lại XML theo luồng, nên thời gian tăng đều theo số ô.

Mỗi ca ba lượt, trần 6 GiB, dữ liệu là số trên 20 cột. Đổi độ rộng cột không gọi LibreOffice; sửa một ô thì có. Bản 0.6.2 đo ngày 29/12/2026, bản 0.6.0 đo ngày 26/12/2026.

| Việc | Số ô | XML thường | XML có tiền tố | Có tiền tố, bản 0.6.0 |
|---|---:|---:|---:|---:|
| Đổi độ rộng một cột | 100.000 | 1,10 giây / 40 MiB | 1,34 giây / 39 MiB | 7,20 giây / 99 MiB |
| | 200.000 | 2,12 giây / 46 MiB | 2,57 giây / 49 MiB | 26,95 giây / 170 MiB |
| | 500.000 | 5,10 giây / 72 MiB | 6,29 giây / 75 MiB | chưa đo |
| | 1.000.000 | 10,22 giây / 116 MiB | 12,44 giây / 131 MiB | chưa đo |
| Sửa một ô rồi tính lại | 100.000 | 3,86 giây / 137 MiB | 4,03 giây / 142 MiB | 9,98 giây / 196 MiB |
| | 200.000 | 6,36 giây / 163 MiB | 6,84 giây / 164 MiB | 31,73 giây / 276 MiB |
| | 500.000 | 14,50 giây / 225 MiB | 15,40 giây / 226 MiB | chưa đo |
| | 1.000.000 | 27,55 giây / 257 MiB | 30,19 giây / 257 MiB | chưa đo |

Số liệu gốc: [bản 0.6.2](benchmarks/2026-12-29-prefixed-v0.6.2.json), [bản 0.6.1](benchmarks/2026-12-26-prefixed-v0.6.1.json), [bản 0.6.0](benchmarks/2026-12-26-prefixed-v0.6.0.json). Để tự chạy, mất khoảng mười phút:

```sh
.venv/bin/python -P verification/bench_prefixed.py --output my-prefixed.json --cells 100000,200000,500000,1000000
```

## 2. Các lần đo trước

Trừ mục cuối, các số này thuộc những bản cũ và chưa đo lại. File đo là file riêng nên chỉ ghi quy mô.

<details open>
<summary><b>Sheet thật từng làm đứng máy (24/12/2026, bản 0.5)</b></summary>

Một file Excel chỉ có 309 ô có dữ liệu nhưng khai vùng `A1:AME1048576`. Script duyệt sheet này bằng openpyxl chiếm khoảng 18 GB RAM và làm đứng máy. Lệnh `read` của bộ công cụ trả đủ 309 ô trong 0,2 giây, đỉnh 29 MB. Từ sự cố này, `read` chỉ duyệt những ô thật sự tồn tại.

</details>

<details>
<summary><b>Sửa file Excel lớn (13/12/2026, bản 0.4)</b></summary>

File có khoảng 120.000 ô và 78.082 công thức. Số của bộ công cụ đo một lượt. Số của openpyxl đo trước đó một ngày, tối đa ba lượt mỗi ca, cộng thời gian sửa và tính lại.

| Việc | Bộ công cụ | openpyxl + tính lại |
|---|---:|---:|
| Sửa một ô | 5,910 giây | 6,813 giây |
| Sửa ba ô trong một lô | 5,888 giây | 6,836 giây |
| Sửa hai ô trong file nhỏ hơn | 2,435 giây | 2,871 giây |

- **Gộp lô:** sửa ba lần riêng mất 16,963 giây và ghi 66,31 MiB. Một lô mất 5,888 giây và ghi 22,09 MiB.
- **File lớn hơn:** file có 390.082 công thức mất 23,038 giây, đỉnh RSS 689,79 MiB.

</details>

<details>
<summary><b>Từ bản 0.3 lên 0.4 (13/12/2026)</b></summary>

Trung vị ba lượt chạy trọn lệnh, riêng Excel gồm cả tính lại.

| File | Bản 0.3 | Bản 0.4 | Đỉnh RSS bản 0.4 |
|---|---:|---:|---:|
| Excel, 78.082 công thức | 7,543 giây | 5,803 giây | 440,2 MiB |
| Excel, bảng ngân sách nhỏ | 1,361 giây | 1,360 giây | 339,2 MiB |
| Word, 1.653 đoạn và 49 bảng | 0,602 giây | 0,496 giây | 49,9 MiB |
| Word, bản tóm tắt ngắn | 0,169 giây | 0,159 giây | 29,8 MiB |
| PowerPoint, 7 slide | 0,304 giây | 0,287 giây | 46,8 MiB |
| PowerPoint, dashboard 2 slide | 0,232 giây | 0,236 giây | 41,9 MiB |

</details>

<details>
<summary><b>Word và PowerPoint so với thư viện gốc (12/12/2026, bản 0.3)</b></summary>

Trung vị ba đến năm lượt mỗi ca, tổng cộng 30 lượt.

| File | Bộ công cụ | python-docx / python-pptx | Đỉnh RSS, bộ công cụ / thư viện |
|---|---:|---:|---:|
| Word, 9 đoạn | 0,142 giây | 0,071 giây | 29,7 / 28,7 MiB |
| Word, 1.653 đoạn và 49 bảng | 0,532 giây | 0,121 giây | 50,0 / 48,8 MiB |
| PowerPoint, 2 slide | 0,191 giây | 0,107 giây | 41,9 / 38,1 MiB |
| PowerPoint, 7 slide | 0,253 giây | 0,114 giây | 46,8 / 40,4 MiB |

</details>

<details>
<summary><b>Tạo file mới</b></summary>

| File | Bản | Số lượt | Thời gian | Đỉnh RSS |
|---|---|---:|---:|---:|
| Excel, bảng ngân sách nhỏ | 0.4 | 5 | 0,047 giây | 19,0 MiB |
| Word, 2 trang | 0.4 | 3 | 0,047 giây | 19,0 MiB |
| PowerPoint, 2 slide | 0.4 | 3 | 0,135 giây | 71,4 MiB |
| Excel, 120.641 ô và 78.082 công thức, khai theo dòng lặp | 0.2 | 3 | 0,294 giây | 14,3 MiB |

Với file cuối, LibreOffice tính lại mất thêm 2,403 giây và đẩy đỉnh của cả quy trình lên 441 MiB. Khai các dòng lặp theo khối giúp JSON đầu vào giảm từ 14,5 MB xuống 48 KB.

</details>

<details>
<summary><b>Trước khi có bộ công cụ: Python so với Rust (04/12/2026)</b></summary>

Bộ công cụ phát triển từ một chương trình chuyên tạo đúng file 78.082 công thức kể trên, ban đầu viết bằng openpyxl rồi chuyển sang Rust. Các số này cho thấy lý do chọn Rust, không phải số đo của bộ công cụ. Trung vị ba lượt:

| Bước | Python + openpyxl | Rust |
|---|---:|---:|
| Dựng file | 4,303 giây | 0,209 giây |
| Đỉnh RSS khi dựng | 92,62 MiB | 5,47 MiB |
| Dựng, tính lại và kiểm tra | 6,971 giây | 2,871 giây |

Đỉnh bộ nhớ của cả quy trình đều khoảng 227 MiB (cgroup), vì phần này do LibreOffice quyết định.

</details>

<details>
<summary><b>Độ an toàn trên file thật (26/12/2026)</b></summary>

Chèn rồi xóa một hàng trên bản chép của 250 file Excel thật, để xem file có trở về như cũ không. Trong đó 155 file sinh từ cùng một mẫu, nên bộ này kém đa dạng hơn con số 250.

| Kết quả | Bản 0.6.0 | Bản 0.6.1 |
|---|---:|---:|
| Giống hệt | 160 | 162 |
| Cùng nội dung, chỉ khác cách ghi tương đương | 82 | 82 |
| Từ chối có nêu lý do | 8 | 6 |

- **Cách ghi tương đương:** ví dụ `TRUE` thành `TRUE()`, `1e-9` thành `0.000000001`, hoặc bỏ màu phụ mà Excel không dùng khi tô ô theo điều kiện.
- **Hai file nay sửa được:** một file có công thức hỏng `#REF!` từ trước, một file có vùng định dạng kéo tới hàng cuối của sheet.
- **Sáu file vẫn bị từ chối:** hai file có query, một file có link ngoài, một file từ Google Sheets có comment dạng hội thoại, hai file ghi hàm `MAXIFS` thiếu tiền tố `_xlfn.` nên LibreOffice không nhận ra.

Lần thử ngày 24/12 trên bản trước 0.6.0 dùng 91 file: 67 giống hệt, 4 tương đương, 19 bị từ chối, 1 đã hỏng từ trước. Hai bộ file khác nhau nên không so trực tiếp được.

Phần đọc được kiểm riêng ở bản 0.5: trên 60 file Excel với 413.684 ô, `read` khớp openpyxl về giá trị, công thức, chữ đậm, màu chữ RGB và việc ô có màu nền.

</details>

## Chưa đo

- Windows, macOS và Microsoft Office.
- Các công cụ Office khác cho agent, và số token agent phải dùng.
