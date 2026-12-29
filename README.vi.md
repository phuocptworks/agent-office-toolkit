![Agent Office Toolkit: chèn thêm một hàng, tổng vẫn đúng. Toolkit cập nhật công thức và ra 1.950,50; openpyxl giữ vùng cũ và ra 1.200,50.](docs/assets/hero-vi.png)

# Agent Office Toolkit

[English](README.md) · **Tiếng Việt**

Bộ công cụ dòng lệnh giúp AI agent (Claude Code, Codex...) tạo, đọc, sửa, so sánh và render file `.xlsx`, `.docx`, `.pptx`. Công cụ chạy trên máy của bạn và trả biên nhận JSON sau mỗi lệnh thành công. Bạn cũng có thể gõ lệnh trực tiếp trong terminal.

## Benchmark

<a href="docs/BENCHMARKS.vi.md">
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/benchmarks/summary-vi-dark.svg">
  <img src="docs/benchmarks/summary-vi-light.svg" width="960" alt="Đọc 300 giá trị trên sheet bị kéo giãn: toolkit 0,10 giây và 29 MiB, openpyxl 2,46 giây và 287 MiB. Tổng sau khi chèn hàng: toolkit đúng, openpyxl sai.">
</picture>
</a>

- **Nhẹ với sheet bị kéo giãn.** `read` chỉ duyệt những ô thật sự tồn tại, nên sheet khai vùng rộng hơn dữ liệu nhiều lần vẫn đọc nhanh.
- **Công thức vẫn đúng khi đổi cấu trúc.** Chèn hàng thì tham chiếu được cập nhật theo. openpyxl giữ nguyên tham chiếu cũ nên tổng bị sai.
- **Chậm hơn khi chỉ sửa vài chữ.** python-docx và python-pptx mất khoảng 0,1 giây, toolkit mất 0,1–0,2 giây vì còn kiểm tra file trước và sau khi sửa.

**[Xem toàn bộ benchmark →](docs/BENCHMARKS.vi.md)** Có file tới 390.082 công thức, phép thử trên file thật và script để tự chạy lại.

## Làm được gì

| Lệnh | Công dụng |
|---|---|
| `create` | Tạo file Excel, Word hoặc PowerPoint mới từ JSON |
| `read` | Đọc ô, đoạn văn, bảng, slide, comment và tracked changes ra JSON |
| `edit` | Sửa hàng loạt trên bản sao, kiểm tra xong mới xuất kết quả |
| `compare` | Liệt kê khác biệt nội dung giữa hai file cùng định dạng |
| `recalculate` | Tính lại công thức Excel bằng LibreOffice |
| `render` | Xuất file Office ra PDF hoặc PNG, xuất trang PDF ra PNG |
| `inspect`, `verify` | Kiểm tra cấu trúc và rủi ro của file, hoặc kiểm tra kết quả |
| `run` | Chạy script Python dùng một lần với giới hạn RAM |

## Bảo vệ file thế nào

- **File gốc không bị sửa trực tiếp.** Mọi thao tác chạy trên bản sao riêng, sau đó hash của file gốc được kiểm tra lại.
- **File đích có sẵn được giữ nguyên.** Muốn thay phải thêm `--force`, và công cụ sẽ backup bản cũ trước.
- **Sửa lỗi thì không xuất gì.** Một thao tác hoặc bước kiểm tra thất bại thì file đích vẫn như cũ.
- **Nội dung chưa hỗ trợ bị từ chối.** File có macro, chữ ký số, pivot table và những phần công cụ không giữ được sẽ không được sửa, kèm lý do.
- **RAM có giới hạn trên Linux.** Các lệnh đọc và sửa file mặc định dừng ở 4 GB. `create`, `build` và `benchmark` chưa có giới hạn.

Các bước này không thay cho sandbox bảo mật. Hãy cẩn thận với file từ người bạn không tin tưởng.

## Cài đặt

Hiện mới kiểm thử trên Linux. Mã có phần dành cho Windows nhưng chưa ai kiểm chứng, và Windows chưa có giới hạn RAM.

Cần Python 3.11+, Rust 1.88+ kèm Cargo, Node.js 20+ kèm npm. LibreOffice cần cho việc tính lại Excel và render file Office. Xuất PNG cần thêm Poppler (`pdftoppm`) hoặc `pypdfium2`.

```sh
git clone https://github.com/phuocptworks/agent-office-toolkit.git
cd agent-office-toolkit
python3 -m venv .venv
.venv/bin/python -m pip install -r editing/requirements.txt
python3 -P office.py build
python3 -P office.py doctor
```

`doctor` cho biết phần nào đã sẵn sàng và còn thiếu gì.

### Gắn vào agent

Skill đi kèm hướng dẫn agent khi nào và cách nào dùng bộ công cụ. Tạo link vào thư mục skill của agent, ví dụ với Claude Code:

```sh
mkdir -p ~/.claude/skills
ln -s "$PWD/skills/agent-office-toolkit" ~/.claude/skills/agent-office-toolkit
```

Hãy giữ dạng link, vì skill tìm bộ công cụ qua link này. Sau đó mở phiên mới.

## Dùng thử

```sh
python3 -P office.py create --format xlsx --input native/examples/budget.xlsx.json --output budget.xlsx
python3 -P office.py read --input budget.xlsx --range A1:C7
```

Để đổi một ô, lưu nội dung này thành `edits.json`:

```json
{"schema_version": 1, "operations": [
  {"op": "set_cells", "sheet": "Ngân sách", "cells": {"B4": 1500}}
]}
```

```sh
python3 -P office.py edit --input budget.xlsx --spec edits.json --output budget-v2.xlsx
python3 -P office.py compare --input budget-v2.xlsx --against budget.xlsx
```

`compare` mặc định căn hàng Excel theo nội dung: hàng chèn/xóa là một item
`row_added`/`row_removed`; ô sửa trên hàng dịch có thêm `old_cell`.
`--by-position` quay về so theo địa chỉ. Sheet mơ hồ quay về so vị trí và được
nêu trong `alignment_fallbacks`. Chưa căn cột chèn. Vị trí Word có đường dẫn
đề mục `section`; chưa giải số đề mục tự động.

Thêm `--report changes.md --lang vi` (mặc định `en`) để ghi Markdown gồm tổng
số và bảng trước/sau theo sheet hoặc đề mục, bên cạnh JSON trên stdout.
Vị trí và loại thay đổi theo ngôn ngữ đã chọn, ví dụ `Đoạn 82 (sửa)` hoặc
`D4 → D5 (sửa)`. Giá trị ô/công thức hiển thị thuần, xuống dòng thành `<br>`.
Sửa văn bản dài hiện tối đa sáu mảnh khác biệt với khoảng 40 ký tự ngữ cảnh
mỗi phía và số mảnh còn lại; thêm/xóa văn bản dài có thể rút gọn.
Bookmark/field chỉ dịch số đoạn do chèn phía trên không tạo khác biệt;
marker trong body có `section`. File báo cáo đã có cần `--force`, có backup;
báo rõ danh sách cắt bởi `--limit`. Xem
[hướng dẫn compare](docs/EDIT.md#báo-cáo-compare-cho-người-đọc).


## Giới hạn

- Chưa hỗ trợ `.xls`, `.doc`, `.ppt` đời cũ và VBA.
- LibreOffice có thể dàn trang khác Microsoft Office. File quan trọng nên mở lại bằng ứng dụng đích trước khi gửi.
- Tính năng nằm ngoài JSON cần dùng thẳng thư viện bên dưới. Xem [Rust SDK](native/README.md) và [ví dụ PptxGenJS](examples/native-pptx.cjs).

## Tài liệu

Phần tạo file viết bằng tiếng Anh, phần sửa file viết bằng tiếng Việt.

- **Tạo file:** [Excel và Word](native/README.md), [Excel nhiều dòng lặp](native/COMPACT-XLSX.md), [PowerPoint](docs/PPTX.md)
- **Đọc và sửa:** [quy tắc chung](docs/EDIT.md), [Excel](docs/EDIT-XLSX.md), [Word](docs/EDIT-DOCX.md), [PowerPoint](docs/EDIT-PPTX.md)

## Chạy test

```sh
.venv/bin/python -P -m unittest discover -s tests
```

Một số test Excel cần LibreOffice. Hai test cần file mẫu riêng và sẽ được bỏ qua nếu không có.

## Thư viện và license

Dựa trên [rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter), [docx-rs](https://github.com/bokuweb/docx-rs) (kèm trong repo, có một bản vá nhỏ), [PptxGenJS](https://github.com/gitbrent/PptxGenJS), openpyxl, python-docx, python-pptx và LibreOffice. Xem [chi tiết thư viện](THIRD_PARTY.md).

Bộ công cụ dùng [MIT License](LICENSE). Thư viện bên thứ ba giữ license riêng.
