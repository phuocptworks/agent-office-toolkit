# Chỉnh sửa XLSX

Backend `editing/excel.py` chỉnh OOXML ở part và hàng bị tác động. Phần không bị chạm giữ nguyên nội dung giải nén; ZIP được đóng gói lại nên không hứa cùng compressed bytes hoặc cùng SHA-256 toàn file.

Dữ liệu và công thức luôn đi qua `calculateAll()` của LibreOffice trong profile riêng, kể cả workbook không có công thức. Với sửa cục bộ, backend lấy cached values từ kết quả LibreOffice và chép vào OOXML gốc để giữ các đối tượng, công thức và định dạng còn lại. Với sửa cấu trúc, LibreOffice lưu toàn workbook để cập nhật các tham chiếu phụ thuộc; fidelity lúc này phụ thuộc bộ lọc XLSX của LibreOffice.

## Chạy

```sh
.venv/bin/python -P office.py edit --input input.xlsx --spec edits.json --output edited.xlsx
.venv/bin/python -P office.py inspect --input edited.xlsx
.venv/bin/python -P office.py verify --input edited.xlsx --source input.xlsx --spec edits.json
.venv/bin/python -P office.py recalculate --input input.xlsx --output calculated.xlsx
```

CLI xác minh trước khi publish. Khi gọi trực tiếp `editing.excel.edit()` hoặc `recalculate()`, caller phải gọi `verify()` trên staged output trước khi dùng kết quả. Không dùng kết quả của pha benchmark `patch` làm file bàn giao vì pha đó cố ý chưa tính lại.

`OFFICE_SOFFICE` và `OFFICE_UNO_PYTHON` cho phép chỉ định runtime. Nếu không có override, backend ưu tiên bản LibreOffice ở `~/.local/share/libreoffice/current/program/`, sau đó runtime trên PATH và `/usr/bin/python3` có UNO. Thiếu runtime, lỗi engine, công thức trả lỗi hoặc thiếu cache đều gây lỗi; backend không chuyển sang thư viện tính công thức khác.

Profile và request UNO nằm dưới thư mục staged output rồi được xóa. Không dùng profile cá nhân. Engine tải bằng constants `MacroExecMode.NEVER_EXECUTE` và `UpdateDocMode.NO_UPDATE`; timeout và cleanup toàn cây tiến trình do CLI quản lý. Cần chạy qua CLI cho công việc có deadline; direct API không có timeout tổng.

## Layout, so sánh và thuộc tính sheet — 0.6.0

`read --layout` bổ sung độ rộng/ẩn/outline cột, chiều cao/ẩn/outline hàng, freeze,
view, tab color, thiết lập in, validation (kể cả x14), conditional format,
hyperlink, legacy comment và defined names. Tên toàn workbook ở `defined_names`
cấp gốc; tên cục bộ ở `sheets[].layout.defined_names`, vùng in ở `layout.print`.
Hàng liên tiếp cùng thuộc tính được
gộp thành khoảng; layout áp dụng toàn sheet được chọn, không bị cắt theo bộ lọc ô.
Đây là metadata cấu trúc, không phải bản dựng bố cục Excel và không bao phủ mọi
extension (ví dụ conditional format x14 hoặc threaded comment).

```sh
python3 -P office.py read --input input.xlsx --sheet "Sheet1" --layout
python3 -P office.py compare --input new.xlsx --against old.xlsx --styles --limit 100
```

`compare` so từng sheet một để không giữ cả hai workbook trong RAM; báo ô
thêm/xóa/sửa (gồm ô theo shared formula khi mất công thức hoặc đổi công thức
gốc), sheet thêm/xóa, đổi trạng thái/merge, comment, hyperlink và defined names;
đổi tên sheet được báo xóa + thêm. Ô giữ cùng công thức (kể cả shared formula)
nhưng cache đổi trả `recalculated`. `--styles` bổ sung các thuộc tính style
reader hỗ trợ cùng ô trống có đổi định dạng (có giới hạn RAM trên sheet bị phồng;
`read --styles` vẫn bỏ qua ô trống); không so toàn bộ layout.

Operation `sheet_properties` nhận `sheet` và ít nhất một trường: `tab_color`
(RGB sáu ký tự, `null` để bỏ), `state` (`visible`, `hidden`, `veryHidden`),
`gridlines` (boolean), `zoom` (số nguyên 10–400). Giữ freeze và `sheetPr` cũ,
tạo `<sheetView>` khi `<sheetViews/>` rỗng; không cho ẩn sheet hiện cuối, gỡ
`tabSelected` trên sheet bị ẩn và chuyển `activeTab`/`firstSheet` sang sheet
hiện (tạo `<bookViews>` nếu thiếu khi ẩn sheet đầu). Thao tác chỉ metadata không
yêu cầu tính lại; batch có sửa dữ liệu/công thức vẫn tính lại trước công bố.

```json
{"schema_version":1,"operations":[{"op":"sheet_properties","sheet":"Sheet1","tab_color":"FF0000","gridlines":false,"zoom":125}]}
```

## Đọc ô bằng `read`

```sh
python3 -P office.py read --input input.xlsx --sheet "S3Setting" --styles
python3 -P office.py read --input input.xlsx --find "AovTsDuration"
```

`editing/excel_read.py` đọc XML dạng streaming và chỉ trả ô có giá trị hoặc công
thức, nên RAM không phụ thuộc vùng khai báo. Mỗi sheet có `declared_range` (vùng
file tự khai), `used_range` (vùng thật sự có dữ liệu), `merged`, `state` và `cells`.

| Tùy chọn | Tác dụng |
|---|---|
| `--sheet` | Chỉ đọc sheet này; lặp lại để chọn nhiều sheet |
| `--range` | Chỉ trả ô trong vùng, ví dụ `A1:H40` |
| `--find` | Chỉ trả ô có giá trị hoặc công thức chứa chữ này, không phân biệt hoa thường |
| `--styles` | Thêm `color`, `bold`, `italic`, `strike`, `underline`, `fill`, `number_format`, và `runs` cho rich text |
| `--limit` | Số ô tối đa, mặc định 5000; xem `truncated` và `matched_cells` |

Ngày trả về số serial của Excel kèm `number_format`. Màu theme trả `theme:N`, chưa
đổi sang RGB. Ô con của shared formula trả `shared_formula_from`. Giá trị công thức
là cache trong file, `read` không tính lại. `read` vẫn đọc workbook có macro hoặc
link ngoài và liệt kê chúng trong `risks`; không chạy macro.

## Schema

Tọa độ ô/vùng, sheet index và object index bắt đầu từ 1. Style index giữ quy ước OOXML bắt đầu từ 0. Chuỗi có dấu `=` luôn là literal; chỉ `formula` hoặc operation công thức tạo formula. Không dùng `data_only` để ghi đè toàn workbook.

```json
{
  "schema_version": 1,
  "operations": [
    {"op": "set_cells", "sheet": "Sheet1", "cells": {
      "A1": "=văn bản",
      "B2": 6000,
      "C2": {"formula": "=B2*2"},
      "D2": {"date": "2028-01-01"}
    }}
  ],
  "checks": [{"sheet": "Sheet1", "cell": "C2", "value": 12000}]
}
```

| Nhóm | Operation | Thuộc tính ngoài `op`, `sheet` |
|---|---|---|
| Ô | `set_cells` | `cells`: map địa chỉ → null/bool/số/chuỗi hoặc `{value, style?}`, `{formula, style?}`, `{date, style?}` |
| Vùng | `set_range`, `import_data` | `start`, `values`: ma trận, có thể khác độ dài hàng |
| Xóa | `clear_range` | `range`, `styles?` (mặc định false) |
| Sao chép | `copy_range` | `range`, `destination`, `target_sheet?`, `styles?` (mặc định true) |
| Công thức | `set_formula`, `fill_formula` | `range`, `formula`, `origin?` (mặc định ô đầu vùng) |
| Tìm/thay | `find_replace` | `find`, `replace`, `range?`, `match_case?` (true), `whole_cell?` (false), `formulas?` (false) |
| Style | `style` | `range`, `style`: index hoặc object mô tả bên dưới |
| Cột | `column_width` | `columns`: `A` hoặc `A:D`, `width?`, `hidden?` |
| Hàng | `row_height` | `start`, `end`, `height?` (point), `hidden?` |
| Merge | `merge`, `unmerge` | `range`; merge chồng vùng khác bị từ chối |
| Filter | `auto_filter` | `range`; đặt vùng, chưa áp dụng filter criteria |
| Freeze | `freeze_panes` | `cell`: ô đầu vùng cuộn; `A1` bỏ freeze |
| Validation | `validation` | `range`, `type?`, `operator?`, `formula1`, `formula2?`, `allow_blank?`, `error?`, `prompt?`, `delete?` |
| Conditional | `conditional_format` | `range`, `formula`, `style`, `priority?`, `stop_if_true?`; expression rule |
| In | `print_settings` | `area?`, `orientation?`, `paper_size?`, `fit_width?`, `fit_height?`, `margins?`, `repeat_rows?`, `repeat_columns?` |
| Names | `defined_name` | `name`, `formula?`, `sheet?` (local scope), `delete?` |
| Link | `hyperlink` | `cell`, `target?`, `tooltip?`, `delete?`; HTTP/HTTPS/mailto hoặc `#Sheet!A1` |
| Comment | `comment`, `remove_comment` | `cell`, `text`, `author?`; remove chỉ cần `cell` |
| Table | `table` | `range`, `name`, `headers?`, `style?`; ghi header thành text và tính lại, từ chối header có công thức hoặc sheet có shared formulas |
| Table đang có | `update_table`, `remove_table` | `name`; update thêm `range?`, `style?` |
| Chart | `chart` | `cell`, `type?` (`bar`, `column`, `line`, `pie`), `title?`, `series`, `legend?`, `width?`, `height?` (pixel) |
| Chart đang có | `update_chart`, `remove_chart` | `index`; update thêm `title?`, `series?`, `legend?` |
| Ảnh | `image` | `cell`, `path`, `width?`, `height?`; PNG/JPEG tối đa 32 MiB, Pillow xác minh nội dung |
| Ảnh đang có | `replace_image`, `remove_image` | `index`; replace thêm `path`, giữ anchor và kích thước |

Style object có các khóa `base?`, `font?`, `fill?` (RGB/ARGB), `number_format?`, `alignment?`, `border?`. `font` nhận `name`, `size`, `bold`, `italic`, `underline`, `color`; `alignment` nhận `horizontal`, `vertical`, `wrapText`, `textRotation`, `indent`, `shrinkToFit`; `border` nhận `left`, `right`, `top`, `bottom`, mỗi cạnh là style string hoặc `{style, color}`. Style object trong `style` operation gộp trên style hiện có của từng ô, giữ các thành phần không yêu cầu; style index thay toàn bộ style. Style object trong `set_cells` phải có cả `value` hoặc `formula`, tránh xóa dữ liệu do object chỉ có style.

`date` nhận ISO 8601 không có timezone, quy đổi đúng hệ ngày 1900 hoặc 1904 và gán number format ngày. `fill_formula` dịch relative references, giữ absolute `$`, tên sheet đặt trong dấu nháy và string literals. `copy_range` đọc snapshot nguồn trước khi ghi nên vùng chồng lấn có kết quả xác định, dịch công thức và sao chép style; giới hạn một triệu ô mỗi operation.

Mỗi chart series là `{name?, values, categories?}`, với tham chiếu dạng `'Sheet1'!$B$2:$B$10`. `update_chart` giữ nguyên số series và chỉ đổi tên/tham chiếu/title/legend; không đổi loại chart. Các chart XY/bubble không dùng `val`/`cat` bị từ chối khi đổi series. Chart mới và series đổi tham chiếu không có chart cache cũ; Excel/LibreOffice dựng chart từ vùng tham chiếu khi mở. Rendering bằng Microsoft Excel chưa được xác minh.

`update_table` chỉ đổi style hoặc hàng cuối vùng, giữ header, vị trí bắt đầu và số cột để không làm hỏng structured references. `remove_table` từ chối khi sheet hoặc defined name còn structured reference tới table; không xóa dữ liệu ô. `remove_chart`/`remove_image` bỏ anchor và relationship không còn dùng, giữ các binary/XML part mồ côi để tránh xóa nhầm part dùng chung. Chưa có compaction loại bỏ orphan parts. Comment hỗ trợ legacy note; `comment`/`remove_comment` tại ô có hội thoại bị từ chối. Các thao tác cục bộ khác giữ các part hội thoại, persons, note và VML từ nguồn. Xóa note giữ VML shape cũ nhưng bỏ nội dung note, không đụng các shape khác.

## Sửa cấu trúc qua UNO

| Operation | Thuộc tính ngoài `op`, `sheet` | Hành vi |
|---|---|---|
| `insert_rows`, `delete_rows` | `index`, `count?` (1) | Chèn/xóa hàng và cập nhật tham chiếu phụ thuộc |
| `insert_columns`, `delete_columns` | `index`, `count?` (1) | Chèn/xóa cột và cập nhật tham chiếu phụ thuộc |
| `move_rows`, `move_columns` | `start`, `count`, `destination` | Chuyển nội dung bằng UNO `moveRange`, đích phải trống, không chồng lấn |
| `add_sheet` | `name`, `index?` | Thêm sheet trống; index mặc định cuối workbook |
| `copy_sheet` | `name`, `index?` | Copy sheet, index mặc định cuối workbook |
| `rename_sheet` | `name` | Đổi tên và cập nhật tham chiếu |
| `reorder_sheet` | `index` | Đổi thứ tự sheet |
| `delete_sheet` | Không thêm khóa | Không được xóa sheet cuối; lỗi tham chiếu sau xóa bị verify chặn |

Các structural operation liên tiếp gộp trong một lần mở UNO và một `calculateAll()`. `move_rows`/`move_columns` là chuyển vùng tới các hàng/cột trống, không phải thao tác kéo làm các hàng/cột trung gian dồn lên/xuống. Backend không dùng `openpyxl` để sửa cấu trúc.

## Xác minh và biên an toàn

Checks nhận `{sheet, cell, value?, formula?, style?, tolerance?}` hoặc `{sheet, sheet_exists: bool}`. Verify scan mọi formula cell, từ chối lỗi mới/đổi mã lỗi hoặc thiếu/empty numeric cache, rồi kiểm tra các giá trị yêu cầu. Ô lỗi đã có trong nguồn chỉ được giữ ở đúng địa chỉ sau ánh xạ và cùng mã lỗi; JSON trả `preexisting_error_cells`. Khi verify không có nguồn đối chiếu, mọi ô lỗi vẫn bị từ chối. Kiểm tra số dùng sai số `tolerance` nếu cung cấp; mặc định bằng chính xác. Việc một cache có giá trị không chứng minh cache mới; chỉ data/formula batch và `recalculate` có receipt `calculate_all: true` mới xác nhận đã chạy engine trong phiên này.

Backend từ chối VBA, macro sheets, ActiveX, embedded objects, external workbook links, connections và digital signatures. Formula có các hàm lấy dữ liệu ngoài như WEBSERVICE/DDE/RTD/CALL cũng bị chặn trước UNO. Core giữ các active protection locks; inactive metadata không bị xóa. Không thay/xóa password hoặc protection để thực hiện yêu cầu.

Worksheet có prefix thuộc namespace chính được chuẩn hóa về namespace mặc định trên bản tạm; prefix mở rộng như `xm:f` không bị nhận nhầm, và tính lại chỉ ghép cache vào XML nguồn để giữ phần mở rộng. Fragment kế thừa namespace khai báo ở root worksheet, kể cả alias của namespace Microsoft. Khi đổi cấu trúc, `editing/excel_x14.py` khôi phục x14 conditional format, validation và sparkline từ nguồn, ánh xạ `xm:sqref`/`xm:f`, giữ liên kết với CF fallback và ánh xạ lại `dxfId`. Loại x14 khác, cấu trúc sai, namespace con chưa hỗ trợ hoặc công thức không ánh xạ chắc chắn vẫn bị từ chối trước UNO. Trên sheet có shared formulas, chỉ dùng `set_cells` ngoài phạm vi nhóm đã xác định. Từ chối sửa trong nhóm, thiếu master, array và data-table formulas. Không hứa fidelity của mọi extension Microsoft; workbook có tính năng chưa xác minh cần thử trên bản sao và mở kiểm tra bằng ứng dụng đích.

## Bảo trì và kiểm thử

```sh
.venv/bin/python -P -m unittest discover -s tests -p 'test_excel_edit.py' -v
.venv/bin/python -P -m unittest discover -s tests -p 'test_excel_read.py' -v
```

Tests dùng workbook do `office.py create` tạo, đọc lại độc lập bằng openpyxl. Bao gồm literal formula injection, cached totals, OOXML untouched parts, styles/layout/table/chart/image/comment, copy/fill, date, UNO dependency updates, batch grouping, move destination, runtime unavailable, lỗi công thức, missing numeric cache, macro/signature/connection/shared formula và row tự đóng có inherited namespace.

`verification/excel_edit_bench.py` chỉ dùng cho đo trên thư mục riêng thuộc người chạy, không clobber file cũ và không cho output alias source/spec. Pha `patch` không tính lại và không phải deliverable; `recalculate`, `edit`, `cli` có tính lại/xác minh. Chạy bằng `verification/measure.py` để có cgroup 2 GiB, swap 0, RSS, cgroup peak và OOM.

## Ghi chú thêm

Tám ca test UNO cần kết nối socket cục bộ tới LibreOffice; sandbox chặn kết nối
này sẽ làm chúng lỗi `NoConnectException`.

`merge` từ chối nếu ô ngoài góc trên trái trong vùng có giá trị, công thức hoặc
comment, để tránh che nội dung mà ứng dụng Excel có thể xóa khi mở/lưu.
`unmerge` phải bao trọn mỗi vùng merge mà nó chạm tới; giao một phần bị từ chối.
Dịch công thức trong fill/copy phân biệt token địa chỉ với tên và structured
reference; hỗ trợ tham chiếu nguyên hàng/cột và từ chối địa chỉ dịch vượt biên.

## Kiểm cấu trúc Excel

Validation và kích thước/hidden/outline được giữ từ nguồn theo cùng ánh xạ
hàng/cột, áp dụng tuần tự trong batch và qua copy/rename sheet. Hàng/cột mới
chèn giữ kích thước engine cho; nguồn move trở về mặc định. Move giao một phần vùng nguồn
validation, dùng công thức validation tương đối hoặc move hàng/cột vừa tạo
trong cùng batch bị từ chối. Hàng/cột trống ở cuối do xóa sinh ra được đưa về
mặc định và bỏ khỏi XML; hàng có dữ liệu vẫn được giữ.

Đổi tên sheet cập nhật cả tham chiếu lỗi đã có như `Data!#REF!` thành
`'NewData'!#REF!`; xóa sheet đưa tham chiếu đó về `#REF!`. Bộ ánh xạ giữ
tên sheet có khoảng trắng, dấu nháy đơn hoặc dấu `!`, giữ dấu `=` đầu công
thức và không thay chuỗi literal hay tham chiếu tới sheet khác. Đây là ánh
xạ metadata, không xác nhận kết quả tính lại của Excel/LibreOffice.
Hồi quy chuỗi và payload x14 tổng hợp, không cần native/UNO:

```sh
.venv/bin/python -P -m unittest discover -s tests -p test_excel_structure_metadata.py -k ValidationErrorFormulaTests -v
```

Hyperlink (kể cả ô trống/vùng nhiều ô) và relationship được khôi phục theo vị trí
đã ánh xạ, kể cả copy/rename/delete sheet. Chỉ `ref` dịch chuyển; `Target`,
`TargetMode`, `location`, `display`, `tooltip` giữ nguyên. Ref nguyên cột hoặc
không hợp lệ bị từ chối. Tác giả legacy comment được khôi phục theo ô đã ánh xạ
khi text sau khi bỏ khoảng trắng trùng nguồn; thiếu note hoặc nội dung khác nguồn thì từ chối kết quả.

Tên series chart dạng chữ được khôi phục thành `c:tx/c:v` khi loại series và
tham chiếu dữ liệu đã ánh xạ nhận diện duy nhất chart/series. Không nhận diện
chắc chắn thì từ chối kết quả. Tên `Excel_BuiltIn_` mới sinh sau UNO bị bỏ;
tên đã có trong nguồn vẫn được giữ.

`print_settings` ghi địa chỉ tuyệt đối và chuẩn hóa tên vùng in cũ trước UNO;
conditional format dùng `bgColor` trong dxf. Chốt kiểm hệ ngày 1900/1904 vẫn
áp dụng trước khi nhận kết quả hoặc ghép cache.

Hàng/cột mới chèn luôn hiện, kể cả khi chèn cạnh hàng/cột ẩn. Chèn hoặc xóa
ngay trong vùng freeze giữ nguyên số hàng/cột cố định, nên bộ kiểm còn báo
`freeze` ở các ca index 1 và `columns` do độ rộng mặc định; đọc lại hai loại này
thủ công trước khi coi là lỗi.

Chạy từ thư mục toolkit: `.venv/bin/python -P -m unittest discover -s tests
-p test_excel_structure_metadata.py` kiểm hậu xử lý bằng engine giả, không cần
UNO. Ngoài sandbox, chạy `.venv/bin/python -P tests/check_excel_structure.py`
với dữ liệu tự tạo, hoặc thêm `--files DANH_SACH` (file UTF-8, mỗi dòng một
đường dẫn XLSX) để chèn rồi xóa hàng 2 trên bản sao tạm. Bộ kiểm đọc chart
reference và tên series chữ từ XML, so validation theo tập ô và chỉ in số
đếm/loại lỗi. Ô chuỗi rỗng tương đương ô trống; đích hyperlink không dịch;
tên series trong công thức chuỗi có dấu ngoặc kép tương đương `c:v`. Khi xóa
chính hàng tiêu đề lặp, chấp nhận không còn tiêu đề hoặc `$1:$1`.

Chạy toàn bộ test Excel ngoài sandbox:

```sh
.venv/bin/python -P -m unittest discover -s tests -p 'test_excel*.py' -v
```

### RAM và biên sheet

Guard namespace và công thức quét streaming, nên sheet 200.000 hàng × 10 ô chỉ
tốn khoảng 165 MiB (dựng DOM tốn 1,3 GiB). Việc đổi prefix của namespace
chính cũng ghi lại XML theo luồng, không dựng DOM, nên thời gian tăng tuyến tính
(1.000.000 ô khoảng 7 giây, RAM đỉnh khoảng 80 MiB). Kích thước hàng/cột dời ra ngoài
biên sheet được cắt. Vùng có điểm cuối đúng hàng 1048576 hoặc cột XFD giữ
điểm cuối đó khi chèn; vùng phủ trọn trục giữ nguyên khi chèn/xóa. Ô đơn,
đầu vùng hoặc điểm cuối vốn chưa chạm biên mà bị đẩy vượt giới hạn vẫn bị
từ chối. Batch có chèn được kiểm tra vị trí hàng/cột trong vùng có nguy cơ
tràn trước engine; không dựng DOM hay bảng ánh xạ từng ô. Chèn làm mất nội
dung ở cuối sheet bị từ chối, kể cả trong batch có copy/rename sheet.
Sheet không có `#REF!` bỏ qua bước duyệt ô để chụp cache tham chiếu lỗi;
hậu kiểm cũng bỏ quét ô khi cả nguồn và đầu ra không có mã lỗi này.


## Hội thoại và lỗi nguồn

`editing/excel_threaded.py` giữ chuỗi `parentId`, persons, content type và
relationship khi đổi cấu trúc. Note đi kèm giữ tác giả `tc={id}` khớp gốc hội
thoại; VML note được ánh xạ cả Row/Column và Anchor. Copy sheet tạo ID hội thoại
mới và cập nhật `parentId` cùng tác giả note; persons được dùng chung, giữ byte
nguồn. Xóa ô hoặc sheet bỏ chuỗi thuộc phạm vi đó.

Bundle có relationship phụ (ví dụ `workbookmetadata`), VML header/footer hoặc
shape ngoài note chưa được hỗ trợ khi đổi cấu trúc. Chuỗi có parent mồ côi,
chu kỳ, person thiếu, nhiều gốc tại một ô, tác giả `tc=` sai hoặc ID trùng bị
từ chối. Sửa cục bộ giữ nguyên dependency, không yêu cầu bộ khôi phục cấu trúc.
Việc chủ động sửa legacy note khác vẫn sửa part note/VML theo operation đó.
File xuất từ Google Sheets có comment hội thoại và relationship comment
`workbookmetadata` riêng bị từ chối mọi thay đổi hàng, cột và sheet.
Dữ liệu nhị phân của Google chứa text theo ID riêng, chưa có định dạng công
khai để ánh xạ an toàn. Sửa ô vẫn được phép và giữ nguyên bundle nguồn.
File chỉ có legacy note vẫn được đổi cấu trúc và kiểm tra giữ nội dung note.

Lỗi nguồn được chụp bằng `error_metadata()` trong `editing/excel.py`, ánh xạ
qua insert/delete/move/copy/rename/delete sheet và so lại ở kết quả engine,
ghép cache, rồi verify. Cached error giữ `t="e"`; chuỗi giống mã lỗi vẫn giữ
kiểu chuỗi. Hàm Excel có cache số đúng nhưng LibreOffice trả `#NAME?` vẫn bị
chặn. Không có ngoại lệ mới cho query, external link hoặc macro.

Trên bản tạm đưa vào UNO, toán hạng `#REF!` được thêm tên sheet hiện có để
tránh engine đọc thành tên `#ref!`; chuỗi `"#REF!"`, tên sheet có quote và
phần trong ngoặc vuông không đổi. Bộ quét này không phụ thuộc tokenizer công
thức, nên đọc được cả `A1:#REF!`, `#REF!:#REF!`, tab, mã lỗi mới và `<f>` chứa
CDATA. Áp dụng cho
công thức ô (kể cả shared master/array) và defined names, kể cả công thức
người dùng vừa đặt. Nhánh ghép cache giữ text công thức và tên của nguồn.
Chỉ phần tử `f` thuộc namespace worksheet chính được chuẩn bị; công thức
`xm:f` trong x14 giữ nguyên, kể cả khi khai báo `xmlns:xm` nằm ở phần tử cha
lồng bên trong. X14 được khôi phục từ nguồn sau khi đổi cấu trúc.
Nhánh đổi cấu trúc khôi phục tên chứa `#REF!` cùng scope và thuộc tính nguồn,
cập nhật qualifier khi đổi tên sheet; tên trộn tham chiếu sống với `#REF!`
bị từ chối, tên chứa `#REF!` mà không phân tích được cũng bị từ chối. Công
thức/tên do engine xuất có `#ref!` ngoài chuỗi bị từ chối. Khi đổi cấu trúc,
engine có thể ghi gọn vùng như `A1:#REF!` thành `#REF!`.

LibreOffice còn tính khác Excel khi `#REF!` là đối số trực tiếp của `ROWS`,
`COLUMNS`, `TRANSPOSE`, `ISNUMBER`, `COUNT`, `COUNTA`. Chỉ nhận kết quả khi
giá trị và kiểu bằng cache nguồn của cùng ô sau ánh xạ; thiếu cache nguồn,
công thức mới/đã đổi hoặc kết quả khác đều bị từ chối với địa chỉ ô. Kiểm
tra này áp dụng cả tính lại và đổi cấu trúc, so kết quả toàn công thức nên
`COUNTA(#REF!)-COUNTIF(#REF!,"x")` vẫn được nhận nếu cache lỗi khớp nguồn.
Công thức chứa `#REF!` mà tokenizer không phân tích được cũng được đối chiếu
cache theo cùng quy tắc, không bị từ chối chỉ vì cú pháp. Cache chuỗi rỗng
(`t="str"` với `<v/>`) được tính là có cache.
Dạng sheet đã xóa còn địa chỉ như `#REF!A1`, `#REF!A:B` hoặc `#REF!$1:$5` bị
từ chối khi đổi cấu trúc;
khi chỉ ghép cache, bản tạm được tính như `#REF!`, text nguồn giữ nguyên.

Các test mới không cần UNO: `test_excel_threaded.py`,
`test_excel_existing_errors.py`, `test_excel_ref.py`, `test_excel_x14.py`. Test mẫu thật chỉ đọc
`threaded[0-7].xlsx` và `x14[0-3].xlsx` trong thư mục `OFFICE_TEST_SAMPLES`
(repo không kèm các file này), không ghi vào nguồn và
ẩn dữ liệu trong thông báo thất bại. Nếu thiếu mẫu, test mẫu thật báo skip;
fixture tổng hợp vẫn chạy. Các test engine giả không chứng minh fidelity của
LibreOffice hoặc Microsoft Excel.

### Căn hàng khi so sánh

`compare` mặc định ghép hàng bằng nội dung rồi mới so các ô trong hàng. Chèn/xóa
nguyên hàng trả một `row_added`/`row_removed`, với `sheet`, `row` và `new`/`old`
là ánh xạ địa chỉ ô sang nội dung reader trả. Ô sửa trên hàng đã dịch giữ `cell`
là địa chỉ mới và có thêm `old_cell`; ô không dịch giữ cấu trúc receipt cũ.
`--by-position` tắt căn hàng và so theo địa chỉ như trước.

Công thức chỉ đổi tham chiếu do chèn/xóa hàng (kể cả tham chiếu tuyệt đối, vùng
và liên sheet) được chuẩn hóa bằng helper tham chiếu cấu trúc hiện có; sửa công
thức thật vẫn báo khác. Cache đổi vẫn là `recalculated`. Comment, hyperlink và
vùng gộp được ánh xạ theo cùng phép dịch hàng, nên chỉ dịch vị trí không tạo
khác biệt. `--styles` vẫn nhận ra sửa định dạng trên hàng dịch.

Thuật toán dùng các ô có nội dung duy nhất làm mốc và dãy mốc tăng, không dựng
ma trận toàn sheet: O(C + R log R), bộ nhớ O(C + R), với C là kích thước nội dung
ô và R là số hàng lưu trong sheet. Vùng ghép mơ hồ chỉ xét tối đa 64 hàng;
thiếu mốc (dưới 20% số hàng của bên nhỏ hơn), hàng lặp/trống không phân biệt
được, hoặc hơn 64 phép đổi cấu trúc thì cả sheet quay về so theo vị trí.
Receipt thêm `alignment_fallbacks: [{"sheet": "…", "reason": "…"}]`, báo cáo cũng
nêu sheet đó. Không có fallback thì trường này vắng mặt.

Giới hạn: chèn/xóa cột và phát hiện di chuyển hàng tùy ý chưa được căn chỉnh.
Hàng hoàn toàn trống không được reader trả riêng; phép chèn hàng trống được suy
ra từ độ dịch của các hàng có nội dung, nhưng không tạo item hàng trống riêng.
Cú pháp công thức ngoài helper tham chiếu cấu trúc không được chuẩn hóa; giữ
so sánh nguyên văn để tránh bỏ sót sửa thật. Defined names vẫn so nguyên văn.
Các sheet được đọc lần lượt; công thức có tham chiếu liên sheet được giữ tới
khi biết phép dịch của các sheet liên quan.

Báo cáo Markdown dùng vị trí và loại thay đổi theo ngôn ngữ đã chọn, ví dụ
`D4 → D5 (sửa)` hoặc `Hàng 5 (thêm hàng)`. Giá trị ô là văn bản thuần,
công thức là mã công thức, style là `key: value`; xuống dòng thật thành `<br>`.
Sửa ô dài hiện tối đa 6 mảnh khác biệt với khoảng 40 ký tự ngữ cảnh mỗi phía,
`…` đánh dấu phần bỏ và có số mảnh còn lại. Ví dụ: `… trạng thái Mở …` thành
`… trạng thái Đóng …`; sửa ở sâu trong ô vẫn thấy được. JSON không rút gọn.
