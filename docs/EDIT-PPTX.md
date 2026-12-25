# Chỉnh sửa PowerPoint — PPTX

Adapter `editing/slides.py` dùng python-pptx và XML. CLI chung kiểm tra source,
chỉnh bản tạm, kiểm tra lại và công bố file mới sau khi `verify` thành công.
`editing/doc_common.py` xác nhận XML và quan hệ part không bị treo.

```sh
.venv/bin/python -P office.py inspect --input input.pptx
.venv/bin/python -P office.py edit --input input.pptx --spec edit.json --output edited.pptx
.venv/bin/python -P office.py verify --input edited.pptx --source input.pptx --spec edit.json
.venv/bin/python -P office.py render --input edited.pptx --output edited.pdf
```

Spec dùng `schema_version: 1`, mảng `operations` không rỗng, `checks` tùy chọn.
Slide, shape, paragraph, run, row/col và series đều 1-based. Các thao tác tuần tự
nên chỉ số sau phải tính trên kết quả trước. Geometry dùng inch, font/line dùng
point; ảnh là đường dẫn CWD. Giá trị hữu hạn và đúng loại; XML text/khóa/op không
hợp lệ bị từ chối. Module API dành cho core gọi sau safety preflight, không thay
thế archive guard của CLI trên file không tin cậy.

`inspect` trả slide order/IDs/layout/notes, shape IDs/names/types/geometry,
text/paragraph/runs, table/cells, chart series và picture crop. Placeholder không
có geometry riêng có thể trả `null`.

## Đọc nội dung — 0.6.0

`office.py read --input input.pptx --range 2:5 --find "Kết quả" --styles` trả
`slides`, gồm paragraph, bảng, chart, SmartArt (chữ đọc từ `diagramData` trong
`smartart`), group, `notes`, trạng thái `hidden` và `comments` của slide (cả
comment kiểu cũ lẫn comment kiểu mới). `slide` và `shape` là chỉ số 1-based dùng
trực tiếp cho `edit`/`inspect`; shape rỗng vẫn chiếm chỉ số. Shape con trong
group hiện được đọc lồng trong `group`, không có địa chỉ edit riêng.

`--find` giữ slide có shape (gồm SmartArt), notes hoặc comments khớp và chỉ trả
shape khớp, không đánh lại số shape. `--limit` giới hạn slide, mặc định 5000;
`--styles` thêm định dạng run và geometry. Dùng
`compare --input new.pptx --against old.pptx` để so theo từng slide (tách kênh
body/notes/comments, giữ ô rỗng trong bảng, phát hiện đổi `hidden`, SmartArt và
comment; chèn slide ở giữa không làm slide sau bị báo khác) và
`render --output preview.png --pages 2-5 --dpi 110` để xuất trang PNG.

## Thao tác

| `op` | Trường ngoài `op` | Hành vi |
|---|---|---|
| `insert_slide` | `before`, `layout?` | Chèn slide theo layout hiện hữu (mặc định layout 1), clone placeholder từ layout. |
| `delete_slide` | `slide` | Xóa slide; từ chối xóa slide cuối hoặc slide còn được slide/part khác liên kết nội bộ. |
| `move_slide` / `clone_slide` | `slide`, `before` | Before là vị trí trước thao tác, `N+1` để nối cuối. Clone cấp part riêng cho slide/chart/embedded data/notes; giữ masters/layout/theme, links và hình ảnh. |
| `replace_text` | `find`, `replace`, `slide?`, `shape?`, `expected_count?` | Thay literal qua nhiều run, giữ run properties/hyperlink. Bao gồm text trong bảng/group; không thay trong notes/chart labels. |
| `replace_placeholders` | `values`, `slide?`, `shape?`, `expected_count?` | Values `{name:"..."}` thay `{{name}}`; shape yêu cầu slide. |
| `set_text` | `slide`, `shape`, `text`, `paragraph?`, `run?`, `format?` | Chỉnh ở shape/paragraph/run. Shape-level phải giữ số paragraph (tách bằng newline), giữ định dạng run đầu mỗi paragraph. |
| `format_text` | `slide`, `shape`, `format`, `paragraph?`, `run?` | Run-level nhận font; paragraph/shape-level nhận paragraph format. |
| `insert_paragraph` / `delete_paragraph` | `slide`, `shape`, `paragraph`, `text` và `format?` khi insert | Chèn trước chỉ số hoặc xóa paragraph; không xóa paragraph cuối. |
| `insert_run` / `delete_run` | `slide`, `shape`, `paragraph`, `run`, `text` và `format?` khi insert | Chèn/xóa text run. |
| `add_text` | `slide`, `x`, `y`, `width`, `height`, `text`, `format?`, `name?`, `rotation?` | Thêm editable text box. |
| `add_shape` | Như geometry trên, `type`, `format?`, `name?`, `rotation?` | Type là tên enum MSO_SHAPE, ví dụ rectangle/ellipse/rounded_rectangle. |
| `add_table` | Geometry, `rows`, `name?`, `rotation?` | Rows là mảng chữ hình chữ nhật không rỗng. |
| `add_chart` | Geometry, `type`, `data`, `name?`, `rotation?` | Type là tên XL_CHART_TYPE, ví dụ column_clustered/xy_scatter/bubble; chart kèm workbook XLSX editable. |
| `add_picture` | Geometry, `path`, `name?`, `rotation?` | Nhúng ảnh; width/height đều bắt buộc. |
| `delete_object` | `slide`, `shape` | Xóa shape/text/table/chart/picture. |
| `move_object` / `resize_object` | `slide`, `shape`, `x?`, `y?`, `width?`, `height?`, `rotation?` | Ít nhất một geometry field. |
| `clone_object` | `slide`, `shape`, `before?` | Clone trên cùng slide, cấp shape IDs riêng; clone chart và embedded workbook riêng. |
| `format_object` | `slide`, `shape`, `format` | Format nhận `fill`/`line_color` RGB hoặc null để bỏ fill/line, `line_width_pt`, `rotation`. |
| `align_objects` | `slide`, `shapes`, `alignment`, `relative_to?` | Ít nhất hai chỉ số phân biệt; left/center/right/top/middle/bottom theo selection (mặc định) hoặc slide. |
| `replace_picture` | `slide`, `shape`, `path` | Thay ảnh, giữ crop/geometry. |
| `crop_picture` | `slide`, `shape`, `left?`, `top?`, `right?`, `bottom?` | Fraction 0–1; từ chối crop hết chiều ngang/dọc. |
| `format_picture` | `slide`, `shape`, geometry fields tùy chọn | Đổi size/vị trí/xoay picture. |
| `set_cell` / `format_cell` | `slide`, `shape`, `row`, `col`, `text` khi set, `format?` (bắt buộc khi format) | Format nhận fill, vertical top/middle/bottom, font, align và margin_left/right/top/bottom. |
| `insert_row` / `delete_row` | `slide`, `shape`, `row`, `values?`, `height?` khi insert | Chèn/xóa row; values đúng số cột. |
| `insert_column` / `delete_column` | `slide`, `shape`, `col`, `values?`, `width?` khi insert | Chèn/xóa column; values đúng số hàng. |
| `merge_cells` | `slide`, `shape`, `row`, `col`, `end_row`, `end_col` | Merge rectangle, giữ cell text. |
| `split_cell` | `slide`, `shape`, `row`, `col` | Split ô merge origin. |
| `chart_data` | `slide`, `shape`, `data` | Thay series/categories/points và workbook XLSX bên trong cùng lúc. |
| `format_chart` | `slide`, `shape`, `title?`, `legend?`, `legend_position?`, `series?` | Legend top/bottom/left/right. Series array `{index,fill?,line_color?,line_width_pt?}`. |
| `set_notes` | `slide`, `text` | Đổi notes text frame, giữ notes master và các placeholder khác. |

Font format nhận `name`, `size_pt`, `bold`, `italic`, `underline`, `color` RGB.
Paragraph format nhận `align` left/center/right/justify, `level` 0–8, `font`,
`space_before_pt`, `space_after_pt`, `line_spacing` (hệ số).

## Chart data

Category charts nhận flat string/numeric `categories` và số values bằng số category;
`null` value tạo điểm trống. XY/bubble nhận points hữu hạn; bubble size không âm.
Kiểu `kind` phải khớp chart hiện hữu. Combo charts/multilevel category không được
thay data bằng adapter; cần chỉnh trong PowerPoint để bảo toàn plot/axis mapping.

```json
{"schema_version":1,"operations":[
  {"op":"clone_slide","slide":1,"before":3},
  {"op":"chart_data","slide":3,"shape":2,"data":{"kind":"category",
    "categories":["Q1","Q2"],"series":[{"name":"Doanh thu","values":[20,35]}]}}
],"checks":[{"kind":"slide_count","count":3}]}
```

XY data: `{"kind":"xy","series":[{"name":"A","points":[{"x":1,"y":2}]}]}`.
Bubble thêm `size` trong mỗi point và dùng `kind:"bubble"`.

## Kiểm tra và giới hạn

`verify` đọc lại một lần, kiểm tra XML/relationships, so sánh canonical các part
slideMasters/slideLayouts/theme/notesMasters với source. `checks` nhận:
slide_count (`count`), shape_count (`slide`,`count`), text
(`slide`,`shape`,`text`,`paragraph?`,`run?`), contains_text (`text`), cell_text
(`slide`,`shape`,`row`,`col`,`text`), chart_values (`slide`,`shape`,`series?`,`values`),
notes (`slide`,`text`), layout (`slide`,`layout`), geometry (`slide`,`shape`,`width?`,`height?`).

Không có API sửa master/theme/layout, animations/transitions, SmartArt, video,
OLE, grouping mới, connector rerouting, chart axes/plot type hay linked external
workbook. CLI safety guard từ chối cấu trúc nguy hiểm/không hỗ trợ trước khi sửa;
không cam kết roundtrip tùy ý mọi tính năng PowerPoint. Row/column edit từ chối
bảng đã merge và xóa hàng/cột cuối. Text replacement từ chối paragraph chứa field;
ảnh crop không nhận hiệu ứng phức tạp. Không có fallback ngầm: dùng PowerPoint
trên bản sao với các tính năng ngoài hợp đồng.

Clone slide giữ link tới slide khác; clone self-link được remap tới clone.
Notes và chart/embedded data có part riêng, nên sửa clone không làm đổi bản gốc.
Ảnh/theme/master/layout là shared immutable parts. Xóa object không tự dọn mọi
relationship không dùng; tính hợp lệ của relationship được kiểm tra lại, không
coi kích thước ZIP là thước đo fidelity.

Kiểm thử: `.venv/bin/python -P -m unittest discover -s tests -p 'test_slides_edit.py' -v`.
Rendering LibreOffice khác Microsoft PowerPoint; xác nhận trên
Microsoft Office chưa thực hiện.

Mọi edit snapshot các part/relationship trước và sau sửa, rồi ghép kết quả với
ZIP gốc để giữ nguyên payload của part ngoài phạm vi, kể cả orphan và content
type. Part không còn liên kết được giữ như orphan; ZIP metadata/compression
không được hứa giữ nguyên. Hồi quy: `test_package_edit.py`.

`set_cell` từ chối ô có field ở bất kỳ paragraph nào trước khi thay nội dung,
kể cả paragraph phía sau sẽ bị loại bỏ.
Part mới trùng tên orphan có sẵn được cấp tên riêng, đồng thời cập nhật
relationship để không ghi đè payload cũ.
