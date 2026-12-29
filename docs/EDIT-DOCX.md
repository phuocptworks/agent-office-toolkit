# Chỉnh sửa Word — DOCX

Adapter `editing/word.py` cùng helper `editing/word_links.py` dùng python-docx và XML để chỉnh sửa bản tạm. CLI chung
kiểm tra archive trước/sau, gọi `verify`, rồi mới công bố file mới; không dùng
nguồn làm đầu ra. `editing/doc_common.py` kiểm tra XML, mọi relationship nội bộ,
reference `r:id`/`r:embed`/`r:link`, schema và các giá trị.

```sh
.venv/bin/python -P office.py inspect --input input.docx
.venv/bin/python -P office.py edit --input input.docx --spec edit.json --output edited.docx
.venv/bin/python -P office.py verify --input edited.docx --source input.docx --spec edit.json
.venv/bin/python -P office.py render --input edited.docx --output edited.pdf
```

Spec có `schema_version: 1`, `operations` không rỗng, `checks` tùy chọn. Thao tác
chạy tuần tự trên cùng document. Chỉ số 1-based; kích thước/margin/position dùng
inch, font/spacing dùng point, numbering indent dùng twip. Đường dẫn ảnh tương
đối với CWD. Không cho khóa/op lạ, chỉ số ngoài phạm vi, NaN/Infinity hay XML text
không hợp lệ. API module dành cho core gọi sau safety preflight; không thay thế
archive guard của CLI khi nhận file không tin cậy.

## Đọc nội dung — 0.6.0

`office.py read --input input.docx --range 2:8 --styles --limit 100` trả `blocks`.
`block`, `paragraph`, `table` dùng cùng chỉ số 1-based với `edit`/`inspect`, kể cả
khi block rỗng bị lược khỏi kết quả. Content control được đọc với
`content_control: true` và `after_block` (chỉ số block liền trước, `0` nếu đứng
trước block 1); không có chỉ số edit riêng nhưng `--range` vẫn giữ các content
control nằm trong khoảng.

Văn bản hiện hành gồm phần chèn/`moveTo`, bỏ phần xóa/`moveFrom`; `changes` giữ
nội dung chèn/xóa và tác giả/ngày nếu có. Kết quả còn có comment với `on` là chữ
được gắn (bỏ bản `mc:Fallback` lặp và đọc cả `<w:delText>`), header/footer,
footnote/endnote (đọc cả text box và giữ `changes`/`drawings` nếu có), text box
(bỏ bản `mc:Fallback` và phần tử nằm trong `<w:del>`/`<w:moveFrom>`), hyperlink
trong runs khi bật `--styles`. Định dạng chỉ phản ánh thuộc tính đặt trực tiếp;
không tính đầy đủ style kế thừa.

Bảng trả ô vật lý theo XML; `columns` biểu diễn `gridSpan`, `merged_above` đánh
dấu ô tiếp tục `vMerge`, và giữ `text_boxes`/`drawings` nằm trong ô. Bảng lồng
đóng góp chữ một lần, không tự mở rộng ô merge như python-docx. `--find` tìm cả
trong chữ ô, text box của ô và tracked deletions (`changes`), giữ hàng khớp với
`row_numbers` lưu số hàng gốc và `total_rows` lưu tổng hàng. Dùng
`compare --input new.docx --against old.docx` để so nội dung theo từng kênh
(body, header/footer, footnote/endnote, comment, ô bảng kèm ô rỗng/merge,
changes, drawings và URL hyperlink); `render --output preview.png --pages 2-5 --dpi 110`
để xem trang.

## Địa chỉ và định dạng

`target: {paragraph: 1}` chọn paragraph trực tiếp trong body; paragraph nằm trong
bảng không tính vào chỉ số này. Chọn ô bảng bằng
`{table: 1, row: 2, col: 1, paragraph: 1}`. Header/footer dùng
`{scope: "header", section: 1, paragraph: 1}`; `scope` còn nhận `footer`,
`first_page_header`, `first_page_footer`, `even_page_header`, `even_page_footer`.
`inspect` trả body paragraphs, runs, thứ tự blocks, tables/cells, images và số section.

`block`/`before` là thứ tự chung của paragraph và table trực tiếp trong body.
`before: N+1` nối cuối. `move_block` dùng vị trí trước thao tác, nên chuyển phần tử
thứ 2 tới `N+1` nghĩa là chuyển xuống cuối. `image` là thứ tự drawing inline/anchor
trong body, bao gồm ảnh trong bảng; không bao gồm header/footer.

Font nhận `name`, `size_pt`, `bold`, `italic`, `underline`, `color` RGB sáu ký tự.
Paragraph format nhận `style` (style hiện hữu), `heading` 1–9, `align`
(left/center/right/justify), `font`, `space_before_pt`, `space_after_pt`,
`line_spacing` (hệ số), `keep_with_next`, `page_break_before`,
`numbering: {num_id, level?}`. `level` 0–8; `num_id` phải tồn tại.

## Thao tác

| `op` | Trường ngoài `op` | Hành vi |
|---|---|---|
| `replace_text` | `find`, `replace`, `target?`, `expected_count?` | Thay literal qua nhiều run, giữ run properties; toàn body/bảng/header/footer nếu không có target. Không tìm trong footnote/endnote/text box. |
| `replace_placeholders` | `values`, `target?`, `expected_count?` | `values: {name: "..."}` thay `{{name}}` qua nhiều run; tổng số lần thay được kiểm tra. |
| `set_text` | `target`, `text`, `format?` | Giữ định dạng run đầu, xóa text các run sau; từ chối paragraph có hyperlink/bookmark/field/drawing để tránh mất đối tượng. |
| `format_paragraph` | `target`, `format` | Chỉnh paragraph và font các run hiện hữu. |
| `format_run` | `target`, `run`, `format`, `text?` | Chỉnh font một run; text không được ghi đè run chứa field/drawing. |
| `insert_run` / `delete_run` | `target`, `run`, `text` và `format?` khi insert | Chèn trước chỉ số run hoặc xóa run văn bản. |
| `insert_paragraph` | `before`, `text`, `format?` | Chèn body paragraph trước block. |
| `delete_block` | `block` | Xóa paragraph hoặc table. |
| `move_block` / `clone_block` | `block`, `before` | Di chuyển hoặc clone paragraph/table; clone cấp lại drawing/bookmark IDs và hyperlink anchor nội bộ tương ứng. |
| `insert_table` | `before`, `rows`, `style?` | `rows` là mảng chữ hình chữ nhật không rỗng. |
| `insert_row` / `delete_row` | `table`, `row`, `values?` khi insert | Chèn/xóa hàng; values phải đúng số cột. |
| `insert_column` / `delete_column` | `table`, `col`, `width` và `values?` khi insert | Chèn/xóa cột; values phải đúng số hàng. |
| `merge_cells` | `table`, `row`, `col`, `end_row`, `end_col` | Merge rectangle theo khả năng python-docx; giữ nội dung ô. |
| `set_cell` / `format_cell` | `table`, `row`, `col`, `text` khi set, `format?` (bắt buộc khi format) | Format nhận `fill`, `vertical` top/center/bottom, `font`, `align`, `width`. Set text giữ định dạng run đầu; từ chối field/drawing/nested table. |
| `format_table` | `table`, `style?`, `autofit?` | Chỉnh style hiện hữu và autofit. |
| `add_image` | `target`, `path`, `width?`, `height?`, `position?` | Thêm ảnh; nếu bỏ một kích thước, python-docx giữ tỷ lệ. |
| `replace_image` | `image`, `path`, `width?`, `height?` | Thay relationship ảnh, giữ geometry nếu không yêu cầu đổi. |
| `delete_image` / `format_image` | `image`, và `width?`, `height?`, `position?` khi format | Xóa drawing hoặc đổi kích thước/vị trí. |
| `define_numbering` | `num_id`, `abstract_id`, `levels` | Tạo numbering IDs mới; levels chứa `level`, `format`, `text`, `start?`, `left_twips?`, `hanging_twips?`. Format decimal/bullet/lowerLetter/upperLetter/lowerRoman/upperRoman. |
| `format_section` | `section`, `format` | Chỉnh section hiện hữu. |
| `add_section` | `start?`, `format?` | Start new_page/continuous/odd_page/even_page. |
| `set_header` / `set_footer` | `section?`, `variant?`, `text`, `align?`, `font?` | Tạo nội dung riêng của section, ngắt link inherited trước khi thay. Variant default/first/even. |
| `add_page_number` | `section?`, `variant?`, `location?`, `align?`, `font?` | Thêm field PAGE ở header/footer; location mặc định footer. |
| `page_break` | `target` | Thêm page break vào paragraph. |
| `hyperlink` | `target`, `find`, `action?`, `url` hoặc `bookmark` khi add/update, `occurrence?` | Gắn link qua nhiều run, đổi đích hoặc gỡ link giữ chữ và run properties. |
| `bookmark` | `name`, `action?`, `target` khi add, `new_name` khi rename | Thêm cặp marker quanh paragraph, đổi tên hoặc xóa marker. |
| `toc` | `before`, `min_level?`, `max_level?` | Chèn field TOC; cấp heading mặc định 1–3, đặt updateFields và dirty. |

`position` nhận `x`, `y`, `relative_to?` page/margin và `wrap?` none/square; tạo
floating anchor. Section format nhận `top_margin`, `bottom_margin`, `left_margin`,
`right_margin`, `header_distance`, `footer_distance`, `page_width`, `page_height`,
`orientation` portrait/landscape, `different_first_page` boolean. Orientation
không tự đổi width/height; đặt cả hai kích thước khi xoay trang.

Ví dụ:

```json
{"schema_version":1,"operations":[
  {"op":"replace_placeholders","values":{"name":"Nguyễn An"},"expected_count":1},
  {"op":"insert_paragraph","before":2,"text":"Kết quả nghiệm thu","format":{"heading":2}}
],"checks":[{"kind":"contains_text","text":"Nguyễn An"}]}
```

## Hyperlink, bookmark và mục lục

`hyperlink.action` nhận `add` (mặc định), `update`, `remove`. `find` là chuỗi
literal phân biệt hoa/thường trong văn bản hiện hành của một paragraph; nếu khớp
nhiều lần phải chọn `occurrence` 1-based. Add/update nhận đúng một trong `url`
(http, https, mailto có đích) hoặc `bookmark` (tên hiện hữu, duy nhất). Update và
remove yêu cầu chọn toàn bộ chữ của link hiện hữu; add từ chối chữ đã có link.
Một link logic có thể gồm nhiều phần tử hyperlink theo ranh giới run/tracked
insertion; `read --styles` và `compare` vẫn ghép và nhận ra cùng đích.

Run properties, insertion/deletion và marker hiện hữu được giữ. Không chọn chữ
trong pending deletion hoặc text box. Tab/break giữ nguyên XML khi tách run. Chọn trúng field, drawing hoặc
run đặc biệt chưa hỗ trợ bị từ chối để tránh làm mất đối tượng. Target dùng cùng địa chỉ
body/header/footer/ô bảng như các op paragraph hiện có.

`bookmark.action` nhận `add` (mặc định), `rename`, `remove`. Tên tối đa 40 ký tự,
bắt đầu bằng chữ Unicode hoặc underscore, phần còn lại chỉ gồm chữ, số hoặc
underscore; tên trùng không phân biệt hoa/thường trong các Word part bị từ chối.
Add đặt marker sau pPr và cuối paragraph, cấp ID mới. Rename cập nhật hyperlink
anchor nội bộ; từ chối khi field REF/PAGEREF/NOTEREF hoặc HYPERLINK \l
đang tham chiếu bookmark vì chưa có editor cho các field này. Remove giữ chữ và các link đang trỏ tới bookmark; các link
đó cần đích khác nếu muốn tiếp tục điều hướng. Marker thiếu cặp bị từ chối.

`toc` nhận `before` theo block body, cấp heading 1–9 và min_level ≤ max_level.
Field chỉ là yêu cầu tạo mục lục: **nội dung mục lục và số trang chỉ có sau khi
Word cập nhật field**. `updateFields=true` yêu cầu cập nhật khi mở; Word có thể
hiện thông báo hoặc cần người dùng chọn Update Field theo thiết lập của máy.
Toolkit không tự tính số trang hoặc giả lập Word update.

```json
{"schema_version":1,"operations":[
  {"op":"bookmark","target":{"paragraph":1},"name":"TongQuan"},
  {"op":"hyperlink","target":{"paragraph":2},"find":"xem tổng quan","bookmark":"TongQuan"},
  {"op":"hyperlink","action":"update","target":{"paragraph":2},"find":"xem tổng quan","url":"https://example.com"},
  {"op":"hyperlink","action":"remove","target":{"paragraph":2},"find":"xem tổng quan"},
  {"op":"bookmark","action":"rename","name":"TongQuan","new_name":"GioiThieu"},
  {"op":"toc","before":1,"min_level":1,"max_level":3}
]}
```

## Kiểm tra và giới hạn

`verify` đọc lại file, kiểm tra relationship không treo và theme XML canonical không
đổi. `checks` hỗ trợ `paragraph_text` (`target`, `text`), `contains_text` (`text`),
`paragraph_count`/`table_count`/`image_count`/`section_count` (`count`), `cell_text`
(`table`, `row`, `col`, `text`). Cần render để kiểm tra số trang và layout;
không coi kết quả cấu trúc là bằng chứng render Microsoft Word.

Các trường hợp từ chối rõ: thay text trùng field/drawing, thao tác hàng/cột trên
bảng đã merge, xóa hàng/cột cuối, move/clone/delete block chứa section boundary,
clone bookmark không đủ cặp, style/numbering không tồn tại, margin không còn body
area. Không cung cấp editor footnotes/endnotes, tracked changes, content controls,
SmartArt, công thức OMath, positioning ảnh header/footer, tính nội dung/số trang TOC hay section
reordering. Existing parts ngoài phạm vi thường được python-docx roundtrip;
khả năng hỗ trợ cấu trúc phức tạp phải qua CLI guard và render trên bản sao.

Mọi batch edit dùng snapshot hash trước/sau serialize để nhận ra part thực sự
đổi, rồi ghép lại với ZIP gốc: giữ nguyên payload của part ngoài phạm vi sửa,
kể cả orphan và khai báo content type. Bộ nhớ copy binary theo stream; ZIP
metadata/compression không được hứa giữ byte-for-byte. Part đã mất liên kết
sau thao tác xóa được giữ như orphan, không xuất hiện trong nội dung hiện hành.

Kiểm thử: `.venv/bin/python -P -m unittest discover -s tests -p 'test_word_edit.py' -v`.

Kiểm thử hyperlink/bookmark/TOC: `.venv/bin/python -P -m unittest discover -s tests -p 'test_word_links.py'`.

### Bookmark và field trong read/compare

`read` trả thêm `bookmarks` (marker start/end, ID, tên) và `fields`
(simple/complex, instruction, dirty, locked, separate/end nếu có). Mỗi mục có
`part`, `paragraph` theo thứ tự XML trong part (gồm bảng/text box), `offset`
tính theo ký tự hiển thị trong paragraph; đây không phải chỉ số target của edit.
Các mảng này bao gồm toàn bộ body và auxiliary Word parts, độc lập bộ lọc block,
như comments. Field chưa cập nhật vẫn xuất hiện dù chưa có chữ hoặc số trang.
`compare` xét tên/vị trí bookmark và mã/trạng thái field, kể cả TOC, REF,
PAGEREF trong header/footer, bảng và notes; bỏ qua việc chỉ cấp lại ID bookmark.
Chèn đoạn phía trên làm đổi số đoạn tuyệt đối không tạo khác biệt bookmark/field:
khóa so dùng nội dung đoạn chứa marker và offset bên trong, kể cả vị trí
separate/end của field. Chuyển sang đoạn có nội dung khác, đổi offset, tên,
instruction hoặc kết quả vẫn tạo khác biệt. Chuỗi marker được ghép theo thứ tự
để giữ các mục lặp. Hai đoạn giống hệt nhau không phân biệt được chỉ bằng nội dung.

Các thao tác thay/xóa chữ chỉ nhận run văn bản; note/comment reference và legacy
object/picture bị từ chối để tránh mất đối tượng. `set_cell` kiểm tra mọi paragraph
trong ô, gồm paragraph sẽ bị bỏ, và từ chối bookmark/hyperlink/revision chưa hỗ trợ.

Thay/xóa text từ chối run trong field (kể cả field qua nhiều paragraph), tracked
revision hoặc content control. Thay text toàn tài liệu bỏ qua text box; run trong
text box không được tính lẫn với run của paragraph bao ngoài.

Clone/move/delete block phải giữ trọn cặp marker range; block cắt đôi bookmark,
comment/permission/move range, hoặc chứa field/revision bị từ chối. Clone comment
chưa hỗ trợ; tên bookmark/ID drawing mới xét cả header/footer và auxiliary parts.
Run có page/column break cũng bị từ chối khi thay/xóa text; chỉ ngắt dòng
textWrapping được xử lý như ký tự văn bản.
Khi thêm part mới trùng tên orphan có sẵn, toolkit cấp tên riêng và cập nhật
relationship; orphan và content type cũ được giữ nguyên.

### Đề mục trong kết quả compare

`old_at` và `new_at` của nội dung thân Word có thêm `section` khi đã gặp đề mục,
ví dụ `"2. Yêu cầu > 2.1 Tham số"`; vẫn giữ `block`, `table`, `row` và các trường
vị trí hiện có. Đoạn trước đề mục đầu tiên không có `section`. Bảng và nội dung
control thuộc đề mục đang có hiệu lực. Đổi tên đề mục được phản ánh độc lập ở
vị trí cũ và mới của những nội dung có thay đổi.

Reader nhận Heading 1–9, ID HeadingN khi tên hiển thị đã bản địa hóa, các tên
Heading/Titre/Überschrift/Tiêu đề/Encabezado/Заголовок kèm số, style kế thừa
qua `basedOn`, và `outlineLvl` trực tiếp hoặc từ style. Tên bản địa hóa tùy ý
cần ID HeadingN, quan hệ kế thừa hoặc outline level để xác định cấp.
Reader chưa giải số đề mục tự động: đường dẫn chỉ chứa văn bản đã lưu, bao gồm
số gõ trực tiếp nếu có. Bookmark/field trong body (kể cả bảng và text box)
có cùng `section` như block; header/footer và ghi chú không gán đề mục thân tài liệu.
Markdown hiện vị trí đọc được, ví dụ `Đoạn 82 (sửa)` trong nhóm
`2. Yêu cầu > 2.1 Tham số`; receipt giữ `part`, `paragraph`, `offset` tuyệt đối.
Dòng mục lục chỉ đổi số trang được gom thành một câu trong báo cáo Markdown; JSON vẫn liệt kê đủ.
