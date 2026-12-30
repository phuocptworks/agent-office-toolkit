# Chỉnh sửa Office qua CLI 0.7.0

CLI giữ lệnh tạo file cũ và bổ sung kiểm tra, sửa bản sao, tính lại XLSX,
xuất PDF, xác minh và benchmark. Các backend cùng nhận `Path` và trả dữ liệu
JSON; `editing/core.py` quản lý staging, timeout và công bố, `package.py`
kiểm tra package, `excel.py`, `word.py`, `slides.py` xử lý theo định dạng.

### Cài dependency riêng

```sh
python3 -m venv .venv
.venv/bin/python -P -m pip install -r editing/requirements.txt
python3 -P office.py doctor
```

Các dependency chỉnh sửa được pin trong `editing/requirements.txt`. CLI tự tìm
`.venv/bin/python` trên Linux hoặc `.venv/Scripts/python.exe` trên Windows.
`OFFICE_PYTHON` chọn interpreter cụ thể; `OFFICE_USE_SYSTEM_PYTHON=1` dùng Python
đang chạy. Các biến này không cài hoặc thay thư viện hệ thống. `doctor` báo
interpreter, dependency, module và điều kiện LibreOffice; không tự cài phần mềm.
Cài lại dependency trong clone của mỗi máy. Git không chuyển `.venv` và binary.

### Hợp đồng lệnh

```sh
python3 -P office.py inspect --input source.docx --summary
python3 -P office.py read --input source.xlsx --sheet "Sheet1" --range A1:H40 --styles
python3 -P office.py run --memory 2G script.py arg1
python3 -P office.py edit --input source.docx --spec edits.json --output revised.docx
python3 -P office.py verify --input revised.docx --source source.docx --spec edits.json
python3 -P office.py recalculate --input source.xlsx --output calculated.xlsx
python3 -P office.py render --input revised.docx --output preview.pdf
python3 -P office.py benchmark --input source.docx --spec edits.json --runs 3
```

Spec có dạng `{"schema_version":1,"operations":[{"op":"..."}],"checks":[]}`.
Thao tác theo thứ tự, tọa độ theo định dạng là 1-based. Lệnh edit yêu cầu ít nhất
một thao tác; key và operation chưa hỗ trợ bị từ chối. Đường dẫn trong spec
được giải theo thư mục làm việc hiện tại. Đọc [Excel](EDIT-XLSX.md),
[Word](EDIT-DOCX.md) và [PowerPoint](EDIT-PPTX.md) để chọn thao tác được hỗ trợ.
Mỗi lệnh xuất receipt JSON trên stdout; lỗi JSON trên stderr và exit khác 0.
`--timeout` là số giây dương hữu hạn, mặc định 120. Timeout kết thúc process tree
trên POSIX bằng process group và trên Windows bằng `taskkill /T` (chưa kiểm chứng).
Các backend không tự tạo process group.

### Đọc và so sánh

`read --range` nhận vùng ô XLSX `A1:H40`, block DOCX `10:40` hoặc slide PPTX
`2:5` (cũng nhận một số đơn). `--find` không phân biệt hoa/thường; `--styles`
thêm định dạng trực tiếp. `--limit` là số nguyên dương, mặc định 5000; giới hạn
số ô XLSX, block DOCX hoặc slide PPTX trả về, vẫn đếm tổng số mục khớp.
`--sheet` và `--layout` chỉ dành cho XLSX. Nội dung nằm trong `content` của receipt.

```sh
python3 -P office.py read --input source.docx --range 2:5 --styles
python3 -P office.py read --input source.pptx --find "Kết quả" --limit 20
python3 -P office.py read --input source.xlsx --layout
python3 -P office.py compare --input new.docx --against old.docx --limit 100
```

`compare` nhận hai file cùng định dạng; `--input` là bản mới, `--against` là bản
cũ. Receipt trả trực tiếp `identical_content`, `counts`, `differences`,
`truncated`; `--limit` mặc định 500 chỉ giới hạn danh sách, không giới hạn đếm.
DOCX/PPTX so đơn vị có cấu trúc theo từng kênh (DOCX: body, header/footer,
footnote/endnote, comment, ô bảng dạng tuple gồm ô rỗng và merge, tracked
changes, drawings, URL hyperlink; PPTX: theo từng slide gồm body, ô bảng giữ ô
rỗng, chart, SmartArt, notes, comment và trạng thái `hidden`; chèn đoạn hoặc
slide ở giữa không làm các phần sau bị báo khác). Không chứng minh bố cục hoặc
toàn bộ XML đồng nhất; thay đổi chỉ định dạng không tính. XLSX so từng sheet một
để giảm RAM, kiểm tra ô (gồm shared formula mất công thức hoặc đổi công thức gốc),
comment, hyperlink, defined names, state và merge; sheet đổi tên báo xóa sheet
cũ và thêm sheet mới; ô giữ công thức nhưng đổi cache báo `recalculated`.
`--styles` chỉ hỗ trợ XLSX, so các thuộc tính reader trả về cùng ô trống có đổi
định dạng (có trần giới hạn RAM trên sheet bị phồng; `read --styles` vẫn bỏ qua
ô trống). Khi trần ô trống định dạng bị vượt, `truncated=true`; nếu chưa thấy
khác biệt thì `identical_content=null` (chưa đủ dữ liệu), thay vì kết luận giống.
`false` nghĩa là đã tìm được khác biệt; `true` chỉ có khi phần reader so được đầy đủ.
Giới hạn danh sách `--limit` chỉ cắt receipt, không ngừng đếm khác biệt.
XLSX trả thêm `value_type` cho boolean/error/ISO date để phân biệt với số/chuỗi.
Link DOCX được so cả vị trí ký tự (`offset` 0-based), URL và anchor, kể cả trong
header/footer/footnote/endnote/comment theo relationship của từng part.

### Trần RAM

`editing/limits.py` đặt trần RAM cho tiến trình con. `inspect`, `read`, `edit`,
`verify`, `recalculate`, `compare` và `render` mặc định dừng ở 4 GB; đổi bằng
`OFFICE_MEMORY_MAX=8G`, hoặc `off` để bỏ trần. `run` mặc định 2 GB, đổi bằng
`--memory`, và luôn phải có trần. `create`, `build` và `benchmark` chưa có trần.

- **Linux có systemd user:** cgroup scope với `MemoryMax`, swap 0. Nếu tiến trình
  đã nằm trong cgroup có trần bằng hoặc thấp hơn (ví dụ `verification/measure.py`)
  thì giữ trần đó, không tạo scope mới.
- **Linux không có systemd user:** `prlimit --as`, giới hạn từng tiến trình.
- **Windows:** chưa có trần RAM, chỉ có timeout. `run` in cảnh báo ra stderr.

`run` chạy script bằng Python của toolkit, giữ nguyên stdin, stdout, stderr và exit
code. Script bị giết vì hết RAM hoặc quá `--timeout` trả lỗi JSON, exit 1.

### An toàn file

Nguồn luôn được chép vào thư mục riêng tư `.office-*`; backend không nhận đường
dẫn file gốc. CLI kiểm tra package trước backend và kiểm tra SHA-256 nguồn sau
khi chạy. Edit và recalculate phải vượt qua verify trước khi công bố. Batch lỗi,
verify lỗi hoặc timeout không công bố file và không thay file đích.

Nguồn và đích phải khác nhau kể cả hardlink. Đích không được trùng spec hoặc
symlink, và các thư mục cha của đích không được là symlink. File mới có mode
0600 trên POSIX; atomic publish dùng hardlink độc quyền nên filesystem cần hỗ
trợ hardlink. `--force` thay đích sau khi xác minh thành công và tạo bản backup
0600 tên `DEST.backup-UUID`; mode rwx cơ bản của đích được giữ, không giữ ACL hoặc
ownership. Đích xuất hiện hoặc đổi nội dung trong lúc xử lý khiến lệnh thất bại.

Guard từ chối ZIP path traversal, duplicate entries, symlink, mã hóa, CRC sai,
XML entity/DTD, quá 20.000 part, quá 256 MiB mỗi part hoặc tổng expanded quá 1 GiB.
Part trên 10 MiB có tỷ lệ giải nén trên 1000 bị từ chối. XML được đọc streaming,
xóa phần tử đã xét để tránh giữ toàn worksheet trong RAM. Package có macro,
signature, ActiveX, đối tượng nhúng không hỗ trợ, external link cập nhật, Pivot,
Query, SmartArt, animation/transition, khóa bảo vệ đang bật hoặc công thức mảng/data table
được báo trong `risks` và bị từ chối chỉnh sửa. `render` không ghi lại file nên vẫn
chạy với threaded comment, SmartArt, animation, Pivot, slicer, chữ ký số và công thức
mảng, kèm `risks` vì LibreOffice có thể vẽ khác; macro, ActiveX, query, data model, đối
tượng nhúng và link ngoài vẫn bị từ chối. Hyperlink thông thường
không kích hoạt cập nhật. Workbook XLSX nhúng của chart được kiểm tra đệ quy tối đa 3 cấp, tổng expanded
bao gồm các archive lồng nhau vẫn giới hạn 1 GiB;
`extLst`, `AlternateContent` và custom XML được báo trong `features`, còn khả
năng bảo toàn phụ thuộc kiểm tra từng backend. Guard không phải sandbox chống
khai thác lỗ hổng của parser hoặc LibreOffice.

`inspect --summary` chỉ trả số lượng cấu trúc và metadata package, không có text,
cell value hoặc formula text. Guard streaming đọc một lần để tạo inventory.
Receipt edit/recalculate có `phase_elapsed_ms` cho guard input, import backend,
edit, guard output và verify.

`inspect` vẫn trả inventory package có rủi ro nhưng không mở backend ở trường
hợp đó. `verify --source` cũng kiểm tra ZIP nguồn so sánh. Các module là API nội
bộ; CLI `_worker` chỉ cho ghi `result.EXT` cạnh snapshot trong staging riêng.
CLI là ranh giới bảo vệ file; gọi Python module trực tiếp bỏ qua ranh giới này.

### Render và đo kiểm

```sh
python3 -P office.py render --input revised.docx --output preview.png --pages 2-5 --dpi 110
python3 -P office.py render --input source.pdf --output page.png --pages 2
```

PNG dùng `pdftoppm` trên PATH hoặc `pypdfium2` khi thiếu Poppler. PDF đầu vào
không cần LibreOffice; file Office vẫn cần LibreOffice để tạo PDF trung gian.
`--dpi` là số nguyên 20–600, mặc định 110. `--pages` nhận một số trang hoặc khoảng
đóng tăng dần `2-5`, chỉ dùng cho PNG; mặc định xuất mọi trang, khoảng không có
trang bị từ chối. Một trang giữ tên yêu cầu; nhiều trang dùng `TÊN-02.png` theo số trang gốc, tối
thiểu hai chữ số. Mọi đích (cả đơn trang và nhiều trang) được chụp hash trước
khi render; nếu đích đổi trong lúc render thì từ chối công bố. Lỗi công bố sẽ
rollback các trang đã ghi mà không dừng giữa chừng; `--force` thành công giữ
backup như các lệnh khác. Nếu chính bước rollback lỗi, receipt lỗi nêu
`rollback incomplete` và đường dẫn bản phục hồi được giữ lại; không xóa backup
chưa phục hồi thành công. Đây là rollback khi bắt được lỗi, không phải giao dịch
nguyên tử trước mất điện hoặc kill cưỡng bức giữa hai trang.


Render dùng bản sao và một LibreOffice profile tạm, tắt cập nhật link và đặt
macro security cao. Kết quả PDF được kiểm 5 byte đầu `%PDF-` trước khi công bố.
Kết quả LibreOffice không chứng minh layout trong Microsoft Office; cần mở
bản kết quả ở ứng dụng đích khi yêu cầu fidelity quan trọng.

Benchmark dùng `verification/measure.py`: cgroup 2 GiB, swap bằng 0, đo edit
kèm verify. Tối thiểu 3 lượt, mặc định tăng lên 5 khi khoảng thời gian dao động
trên 10% median. Thiếu systemd user bus là lỗi, không phải memory pass. Receipt
có elapsed, RSS, cgroup peak, OOM, dung lượng input/spec và ước lượng token bằng
UTF-8 bytes/4; đây không phải số token tokenizer. Dung lượng tạm là mẫu đo sau
mỗi lượt, là cận dưới và không bao gồm đỉnh file thoáng qua. Render là phase
riêng. Baseline thư viện trực tiếp chỉ dành cho fixture text replacement đã
đối chiếu ngữ nghĩa; baseline không gồm guard và verify của toolkit.

```sh
.venv/bin/python -P -m unittest discover -s tests -v
python3 -P verification/measure.py --out /tmp/new-measure -- \
  python3 -P office.py edit --input source.docx --spec edits.json --output /tmp/revised.docx
```

Không coi số đo của fixture là ước lượng cho mọi tài liệu.

Lệnh test cũ dùng Python hệ thống vẫn chạy các test launcher/core. Các module
test engine thiếu dependency được skip với lý do rõ ràng; kết quả đầy đủ phải
chạy bằng `.venv/bin/python -P -m unittest discover -s tests -v`.

Protection metadata không bật enforcement/lock được báo ở `features` và không
bị gỡ. Ví dụ `<workbookProtection/>` không khóa workbook; `lockStructure="1"`,
`sheet="1"` hoặc Word `enforcement="1"` bị từ chối. Guard không tự bỏ password
hoặc hạ khóa đang bật. Giá trị boolean lạ được coi là active để fail closed.

### Tối ưu 0.4 cho thao tác đã hỗ trợ

Giữ nguyên lệnh, schema và yêu cầu tính lại.
`editing/excel.py` dùng chung nút giá trị khi quét ô. Sau khi UNO tính lại,
`_cache_rows` cập nhật kết quả theo hàng, giữ thứ tự ô và đặt giá trị ngay sau
công thức. Chỉ nhận cache cho địa chỉ công thức của nguồn. LibreOffice có thể
xuất ô boolean thành TRUE() hoặc FALSE() trong bản tạm. Các công thức tự sinh này
không được thay literal của nguồn. Nếu thiếu kết quả, có giá trị trùng trong
một ô hoặc có lỗi tính toán, kiểm tra sẽ chặn xuất.

`editing/doc_common.py` đọc các part quan hệ trước, sau đó kiểm tra các thuộc tính
id, embed và link ngay khi phân tích từng part XML. `editing/word.py` và
`editing/slides.py` chỉ tính vị trí run khi đoạn chứa chuỗi cần thay. Giữ kiểm tra
field của slide trước bước bỏ qua này. Không cần thêm dependency hoặc đổi cấu hình.

### Báo cáo compare cho người đọc

```bash
python3 -P office.py compare --input new.xlsx --against old.xlsx \
  --report changes.md --lang vi --limit 100
```

Receipt JSON vẫn in ra stdout; `--report OUT.md` ghi thêm Markdown với tổng số
khác biệt và một bảng cho mỗi sheet Excel hoặc đề mục Word (nội dung ngoài đề
mục có nhóm riêng). Mỗi dòng có vị trí, trước, sau. `--lang en|vi` mặc định `en`.
Vị trí và loại thay đổi theo ngôn ngữ đã chọn: `Đoạn 82 (sửa)`,
`Bảng 2, hàng 9`, `Bình luận 201`, `Hàng 5`, `D4 → D5`. Chỉ ghi mũi tên
khi hai vị trí khác nhau; thêm/xóa chỉ ghi phía có dữ liệu. Tổng theo loại dùng
cùng các từ thêm, xóa, sửa, tính lại. Ô hiển thị giá trị thuần, công thức hiển thị
mã công thức; style hiển thị ngắn dạng `key: value`. Ký tự Markdown/HTML được
escape, xuống dòng thật thành `<br>`, dấu gạch chéo ngược được giữ riêng.

Khi sửa văn bản dài hơn 200 ký tự, báo cáo hiện các mảnh khác biệt cùng khoảng
40 ký tự ngữ cảnh mỗi phía, dùng `… [đã rút gọn]` khi bỏ phần chung. Hiện tối
đa 6 mảnh và ghi số mảnh còn lại; văn bản thêm/xóa dài có thể cắt ở 360 ký tự.
Một mảnh sửa liên tục dài có thể vẫn dài. JSON giữ nguyên nội dung và vị trí
tuyệt đối. Ví dụ dữ liệu tổng hợp:

```markdown
| Vị trí | Trước | Sau |
| --- | --- | --- |
| D4 → D5 (sửa) | … trạng thái: Mở … [đã rút gọn] | … trạng thái: Đóng … [đã rút gọn] |
| A8 (thêm) |  | Dòng một<br>Dòng hai |
```

Báo cáo nêu rõ khi danh sách bị cắt bởi
`--limit` hoặc giới hạn reader, cũng như khi sheet quay về so theo vị trí.
Tổng các loại khác biệt được đếm qua toàn bộ kết quả, không chỉ danh sách giữ
lại bởi `--limit`; giới hạn reader có thể làm tổng chưa đầy đủ.

Output phải có đuôi `.md`, thư mục cha đã tồn tại và không trùng input. File đã
có bị từ chối; `--force` cho phép thay thế và tạo backup như các output khác.
Receipt thêm `report`, và `report_backup` nếu có backup. XLSX mặc định căn hàng;
`--by-position` giữ cách so địa chỉ cũ. Xem EDIT-XLSX.md và EDIT-DOCX.md về
cấu trúc hàng và đường dẫn đề mục.
