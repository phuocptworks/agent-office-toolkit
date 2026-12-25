#!/usr/bin/env python3
"""Independent fixture readback; run agent_smoke.py first in the same --out."""
import argparse
import json
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import load_workbook
from docx import Document
from pptx import Presentation


def check_budget(wb):
    assert wb.sheetnames == ['Ngân sách','Ghi chú']
    ws = wb['Ngân sách']
    assert ws['A1'].value == 'Ngân sách quý IV'
    assert str(ws.merged_cells) == 'A1:C1'
    assert ws['B7'].value == '=SUM(B4:B5)'
    assert ws['B4'].value == 1200.5 and ws['B5'].value == 750
    assert ws['C4'].value is True and ws['C5'].value is False
    assert ws['A1'].font.name == 'Arial' and ws['A1'].font.sz == 15
    assert ws['A1'].font.bold and ws['A1'].fill.fgColor.rgb[-6:] == '17365D'
    assert ws['B4'].number_format == '#,##0.00'
    assert ws.freeze_panes == 'B4'
    assert len(ws.tables) == 1 and len(ws._charts) == 1
    assert wb['Ghi chú']['A1'].data_type == 's'
    assert wb['Ghi chú']['A1'].value == '=lưu dưới dạng văn bản'


def verify(directory):
    files = {f:directory/('sample.'+f) for f in ['xlsx','docx','pptx']}
    for file in files.values():
        with ZipFile(file) as z: assert z.testzip() is None
    wb = load_workbook(files['xlsx']);check_budget(wb)
    cached = load_workbook(files['xlsx'], data_only=True)
    assert cached['Ngân sách']['B7'].value == 1950.5
    # A negative control proves the workbook checker detects a wrong result.
    wb['Ngân sách']['B7'] = 123
    detected = False
    try: check_budget(wb)
    except AssertionError: detected = True
    assert detected, 'Negative control failed'

    d = Document(files['docx'])
    assert [p.text for p in d.paragraphs] == [
        'Kế hoạch triển khai',
        'Mục tiêu: đối chiếu dữ liệu & nghiệm thu\nGiai đoạn 1\tTháng 12',
        'Nghiệm thu','Kết quả dự kiến: hoàn thành.']
    assert len(d.tables) == 1
    assert [[c.text for c in row.cells] for row in d.tables[0].rows] == [
        ['Nhóm','Đầu ra'],['Kỹ thuật','Bảng đối chiếu\nBiên bản bàn giao']]
    assert d.paragraphs[1].runs[0].bold
    assert d.paragraphs[1].runs[1].italic and d.paragraphs[1].runs[1].font.size.pt == 12
    assert 'VĂN PHÒNG · 2026' in '\n'.join(p.text for p in d.sections[0].header.paragraphs)
    assert 'Tài liệu mẫu' in '\n'.join(p.text for p in d.sections[0].footer.paragraphs)
    with ZipFile(files['docx']) as z:
        ns = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
        root = ET.fromstring(z.read('word/styles.xml'))
        normal = [s for s in root.findall('w:style',ns) if s.get('{'+ns['w']+'}styleId') == 'Normal']
        assert len(normal) == 1 and normal[0].get('{'+ns['w']+'}default') == '1'
    assert d.paragraphs[1].style.name == 'Normal'

    ppt = Presentation(str(files['pptx']))
    assert len(ppt.slides) == 2 and abs(ppt.slide_width/914400-13.333333) < 0.001
    shapes = list(ppt.slides[0].shapes)
    table = next(s.table for s in shapes if s.has_table)
    assert [[c.text for c in r.cells] for r in table.rows] == [
        ['Chỉ số','Kết quả'],['Tỷ lệ hoàn tất','91%'],['Phí mẫu','1.250.000đ'],['Số đơn','48']]
    chart = next(s.chart for s in shapes if s.has_chart)
    assert list(chart.series[0].values) == [62.0,78.0,91.0]
    assert len([s for s in shapes if s.shape_type == 13]) == 1
    assert 'KẾT QUẢ QUÝ • Nhóm sản phẩm' in [s.text for s in shapes if s.has_text_frame]
    with ZipFile(files['pptx']) as z:
        assert any(n.startswith('ppt/embeddings/') and n.endswith('.xlsx') for n in z.namelist())
        assert all(i.compress_type == 8 for i in z.infolist() if not i.is_dir())
    return {'status':'PASS','formats':list(files),'negative_control':'detected wrong spreadsheet formula',
            'notes':'Structural/style readback; visual and Microsoft Office verification are separate.'}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', type=Path, required=True)
    a = parser.parse_args()
    print(json.dumps(verify(a.out), ensure_ascii=False))
