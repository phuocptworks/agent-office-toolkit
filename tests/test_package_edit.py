"""Payload ngoài phạm vi sửa phải tồn tại nguyên byte sau mọi loại edit."""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
from docx import Document
from pptx import Presentation
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from editing import word, slides


class PackageEditTests(unittest.TestCase):
    def test_ordinary_edits_preserve_unreachable_parts_and_declarations(self):
        for ext,example,backend in [('docx','native/examples/brief.docx.json',word),
                                    ('pptx','examples/dashboard.pptx.json',slides)]:
            with self.subTest(ext=ext), tempfile.TemporaryDirectory() as tmp:
                root=Path(tmp);base=root/('base.'+ext);src=root/('input.'+ext);out=root/('output.'+ext)
                subprocess.run([sys.executable,'-P',str(ROOT/'office.py'),'create','--format',ext,
                                '--input',str(ROOT/example),'--output',str(base)],check=True,capture_output=True)
                payload={'customXml/unreachable.xml':b'<item keep="yes" />','[trash]/0000.dat':b'\x00\xffkeep'}
                with ZipFile(base) as a, ZipFile(src,'w') as b:
                    for name in a.namelist():
                        raw=a.read(name)
                        if name=='[Content_Types].xml':
                            types=E.fromstring(raw)
                            xml_default=next((x for x in types if x.get('Extension')=='xml'),None)
                            if xml_default is not None:
                                for member in a.namelist():
                                    if member.endswith('.xml') and not any(x.get('PartName')=='/'+member for x in types):
                                        E.SubElement(types,'{http://schemas.openxmlformats.org/package/2006/content-types}Override',PartName='/'+member,ContentType=xml_default.get('ContentType'))
                                types.remove(xml_default)
                            E.SubElement(types,'{http://schemas.openxmlformats.org/package/2006/content-types}Override',
                                         PartName='/customXml/unreachable.xml',ContentType='application/xml')
                            raw=E.tostring(types)
                        b.writestr(name,raw)
                    for name,raw in payload.items():b.writestr(name,raw)
                ops=([{'op':'format_paragraph','target':{'paragraph':1},'format':{'space_before_pt':7}}]
                     if ext=='docx' else [{'op':'format_text','slide':1,'shape':2,'paragraph':1,'format':{'space_before_pt':7}}])
                backend.edit(src,out,{'schema_version':1,'operations':ops})
                self.assertTrue(backend.verify(src,out,None)['valid'])
                with ZipFile(src) as a, ZipFile(out) as b:
                    self.assertEqual(set(a.namelist()),set(b.namelist()))
                    target='word/document.xml' if ext=='docx' else 'ppt/slides/slide1.xml'
                    for name in a.namelist():
                        if name!=target:self.assertEqual(a.read(name),b.read(name),name)

    def test_added_parts_do_not_overwrite_unreachable_existing_names(self):
        from PIL import Image
        for ext, example, backend, reserved in [
            ('docx', 'native/examples/brief.docx.json', word, 'word/media/image1.png'),
            ('pptx', 'examples/dashboard.pptx.json', slides, 'ppt/slides/slide3.xml'),
        ]:
            with self.subTest(ext=ext), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp); base = root / ('base.' + ext); source = root / ('input.' + ext)
                image = root / 'pixel.png'; Image.new('RGB', (1, 1), 'red').save(image)
                subprocess.run([sys.executable, '-P', str(ROOT / 'office.py'), 'create', '--format', ext,
                                '--input', str(ROOT / example), '--output', str(base)], check=True, capture_output=True)
                with ZipFile(base) as a, ZipFile(source, 'w') as b:
                    for entry in a.infolist(): b.writestr(entry, a.read(entry))
                    b.writestr(reserved, b'<preserve/>')
                before = source.read_bytes()
                op = ({'op': 'add_image', 'target': {'paragraph': 1}, 'path': str(image), 'width': 1}
                      if ext == 'docx' else {'op': 'insert_slide', 'before': 3, 'layout': 1})
                output = root / ('output.' + ext)
                backend.edit(source, output, {'schema_version': 1, 'operations': [op]})
                self.assertTrue(backend.verify(source, output, None)['valid'])
                with ZipFile(output) as archive:
                    self.assertEqual(archive.read(reserved), b'<preserve/>')
                if ext == 'docx':
                    self.assertEqual(len(Document(output).inline_shapes), 1)
                else:
                    self.assertEqual(len(Presentation(output).slides), 3)
                self.assertEqual(source.read_bytes(), before)
