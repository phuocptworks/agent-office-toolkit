"""Xuất PNG thật từ PDF và công bố nhiều trang an toàn khi gặp lỗi."""
import argparse
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import core


def pdf_fixture(path):
    # PDF tối thiểu hai trang, không cần soffice để kiểm đường PDF -> PNG.
    objects = [b'<< /Type /Catalog /Pages 2 0 R >>', b'<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>',
               b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 72 144] >>',
               b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 144 72] >>']
    data, offsets = b'%PDF-1.4\n', [0]
    for i, obj in enumerate(objects, 1):
        offsets.append(len(data))
        data += f'{i} 0 obj\n'.encode() + obj + b'\nendobj\n'
    start = len(data)
    data += b'xref\n0 5\n0000000000 65535 f \n' + b''.join(f'{o:010} 00000 n \n'.encode() for o in offsets[1:])
    data += f'trailer\n<< /Size 5 /Root 1 0 R >>\nstartxref\n{start}\n%%EOF\n'.encode()
    path.write_bytes(data)


class RenderPngTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.pdf = self.root/'source.pdf'
        pdf_fixture(self.pdf)
        self.folder = self.root/'staging'
        self.folder.mkdir()
        self.output = self.root/'out.png'
        self.pages = [(1, 'page-1.png'), (2, 'page-2.png')]
        for _, name in self.pages:
            (self.folder/name).write_bytes(b'PNG')

    def test_render_allows_edit_only_risks_and_still_refuses_active_content(self):
        from editing.package import require_safe
        import zipfile
        for part, risk, allowed in (("xl/threadedComments/threadedComment1.xml", "threaded_comments", True),
                                    ("xl/externalLinks/externalLink1.xml", "external_links", False),
                                    ("xl/connections.xml", "queries", False)):
            path = self.root/'book.xlsx'
            with zipfile.ZipFile(path, 'w') as archive:
                archive.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
                archive.writestr('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>')
                archive.writestr('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
                archive.writestr(part, '<x/>')
            with self.subTest(risk=risk):
                with self.assertRaisesRegex(ValueError, 'editing refused: ' + risk):
                    require_safe(path)
                if allowed:
                    self.assertEqual(require_safe(path, render=True)['risks'], [risk])
                else:
                    with self.assertRaisesRegex(ValueError, 'rendering refused: ' + risk):
                        require_safe(path, render=True)

    def test_invalid_options(self):
        for pages in ('0', '2-1', '-1', 'x', '1-2-3', '2-'):
            with self.subTest(pages=pages), self.assertRaises(ValueError):
                core._png_options(argparse.Namespace(pages=pages, dpi=110))
        for dpi in (0, 19, 601):
            with self.subTest(dpi=dpi), self.assertRaises(ValueError):
                core._png_options(argparse.Namespace(pages=None, dpi=dpi))
        self.assertEqual(core._png_options(argparse.Namespace(pages='2-5', dpi=110)), {'first': 2, 'last': 5, 'dpi': 110})

    def test_single_page_exact_name_multi_page_numbered(self):
        result = core._publish_pages(self.pdf, self.output, False, self.folder, self.pages[:1])
        self.assertEqual(Path(result[0]['output']), self.output)
        self.output.unlink()
        result = core._publish_pages(self.pdf, self.output, False, self.folder, self.pages)
        self.assertEqual([Path(x['output']).name for x in result], ['out-01.png', 'out-02.png'])
        self.assertFalse(self.output.exists())

    def test_existing_later_page_prevents_partial_publication(self):
        collision = self.root/'out-02.png'
        collision.write_bytes('giữ'.encode())
        with self.assertRaises(ValueError):
            core._publish_pages(self.pdf, self.output, False, self.folder, self.pages)
        self.assertFalse((self.root/'out-01.png').exists())
        self.assertEqual(collision.read_bytes(), 'giữ'.encode())

    def test_missing_staged_page_does_not_publish_partial(self):
        (self.folder/'page-2.png').unlink()
        with self.assertRaises((ValueError, OSError)):
            core._publish_pages(self.pdf, self.output, False, self.folder, self.pages)
        self.assertFalse((self.root/'out-01.png').exists())

    def test_publication_failure_rolls_back_new_pages(self):
        original = core.publish
        def fail(staged, target, force):
            if target.name.endswith('02.png'):
                raise OSError('Lỗi ghi giả lập')
            return original(staged, target, force)
        with patch.object(core, 'publish', side_effect=fail), self.assertRaises(OSError):
            core._publish_pages(self.pdf, self.output, False, self.folder, self.pages)
        self.assertFalse((self.root/'out-01.png').exists())

    def test_force_failure_restores_existing_pages(self):
        for number in (1, 2):
            (self.root/f'out-{number:02}.png').write_bytes('cũ'.encode())
        original = core.publish
        def fail(staged, target, force):
            if target.name.endswith('02.png'):
                raise OSError('Lỗi ghi giả lập')
            return original(staged, target, force)
        with patch.object(core, 'publish', side_effect=fail), self.assertRaises(OSError):
            core._publish_pages(self.pdf, self.output, True, self.folder, self.pages)
        for number in (1, 2):
            self.assertEqual((self.root/f'out-{number:02}.png').read_bytes(), 'cũ'.encode())

    def test_pdf_cli_real_png_pages_and_dpi(self):
        from PIL import Image
        result = subprocess.run([sys.executable, '-P', str(ROOT/'office.py'), 'render', '--input', str(self.pdf), '--output', str(self.output), '--pages', '2', '--dpi', '72'], capture_output=True, text=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(json.loads(result.stdout)['command'], 'render')
        with Image.open(self.output) as image:
            self.assertEqual(image.size, (144, 72))

    def test_empty_page_range_refused(self):
        with self.assertRaises(ValueError):
            core._pages(self.pdf, {'folder': str(self.folder), 'first': 9, 'last': 10, 'dpi': 72})

    def test_pdf_real_multiple_pages(self):
        folder = self.root/'real'
        folder.mkdir()
        pages = core._pages(self.pdf, {'folder': str(folder), 'first': 1, 'last': None, 'dpi': 72})
        self.assertEqual([n for n, _ in pages], [1, 2])
        result = core._publish_pages(self.pdf, self.output, False, folder, pages)
        for page in result:
            self.assertTrue(Path(page['output']).read_bytes().startswith(b'\x89PNG'))

    def test_force_success_keeps_backups(self):
        target = self.root/'out-01.png'
        target.write_bytes(b'old')
        result = core._publish_pages(self.pdf, self.output, True, self.folder, self.pages)
        self.assertEqual(Path(result[0]['backup']).read_bytes(), b'old')
        self.assertEqual(target.read_bytes(), b'PNG')

    def test_destination_changed_during_png_render_is_refused(self):
        # Đơn trang: đích bị đổi trong lúc worker đang render.
        self.output.write_bytes(b'V1')
        real_run = core.run_process
        def mutate_single(*args, **kwargs):
            out = real_run(*args, **kwargs)
            self.output.write_bytes(b'V2')
            return out
        ns = argparse.Namespace(command='render', input=str(self.pdf), output=str(self.output),
                                force=True, pages='1', dpi=72, timeout=60)
        with patch.object(core, 'run_process', side_effect=mutate_single), \
             self.assertRaisesRegex(ValueError, 'Destination changed during operation'):
            core.dispatch(ns)
        self.assertEqual(self.output.read_bytes(), b'V2')

        # Đa trang: một trang đích bị sửa trong lúc render -> không công bố trang nào.
        p1, p2 = self.root/'multi-01.png', self.root/'multi-02.png'
        p2.write_bytes(b'M1')
        def mutate_multi(*args, **kwargs):
            out = real_run(*args, **kwargs)
            p2.write_bytes(b'M2')
            return out
        ns2 = argparse.Namespace(command='render', input=str(self.pdf), output=str(self.root/'multi.png'),
                                 force=True, pages=None, dpi=72, timeout=60)
        with patch.object(core, 'run_process', side_effect=mutate_multi), \
             self.assertRaisesRegex(ValueError, 'Destination changed during operation'):
            core.dispatch(ns2)
        self.assertFalse(p1.exists())
        self.assertEqual(p2.read_bytes(), b'M2')

    def test_rollback_continues_when_new_page_already_unlinked(self):
        pages = [(1, 'page-1.png'), (2, 'page-2.png'), (3, 'page-3.png')]
        (self.folder/'page-3.png').write_bytes(b'PNG')
        original = core.publish
        def fail_third(staged, target, force):
            if target.name.endswith('03.png'):
                (self.root/'out-02.png').unlink()
                raise OSError('Lỗi ghi trang 3')
            return original(staged, target, force)
        with patch.object(core, 'publish', side_effect=fail_third), self.assertRaises(OSError):
            core._publish_pages(self.pdf, self.output, False, self.folder, pages)
        self.assertFalse((self.root/'out-01.png').exists())
        self.assertFalse((self.root/'out-02.png').exists())

    def test_is_pdf_reads_only_header_bytes(self):
        bad = self.root/'bad.pdf'
        bad.write_bytes(b'NOTPDF')
        with patch.object(Path, 'read_bytes', side_effect=AssertionError('must not read whole PDF')):
            self.assertTrue(core._is_pdf(self.pdf))
            self.assertFalse(core._is_pdf(bad))
            self.assertFalse(core._is_pdf(self.root/'missing.pdf'))

    def test_rollback_failure_preserves_backup(self):
        p1, p2 = self.root/'out-01.png', self.root/'out-02.png'
        p1.write_bytes(b'OLD1')
        p2.write_bytes(b'OLD2')
        real_publish, real_replace = core.publish, core.os.replace
        def publish(staged, target, force):
            if target == p2:
                raise OSError('Lỗi công bố')
            return real_publish(staged, target, force)
        def replace(src, dest):
            if Path(src).name.startswith('rollback-'):
                raise OSError('Lỗi phục hồi')
            return real_replace(src, dest)
        with patch.object(core, 'publish', side_effect=publish), patch.object(core.os, 'replace', side_effect=replace):
            with self.assertRaisesRegex(ValueError, 'rollback incomplete.*backup-'):
                core._publish_pages(self.pdf, self.output, True, self.folder, self.pages)
        self.assertEqual(next(self.root.glob('out-01.png.backup-*')).read_bytes(), b'OLD1')
        self.assertEqual(p2.read_bytes(), b'OLD2')
