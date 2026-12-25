"""Focused output safety and PPTX contract tests; no network or Office app."""
import json
import errno
import importlib.util
import os
import stat
from types import SimpleNamespace
from unittest import mock
from xml.etree import ElementTree as ET
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile

ROOT = Path(__file__).resolve().parents[1]
FIXTURE_ENCODING = 'utf-8' if os.name == 'nt' else None


class LauncherTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.directory = Path(self.temp.name)
        self.output = self.directory/'sample.pptx'
        self.spec = self.directory/'input.json'
        self.data = json.loads((ROOT/'examples/portrait.pptx.json').read_text(encoding=FIXTURE_ENCODING))

    def tearDown(self): self.temp.cleanup()

    def create(self, *extra):
        self.spec.write_text(json.dumps(self.data))
        return subprocess.run([sys.executable,'-P',str(ROOT/'office.py'),'create','--format','pptx',
            '--input',str(self.spec),'--output',str(self.output),*extra], capture_output=True, text=True)

    def test_compressed_editable_output(self):
        p = self.create()
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual(json.loads(p.stdout)['output'],str(self.output))
        with zipfile.ZipFile(self.output) as z:
            self.assertIsNone(z.testzip())
            self.assertTrue(all(i.compress_type==zipfile.ZIP_DEFLATED for i in z.infolist() if not i.is_dir()))
            self.assertIn('BẢN TIN',z.read('ppt/slides/slide1.xml').decode())

    def test_existing_output_protected_and_force_works(self):
        self.output.write_bytes(b'prior file')
        if os.name == 'posix': self.output.chmod(0o640)
        p = self.create()
        self.assertNotEqual(p.returncode,0)
        self.assertEqual(self.output.read_bytes(),b'prior file')
        p = self.create('--force')
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertTrue(zipfile.is_zipfile(self.output))
        if os.name == 'posix': self.assertEqual(stat.S_IMODE(self.output.stat().st_mode),0o640)

    def test_failed_force_preserves_existing_file(self):
        self.output.write_bytes(b'prior file')
        self.data['slides'][0]['items'][0]['kind']='unsupported'
        p = self.create('--force')
        self.assertNotEqual(p.returncode,0)
        self.assertIn('unsupported kind',p.stderr)
        self.assertEqual(self.output.read_bytes(),b'prior file')
        self.assertFalse(list(self.directory.glob('.office-*')))

    def test_unknown_schema_field_rejected(self):
        self.data['unimplemented_feature']=True
        p = self.create()
        self.assertNotEqual(p.returncode,0)
        self.assertIn('unknown field',p.stderr)
        self.assertFalse(self.output.exists())

    def test_symlink_refused_even_with_force(self):
        target = self.directory/'target'
        target.write_text('keep')
        self.output.symlink_to(target)
        p = self.create('--force')
        self.assertNotEqual(p.returncode,0)
        self.assertEqual(target.read_text(),'keep')

    def test_invalid_timeout_rejected(self):
        for value in ['nan','inf','0','-1']:
            with self.subTest(value=value):
                p = self.create('--timeout',value)
                self.assertNotEqual(p.returncode,0)
                self.assertFalse(self.output.exists())


    def test_invalid_xml_strings_rejected_without_output(self):
        for field, value in [('text','a\x01b'),('text','a\ud800b'),('text','a\udc00b'),('notes','bad\x00'),('title','bad\ufffe')]:
            with self.subTest(field=field,value=ascii(value)):
                self.data = json.loads((ROOT/'examples/portrait.pptx.json').read_text(encoding=FIXTURE_ENCODING))
                if field == 'text': self.data['slides'][0]['items'][0]['text'] = value
                elif field == 'notes': self.data['slides'][0]['notes'] = value
                else: self.data[field] = value
                p = self.create()
                self.assertNotEqual(p.returncode,0,p.stdout)
                self.assertIn('prohibited by XML',p.stderr)
                self.assertFalse(self.output.exists())
                self.assertFalse(list(self.directory.glob('.office-*')))

    def test_astral_unicode_remains_valid(self):
        text = 'Tiếng Việt 日本語 😀 Ω'
        self.data['slides'][0]['items'][0]['text'] = text
        p = self.create()
        self.assertEqual(p.returncode,0,p.stderr)
        with zipfile.ZipFile(self.output) as z:
            for name in z.namelist():
                if name.endswith('.xml'): ET.fromstring(z.read(name))
            self.assertIn(text,z.read('ppt/slides/slide1.xml').decode())

    def test_slide_size_bounds(self):
        for key,size in [('width',0.5),('height',57)]:
            with self.subTest(key=key,size=size):
                self.data[key]=size
                p=self.create()
                self.assertNotEqual(p.returncode,0)
                self.assertIn('1..56 inches',p.stderr)
                self.assertFalse(self.output.exists())
                self.data[key]=10
        for size in [1,56]:
            self.data['width']=self.data['height']=size
            p=self.create()
            self.assertEqual(p.returncode,0,p.stderr)
            self.output.unlink()

    @unittest.skipUnless(os.name == 'posix','POSIX permissions')
    def test_all_new_cli_outputs_are_private(self):
        for fmt,example in [('xlsx','native/examples/budget.xlsx.json'),('docx','native/examples/brief.docx.json'),('pptx','examples/portrait.pptx.json')]:
            output=self.directory/('private.'+fmt)
            p=subprocess.run([sys.executable,'-P',str(ROOT/'office.py'),'create','--format',fmt,
                '--input',str(ROOT/example),'--output',str(output)],capture_output=True,text=True)
            self.assertEqual(p.returncode,0,p.stderr)
            self.assertEqual(stat.S_IMODE(output.stat().st_mode),0o600)

    def test_unsupported_hardlinks_fail_without_partial_output(self):
        loader=importlib.util.spec_from_file_location('office_toolkit_test',ROOT/'office.py')
        module=importlib.util.module_from_spec(loader);loader.loader.exec_module(module)
        self.spec.write_text(json.dumps(self.data))
        args=SimpleNamespace(input=str(self.spec),output=str(self.output),format='pptx',force=False,timeout=120)
        with mock.patch.object(module.os,'link',side_effect=OSError(errno.EOPNOTSUPP,'unsupported')):
            with self.assertRaisesRegex(ValueError,'hard-link support'): module.create(args)
        self.assertFalse(self.output.exists())
        self.assertFalse(list(self.directory.glob('.office-*')))


    def test_xlsx_compact_routing_and_private_receipt(self):
        self.output = self.directory/'compact.xlsx'
        p = subprocess.run([sys.executable, '-P', str(ROOT/'office.py'), 'create',
            '--format', 'xlsx', '--input', str(ROOT/'native/examples/compact.xlsx.json'),
            '--output', str(self.output)], capture_output=True, text=True)
        self.assertEqual(p.returncode, 0, p.stderr)
        receipt = json.loads(p.stdout)
        self.assertEqual(receipt['output'], str(self.output))
        self.assertEqual(receipt['backend'], 'rust_xlsxwriter')
        self.assertNotIn('.office-', p.stdout)
        self.assertNotIn('xlsx-compact', p.stdout)
        self.assertTrue(zipfile.is_zipfile(self.output))

    def test_xlsx_schema_mismatch_preserves_old_output(self):
        self.output = self.directory/'sample.xlsx'
        self.output.write_bytes(b'prior file')
        for version in [None, 0, 3, True, '2', 2.0]:
            with self.subTest(version=version):
                self.spec.write_text(json.dumps({'schema_version': version, 'sheets': []}))
                p = subprocess.run([sys.executable, '-P', str(ROOT/'office.py'), 'create',
                    '--format', 'xlsx', '--input', str(self.spec), '--output', str(self.output),
                    '--force'], capture_output=True, text=True)
                self.assertNotEqual(p.returncode, 0)
                self.assertIn('schema_version', p.stderr)
                self.assertEqual(self.output.read_bytes(), b'prior file')
                self.assertFalse(list(self.directory.glob('.office-*')))

    def test_overflowed_json_number_rejected_before_backend(self):
        loader=importlib.util.spec_from_file_location('office_toolkit_numbers',ROOT/'office.py')
        module=importlib.util.module_from_spec(loader);loader.loader.exec_module(module)
        self.spec.write_text('{"schema_version": 2, "value": 1e999}')
        args=SimpleNamespace(input=str(self.spec),output=str(self.output),format='pptx',force=False,timeout=120)
        with mock.patch.object(module.subprocess, 'run') as backend:
            with self.assertRaisesRegex(ValueError, 'finite'): module.create(args)
            backend.assert_not_called()
        self.assertFalse(self.output.exists())


if __name__ == '__main__': unittest.main()
