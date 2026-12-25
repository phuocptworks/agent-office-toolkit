"""Ca âm bảo vệ file và vòng đời tiến trình của CLI chỉnh sửa."""

import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import unittest
from unittest import mock
import zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import core
from editing.package import inspect_package, require_safe


class CoreTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.directory = Path(self.temp.name)
        self.source = self.directory / "input.docx"
        self.package()
        self.spec = self.directory / "edit.json"
        self.spec.write_text(
            json.dumps(
                {"schema_version": 1, "operations": [{"op": "replace_text", "find": "old", "replace": "new"}]}
            )
        )
        self.output = self.directory / "output.docx"

    def tearDown(self):
        self.temp.cleanup()

    def package(self, extra=None):
        with zipfile.ZipFile(self.source, "w") as z:
            for key, value in {
                "[Content_Types].xml": "<Types/>",
                "_rels/.rels": "<Relationships/>",
                "word/document.xml": "<document/>",
                **(extra or {}),
            }.items():
                z.writestr(key, value)

    def args(self, **kwargs):
        return argparse.Namespace(
            command="edit",
            input=str(self.source),
            spec=str(self.spec),
            output=str(self.output),
            force=False,
            timeout=5,
            **kwargs,
        )

    def test_safe_and_unsafe_packages(self):
        self.assertTrue(inspect_package(self.source)["safe_to_edit"])
        for extra in [
            {"../escape.xml": "<x/>"},
            {"word/vbaProject.bin": b"code"},
            {
                "word/document.xml": "<document><instrText>D</instrText><instrText>DEAUTO remote</instrText></document>"
            },
            {"word/document.xml": "<!DOCTYPE x><x/>"},
            {"ppt/slides/slide1.xml": "<timing/>"},
            {"xl/pivotTables/pivotTable1.xml": "<x/>"},
            {
                "word/_rels/x.rels": '<Relationships><Relationship TargetMode="External" Type="oleObject"/></Relationships>'
            },
        ]:
            with self.subTest(extra=extra):
                self.package(extra)
                with self.assertRaises(ValueError):
                    require_safe(self.source)

    def test_active_and_inactive_protection(self):
        for tag, attrs in [
            ("sheetProtection", ""),
            ("sheetProtection", 'sheet="0"'),
            ("workbookProtection", ""),
            ("workbookProtection", 'lockStructure="false" lockWindows="0"'),
            ("documentProtection", 'enforcement="off"'),
        ]:
            self.package({"word/document.xml": "<document><" + tag + " " + attrs + "/></document>"})
            self.assertTrue(require_safe(self.source)["safe_to_edit"])
        for tag, attrs in [
            ("sheetProtection", 'sheet="1"'),
            ("sheetProtection", 'sheet="unexpected"'),
            ("workbookProtection", 'lockStructure="true"'),
            ("workbookProtection", 'lockRevision="1"'),
            ("documentProtection", 'enforcement="on"'),
            ("modifyVerifier", ""),
        ]:
            self.package({"word/document.xml": "<document><" + tag + " " + attrs + "/></document>"})
            with self.assertRaisesRegex(ValueError, "protection"):
                require_safe(self.source)

    def test_alias_symlink_and_same_paths_rejected(self):
        for alias in ["hardlink", "symlink"]:
            with self.subTest(alias=alias):
                if alias == "hardlink":
                    os.link(self.source, self.output)
                else:
                    self.output.symlink_to(self.source)
                with self.assertRaises(ValueError):
                    core.check_output(self.source, self.output, True, ".docx")
                self.output.unlink()
        with self.assertRaises(ValueError):
            core.check_output(self.source, self.source, True, ".docx")

    def test_spec_alias_rejected_before_backend(self):
        os.link(self.spec, self.output)
        args = self.args()
        args.force = True
        with mock.patch.object(core, "run_process") as run:
            with self.assertRaisesRegex(ValueError, "different files"):
                core.dispatch(args)
            run.assert_not_called()

    def test_empty_unknown_duplicate_nonfinite_specs(self):
        for spec in [
            {"schema_version": 1, "operations": []},
            {"schema_version": True, "operations": [{"op": "x"}]},
            {"schema_version": 1, "operations": [{"op": "x"}], "other": 1},
        ]:
            with self.assertRaises(ValueError):
                core.validate_spec(spec)
        for text in ['{"a":1,"a":2}', '{"value":1e999}', '{"value":NaN}']:
            self.spec.write_text(text)
            with self.assertRaises(ValueError):
                core.read_json(self.spec)

    def test_mid_batch_error_no_publication(self):
        self.output.write_bytes(b"old")
        args = self.args()
        args.force = True
        with mock.patch.object(core, "run_process", side_effect=ValueError("operation 2 invalid")):
            with self.assertRaises(ValueError):
                core.dispatch(args)
        self.assertEqual(self.output.read_bytes(), b"old")
        self.assertFalse(list(self.directory.glob(".office-*")))
        self.assertFalse(list(self.directory.glob("*.backup-*")))

    def test_verification_failure_no_publish(self):
        stage_dir = self.directory / ".office-test"
        stage_dir.mkdir(mode=0o700)
        source = stage_dir / "source.docx"
        source.write_bytes(self.source.read_bytes())
        staged = stage_dir / "result.docx"

        class Backend:
            def edit(_, source, staged, spec):
                staged.write_bytes(b"incomplete")
                return {}

            def verify(*_):
                return {"ok": False}

        with (
            mock.patch.object(core, "module", return_value=Backend()),
            mock.patch.object(core, "require_safe"),
        ):
            with self.assertRaisesRegex(ValueError, "Verification failed"):
                core.worker({"action": "edit", "source": str(source), "staged": str(staged), "spec": {}})

    def test_force_backup_and_private_output(self):
        self.output.write_bytes(b"old")
        staged = self.directory / "staged"
        staged.write_bytes(b"new")
        backup = core.publish(staged, self.output, True)
        self.assertEqual(Path(backup).read_bytes(), b"old")
        self.assertEqual(self.output.read_bytes(), b"new")
        self.assertEqual(Path(backup).stat().st_mode & 0o777, 0o600)

    def test_exclusive_publish_race(self):
        staged = self.directory / "staged"
        staged.write_bytes(b"new")
        self.output.write_bytes(b"keep")
        with self.assertRaises(ValueError):
            core.publish(staged, self.output)
        self.assertEqual(self.output.read_bytes(), b"keep")

    def test_force_race_preserves_new_or_changed_destination(self):
        for existed in [False, True]:
            if existed:
                self.output.write_bytes(b"old")
            elif self.output.exists():
                self.output.unlink()
            args = self.args()
            args.force = True

            def race(*_, **__):
                self.output.write_bytes(b"concurrent writer")
                return "{}"

            with mock.patch.object(core, "run_process", side_effect=race):
                with self.assertRaisesRegex(ValueError, "Destination changed"):
                    core.dispatch(args)
            self.assertEqual(self.output.read_bytes(), b"concurrent writer")
            self.assertFalse(list(self.directory.glob("*.backup-*")))

    def test_internal_worker_rejects_arbitrary_output(self):
        with self.assertRaisesRegex(ValueError, "private staging"):
            core.worker(
                {"action": "edit", "source": str(self.source), "staged": str(self.output), "spec": {}}
            )
        self.assertFalse(self.output.exists())

    @unittest.skipUnless(os.name == "posix", "process groups require POSIX")
    def test_long_batch_timeout_kills_descendant(self):
        marker = self.directory / "descendant"
        child = (
            "import time; from pathlib import Path; time.sleep(0.6); Path("
            + repr(str(marker))
            + ').write_text("leak")'
        )
        command = [
            sys.executable,
            "-P",
            "-c",
            "import subprocess,time; subprocess.Popen(["
            + repr(sys.executable)
            + ',"-P","-c",'
            + repr(child)
            + "]); time.sleep(30)",
        ]
        with self.assertRaises(subprocess.TimeoutExpired):
            core.run_process(command, 0.15)
        time.sleep(0.7)
        self.assertFalse(marker.exists())

    def test_errors_are_json_without_traceback(self):
        p = subprocess.run(
            [
                sys.executable,
                "-P",
                str(ROOT / "office.py"),
                "edit",
                "--input",
                str(self.source),
                "--spec",
                str(self.spec),
                "--output",
                str(self.output),
                "--timeout",
                "0",
            ],
            capture_output=True,
            text=True,
        )
        self.assertNotEqual(p.returncode, 0)
        self.assertFalse(json.loads(p.stderr)["ok"])
        self.assertNotIn("Traceback", p.stderr)


class EditCliTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.directory = Path(self.temp.name)
        self.source = self.directory / "source.docx"
        self.output = self.directory / "result.docx"
        self.spec = self.directory / "spec.json"
        p = subprocess.run(
            [
                sys.executable,
                "-P",
                str(ROOT / "office.py"),
                "create",
                "--format",
                "docx",
                "--input",
                str(ROOT / "native/examples/brief.docx.json"),
                "--output",
                str(self.source),
            ],
            capture_output=True,
            text=True,
        )
        self.assertEqual(p.returncode, 0, p.stderr)
        import zipfile
        from xml.etree import ElementTree as ET

        with zipfile.ZipFile(self.source) as z:
            root = ET.fromstring(z.read("word/document.xml"))
            self.text = next(
                n.text
                for n in root.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t")
                if n.text
            )
        self.digest = core.fingerprint(self.source)

    def tearDown(self):
        self.temp.cleanup()

    def run_edit(self, operations, *extra):
        self.spec.write_text(json.dumps({"schema_version": 1, "operations": operations, "checks": []}))
        return subprocess.run(
            [
                sys.executable,
                "-P",
                str(ROOT / "office.py"),
                "edit",
                "--input",
                str(self.source),
                "--spec",
                str(self.spec),
                "--output",
                str(self.output),
                *extra,
            ],
            capture_output=True,
            text=True,
        )

    def test_edit_verify_and_force_backup(self):
        p = self.run_edit([{"op": "replace_text", "find": self.text, "replace": "Đã kiểm tra"}])
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertTrue(json.loads(p.stdout)["verification"]["valid"])
        self.assertEqual(core.fingerprint(self.source), self.digest)
        old = self.output.read_bytes()
        p = self.run_edit([{"op": "replace_text", "find": self.text, "replace": "Đã sửa lại"}], "--force")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(Path(json.loads(p.stdout)["backup"]).read_bytes(), old)

    def test_summary_omits_document_text(self):
        p = subprocess.run(
            [
                sys.executable,
                "-P",
                str(ROOT / "office.py"),
                "inspect",
                "--input",
                str(self.source),
                "--summary",
            ],
            capture_output=True,
            text=True,
        )
        self.assertEqual(p.returncode, 0, p.stderr)
        report = json.loads(p.stdout)
        self.assertGreater(report["content"]["paragraphs"], 0)
        self.assertNotIn(self.text, p.stdout)

    def test_real_mid_batch_failure_preserves_destination(self):
        self.output.write_bytes(b"keep destination")
        p = self.run_edit(
            [{"op": "replace_text", "find": self.text, "replace": "temporary"}, {"op": "unknown_operation"}],
            "--force",
        )
        self.assertNotEqual(p.returncode, 0)
        self.assertEqual(self.output.read_bytes(), b"keep destination")
        self.assertEqual(core.fingerprint(self.source), self.digest)
        self.assertFalse(list(self.directory.glob(".office-*")))

    def test_long_batch_timeout_no_publication(self):
        operations = [
            {
                "op": "replace_text",
                "find": self.text if i % 2 == 0 else "replacement",
                "replace": "replacement" if i % 2 == 0 else self.text,
            }
            for i in range(10000)
        ]
        p = self.run_edit(operations, "--timeout", "0.03")
        self.assertNotEqual(p.returncode, 0)
        self.assertFalse(self.output.exists())
        self.assertEqual(core.fingerprint(self.source), self.digest)
        self.assertFalse(list(self.directory.glob(".office-*")))


if __name__ == "__main__":
    unittest.main()
