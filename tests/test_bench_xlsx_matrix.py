"""Kiểm tra bộ đo, không cần khởi động LibreOffice hay systemd."""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from verification import bench_xlsx_matrix as matrix


class MatrixTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.manifest = self.root / "plan.json"
        self.source = self.root / "fixture.xlsx"
        self.source.write_bytes(b"fixture")
        batch = dict(schema_version=1, operations=[dict(op="set_cells")], checks=[{}])
        self.case = dict(name="sample", source=self.source.name,
                         sha256=matrix.digest(self.source), batches=[batch, batch])

    def test_inputs_checked_before_run(self):
        for changes in ({"name": "../out"}, {"sha256": "bad"}, {"batches": []}, {}):
            with self.subTest(changes=changes), self.assertRaises(ValueError):
                self.manifest.write_text(json.dumps([dict(self.case, **changes)] if changes else [self.case] * 2))
                matrix.prepare(self.manifest)

    def test_next_batch_reads_previous_output_and_requires_calc(self):
        self.manifest.write_text(json.dumps([self.case]))
        case = matrix.prepare(self.manifest)[0][0]
        sources = []
        def run(dest, command, timeout):
            self.assertEqual(list(dest.iterdir()), [])
            sources.append(Path(command[command.index("--input") + 1]))
            log = dict(receipt=dict(verification=dict(ok=True, checks=1, formula_cells=2),
                                    metrics=dict(recalculated=len(sources) == 1), phase_elapsed_ms={}),
                       io=dict(write_bytes=10))
            (dest / "stdout.log").write_text(json.dumps(log))
            return dict(pass_memory=True, elapsed_seconds=1, peak_rss_bytes=10, peak_cgroup_bytes=12)

        folder = self.root / "out"
        with patch.object(matrix.measure, "run", run), self.assertRaisesRegex(ValueError, "tính lại"):
            matrix.run_case(case, folder)
        self.assertEqual(sources, [self.source, folder / "0" / "output.xlsx"])

    def test_stops_after_failed_cap(self):
        self.manifest.write_text(json.dumps([self.case]))
        case = matrix.prepare(self.manifest)[0][0]
        with patch.object(matrix.measure, "run", return_value={"pass_memory": False}) as run:
            self.assertFalse(matrix.run_case(case, self.root / "failed")["ok"])
        run.assert_called_once()
