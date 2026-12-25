#!/usr/bin/env python3
"""Run the same three-format command interface from an agent command tool."""
import argparse
import json
from pathlib import Path
import subprocess
import sys
import zipfile

ROOT = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument('--out', required=True)
a = parser.parse_args()
out = Path(a.out).resolve()
out.mkdir(parents=True, exist_ok=True)
receipts = []
for fmt, spec in [('xlsx','native/examples/budget.xlsx.json'),
                  ('docx','native/examples/brief.docx.json'),
                  ('pptx','examples/dashboard.pptx.json')]:
    destination = out/('sample.'+fmt)
    p = subprocess.run([sys.executable,'-P',str(ROOT/'office.py'),'create','--format',fmt,
                        '--input',str(ROOT/spec),'--output',str(destination)],
                       check=True, capture_output=True, text=True, timeout=140)
    receipt = json.loads(p.stdout)
    with zipfile.ZipFile(destination) as z:
        if z.testzip() is not None: raise ValueError('Corrupt ZIP: '+str(destination))
        expected = {'xlsx':'xl/workbook.xml','docx':'word/document.xml','pptx':'ppt/presentation.xml'}[fmt]
        if expected not in z.namelist(): raise ValueError('Missing package root '+expected)
    receipts.append(receipt)
(out/'receipts.json').write_text(json.dumps(receipts, ensure_ascii=False, indent=2)+'\n')
print(json.dumps({'status':'PASS','outputs':receipts},ensure_ascii=False))
