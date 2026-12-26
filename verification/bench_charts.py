#!/usr/bin/env python3
"""Draw the SVG charts used by README and docs/BENCHMARKS from the benchmark results.

Usage: python3 -P verification/bench_charts.py PUBLIC.json [PREFIXED_OLD.json PREFIXED_NEW.json]
PUBLIC comes from bench_public.py, the other two from bench_prefixed.py on two versions.
Writes docs/benchmarks/{summary,tasks,prefixed}-{en,vi}-{light,dark}.svg, replacing the old ones.
The version shown is the "label" of each result file, for example "0.6.0".
"""
import json
from pathlib import Path
import sys
from xml.sax.saxutils import escape

OUT = Path(__file__).resolve().parents[1] / "docs" / "benchmarks"
THEMES = {
    "light": dict(surface="#ffffff", ink="#191919", soft="#666666", line="#c2c2c2", border="#e7e7e7",
                  toolkit="#257de0", other="#f47230", good="#0aac23", bad="#dc3c3d"),
    "dark": dict(surface="#191919", ink="#efefef", soft="#9c9c9c", line="#474747", border="#303030",
                 toolkit="#338ced", other="#e76624", good="#0aac23", bad="#dc3c3d"),
}
WORDS = {
    "en": dict(
        read="Read 300 values from a sheet declared down to row 50,000",
        faster="{}× faster", memory="{}× less memory", insert="Insert a row, then check the total",
        right="Correct total", recalculated="openpyxl result is after recalculation",
        foot="Version {} · median of {} runs · Intel Core i5-12400 · invented data · openpyxl in normal mode",
        excel="Edit 3 cells among 20,001 formulas", excel_sub="Seconds, with recalculated results. Shorter is better.",
        text="Replace text in a small file", text_sub="Seconds. The toolkit also verifies the file.",
        batch="Toolkit, 1 batch", batches="Toolkit, 3 batches", recalc="openpyxl + recalculation",
        prefixed="Change a column width when the sheet XML uses a prefix", prefixed_time="Seconds. Shorter is better.",
        prefixed_memory="Memory by sheet size", prefixed_memory_sub="Peak MiB, version {}.",
        cells="{} cells, version {}", size="{} cells", s="s"),
    "vi": dict(
        read="Đọc 300 giá trị trên sheet khai vùng tới hàng 50.000",
        faster="Nhanh gấp {} lần", memory="RAM ít hơn {} lần", insert="Chèn một hàng rồi kiểm tra tổng",
        right="Tổng đúng", recalculated="Số của openpyxl là sau khi tính lại",
        foot="Bản {} · trung vị {} lượt · Intel Core i5-12400 · dữ liệu tự tạo · openpyxl ở chế độ thường",
        excel="Sửa 3 ô trong file 20.001 công thức", excel_sub="Giây, đã tính lại kết quả. Càng ngắn càng tốt.",
        text="Thay chữ trong file nhỏ", text_sub="Giây. Toolkit còn kiểm lại file sau khi sửa.",
        batch="Toolkit, 1 lô", batches="Toolkit, 3 lô", recalc="openpyxl + tính lại",
        prefixed="Đổi độ rộng cột khi XML của sheet có tiền tố", prefixed_time="Giây. Càng ngắn càng tốt.",
        prefixed_memory="RAM theo cỡ sheet", prefixed_memory_sub="Đỉnh MiB, bản {}.",
        cells="{} ô, bản {}", size="{} ô", s="giây"),
}


class Drawing:
    def __init__(self, width, height, theme, lang):
        self.size, self.c, self.lang, self.parts = (width, height), THEMES[theme], lang, []

    def number(self, value, digits=0):
        text = f"{value:,.{digits}f}"
        return text.translate(str.maketrans(",.", ".,")) if self.lang == "vi" else text

    def text(self, x, y, value, size=15, color="ink", weight=400):
        self.parts.append(f'<text x="{x}" y="{y}" font-size="{size}" font-weight="{weight}" '
                          f'fill="{self.c[color]}">{escape(value)}</text>')

    def card(self, x, y, w, h):
        self.parts.append(f'<rect x="{x + .5}" y="{y + .5}" width="{w - 1}" height="{h - 1}" rx="12" '
                          f'fill="{self.c["surface"]}" stroke="{self.c["border"]}"/>')

    def bars(self, x, y, full, rows, unit, digits, step=56):
        """rows: (label, value, color). Label above its bar, value at the tip, one zero baseline."""
        top = max(value for _, value, _ in rows)
        for i, (label, value, color) in enumerate(rows):
            at, w = y + i * step, max(full * value / top, 5)
            self.text(x, at, label, 15, "soft")
            self.parts.append(f'<path d="M{x} {at + 9}h{w - 4:.1f}q4 0 4 4v12q0 4 -4 4h-{w - 4:.1f}z" fill="{self.c[color]}"/>')
            self.parts.append(f'<path d="M{x} {at + 6}v26" stroke="{self.c["line"]}"/>')
            self.text(round(x + w + 8, 1), at + 25, f"{self.number(value, digits)} {unit}", 16, "ink", 600)

    def mark(self, x, y, ok):
        path = "M-6 0l4 5 8-9" if ok else "M-5-5l10 10M5-5l-10 10"
        self.parts.append(f'<g transform="translate({x} {y})"><circle r="13" fill="{self.c["good" if ok else "bad"]}"/>'
                          f'<path d="{path}" fill="none" stroke="#fff" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/></g>')

    def save(self, name, title):
        w, h = self.size
        (OUT / name).write_text(
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" role="img" '
            f'font-family="system-ui, -apple-system, \'Segoe UI\', \'Noto Sans\', sans-serif"><title>{escape(title)}</title>\n'
            + "\n".join(self.parts) + "\n</svg>\n", encoding="utf-8")


def summary(data, lang, theme):
    d, t, r = Drawing(960, 326, theme, lang), WORDS[lang], data["results"]
    tool, lib = r["read_stretched_toolkit"], r["read_stretched_openpyxl"]
    d.card(0, 0, 612, 290)
    d.text(28, 40, t["read"], 16, "ink", 600)
    for x, key, unit, digits, title in ((28, "seconds", t["s"], 2, t["faster"]), (322, "peak_mib", "MiB", 0, t["memory"])):
        d.text(x, 104, title.format(round(lib[key] / tool[key])), 27, "ink", 700)
        d.bars(x, 152, 166, [("Agent Office Toolkit", tool[key], "toolkit"), ("openpyxl", lib[key], "other")], unit, digits)
    total = data["checks"]["total_after_insert_row"]
    d.card(628, 0, 332, 290)
    d.text(656, 40, t["insert"], 16, "ink", 600)
    d.text(656, 104, t["right"], 27, "ink", 700)
    for y, label, value in ((152, "Agent Office Toolkit", total["toolkit"]), (208, "openpyxl", total["openpyxl_after_recalculation"])):
        d.mark(669, y + 5, value == total["expected"])
        d.text(694, y, label, 15, "soft")
        d.text(694, y + 22, d.number(value), 19, "ink", 600)
    d.text(656, 266, t["recalculated"], 14, "soft")
    d.text(4, 316, t["foot"].format(data["label"][lang], tool["runs"]), 14, "soft")
    d.save(f"summary-{lang}-{theme}.svg", t["read"])


def tasks(data, lang, theme):
    d, t, r = Drawing(960, 332, theme, lang), WORDS[lang], data["results"]
    sec = lambda key: r[key]["seconds"]
    for x, title, sub in ((0, t["excel"], t["excel_sub"]), (488, t["text"], t["text_sub"])):
        d.card(x, 0, 472, 332)
        d.text(x + 28, 40, title, 19, "ink", 700)
        d.text(x + 28, 64, sub, 15, "soft")
    d.bars(28, 110, 320, [(t["batch"], sec("edit_3_cells_one_batch"), "toolkit"),
                          (t["recalc"], sec("openpyxl_then_recalculate"), "other"),
                          (t["batches"], sec("edit_3_cells_three_batches"), "toolkit")], t["s"], 2, 72)
    top = max(sec("replace_text_docx_toolkit"), sec("replace_text_pptx_toolkit"))
    for y, name, lib, kind in ((110, "Word", "python-docx", "docx"), (220, "PowerPoint", "python-pptx", "pptx")):
        pair = [(f"{name}, Toolkit", sec(f"replace_text_{kind}_toolkit"), "toolkit"),
                (f"{name}, {lib}", sec(f"replace_text_{kind}_library"), "other")]
        d.bars(516, y, 320 * pair[0][1] / top, pair, t["s"], 2, 52)
    d.save(f"tasks-{lang}-{theme}.svg", f"{t['excel']}. {t['text']}")


def prefixed(old, new, lang, theme):
    d, t = Drawing(960, 332, theme, lang), WORDS[lang]
    case = lambda data, cells: data["results"][f"{cells}_width_prefixed"]
    shared = [c for c in old["checks"] if c in new["checks"]][-2:]
    for x, title, sub in ((0, t["prefixed"], t["prefixed_time"]),
                          (488, t["prefixed_memory"], t["prefixed_memory_sub"].format(new["label"][lang]))):
        d.card(x, 0, 472, 332)
        d.text(x + 28, 40, title, 17, "ink", 700)
        d.text(x + 28, 64, sub, 15, "soft")
    d.bars(28, 110, 320, [(t["cells"].format(d.number(int(c)), data["label"][lang]), case(data, c)["seconds"], color)
                          for c in shared for data, color in ((old, "other"), (new, "toolkit"))], t["s"], 2, 54)
    d.bars(516, 110, 320, [(t["size"].format(d.number(int(c))), case(new, c)["peak_mib"], "toolkit")
                           for c in new["checks"]][-4:], "MiB", 0, 54)
    d.save(f"prefixed-{lang}-{theme}.svg", t["prefixed"])


if __name__ == "__main__":
    result, *versions = [json.loads(Path(name).read_text(encoding="utf-8")) for name in sys.argv[1:]]
    for language in WORDS:
        for mode in THEMES:
            summary(result, language, mode)
            tasks(result, language, mode)
            if versions:
                prefixed(*versions, language, mode)
