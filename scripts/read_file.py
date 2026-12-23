"""Prints everything readable in a file, with its location, so that no number is missed.
Usage: python read_file.py file.pptx   (also .xlsx, .xlsm, .docx, .pdf, .csv, .txt)"""
import sys


def pptx(path):
    from pptx import Presentation

    def walk(shapes):
        for s in shapes:
            if s.shape_type == 6:
                yield from walk(s.shapes)
            elif getattr(s, "has_chart", False) and s.has_chart:
                for p in s.chart.plots:
                    yield "CHART categories: " + " | ".join(map(str, p.categories))
                    for r in p.series:
                        yield f"CHART {r.name}: " + " | ".join(map(str, r.values))
            elif getattr(s, "has_table", False) and s.has_table:
                for r in s.table.rows:
                    yield "TABLE " + " | ".join(c.text.replace("\n", " ") for c in r.cells)
            elif s.has_text_frame and s.text_frame.text.strip():
                yield s.text_frame.text.replace("\n", " / ")
            elif s.shape_type == 13:
                yield "PICTURE: read it with your eyes, the numbers inside are not text"
    for i, sl in enumerate(Presentation(path).slides, 1):
        print(f"\n== Slide {i}")
        for t in walk(sl.shapes):
            print(t)
        if sl.has_notes_slide and sl.notes_slide.notes_text_frame.text.strip():
            print("NOTES", sl.notes_slide.notes_text_frame.text)


def xlsx(path):
    from openpyxl import load_workbook
    for ws in load_workbook(path, data_only=True).worksheets:
        print(f"\n== Sheet {ws.title} ({ws.sheet_state})")
        for row in ws.iter_rows():
            v = [f"{c.coordinate}={c.value}" for c in row if c.value is not None]
            if v:
                print(" | ".join(v))


def docx(path):
    from docx import Document
    d = Document(path)
    for p in d.paragraphs:
        if p.text.strip():
            print(p.text)
    for i, t in enumerate(d.tables, 1):
        print(f"\n== Table {i}")
        for r in t.rows:
            print(" | ".join(c.text for c in r.cells))


def pdf(path):
    from pypdf import PdfReader
    for i, p in enumerate(PdfReader(path).pages, 1):
        print(f"\n== Page {i}\n{p.extract_text()}")


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    f = sys.argv[1]; kind = f.lower().rsplit(".", 1)[-1]
    if kind in ("csv", "txt"):
        print(open(f, encoding="utf-8-sig", errors="replace").read())
    else:
        {"pptx": pptx, "xlsx": xlsx, "xlsm": xlsx, "docx": docx, "pdf": pdf}[kind](f)
