"""Generate synthetic workbooks from constants only. No input files."""
from datetime import datetime
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
from openpyxl import Workbook
from openpyxl.comments import Comment

ROOT = Path(__file__).parent
DAY = datetime(2026, 12, 1)
REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def save(book, name):
    book.properties.creator = "Fixture"
    book.properties.created = DAY
    tmp = BytesIO()
    book.save(tmp)
    with ZipFile(tmp) as src:
        parts = {k: src.read(k) for k in src.namelist()}
    if name == "sample-wl":
        rel = "xl/worksheets/_rels/sheet1.xml.rels"
        parts[rel] = parts[rel].replace(b"</Relationships>", b"""
        <Relationship Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
        Target="../threadedComments/threadedComment1.xml" Id="thread"/>
        </Relationships>""")
        parts["xl/threadedComments/threadedComment1.xml"] = b"""
        <ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
          <threadedComment ref="I5"><text>Box: 7 &amp; bBox=3</text></threadedComment>
          <threadedComment ref="I5"><text>lBox; 4</text></threadedComment>
        </ThreadedComments>"""
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
            b"</Types>", b'<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/></Types>')
    if name == "sample-dist":
        sheet = "xl/worksheets/sheet1.xml"
        parts[sheet] = parts[sheet].replace(b"</worksheet>", b"""<hyperlinks>
          <hyperlink ref="B2:B4" location="https://example.invalid/tasks/5/jobs/42"/>
          </hyperlinks></worksheet>""")
    with ZipFile(ROOT / f"{name}.xlsx", "w") as dst:
        for k, data in parts.items():
            dst.writestr(ZipInfo(k), data, compress_type=ZIP_DEFLATED)


wl = Workbook()
wl.remove(wl.active)
for name in ("Alpha", "Beta", "My.Linh", "Sample", "Dormant"):
    ws = wl.create_sheet(name)
    reviewer = name == "My.Linh"
    task = "DPM_A_TEST" + ("_REW" if reviewer else "")
    ws["I1"] = "January" if name == "Dormant" else "December"
    ws["E2"], ws["G2"], ws["I2"] = "MH", task, 2
    ws["E4"] = "Job"
    for col, day in enumerate((1, 2, 3), 9):
        ws.cell(4, col, datetime(2025 if day == 1 else 2026, 9, day))
    ws["B5"], ws["E5"], ws["F5"] = task, "Case_1\n(0-9)", 43 if reviewer else 42
    ws["I5"], ws["J5"] = 10, 0
    ws["I5"].comment = Comment("BBOX: 999" if name == "Alpha" else "BBox: 14", "Test")
    ws["J5"].comment = Comment("Box: 10000", "Test")
    ws["B6"], ws["B7"] = "START_FRAME", "END_FRAME"
    ws["I6"], ws["I7"] = 0, 9
save(wl, "sample-wl")

rw = Workbook()
ws = rw.active
ws.title = "Review"
ws.append(["DATE", "TASK", "JOB(URL)", "TOTAL FRAME", "WORKING FRAME START", "WORKING FRAME END",
           "", "INSPECTOR", "WORKER", "", "", "", "", "", "#IMAGE", "WORKING TIME", "ISSUE FRAME",
           "ISSUE BBOX", "PANGYO FEEDBACK FRAME", "PANGYO FEEDBACK BBOX", "", "DATE OF SECONDARY REVIEW"])
for worker in ("Alpha", "Beta"):
    ws.append([DAY, None, "https://example.invalid/tasks/5/jobs/42", 10, 0, 9, None, "My.Linh", worker,
               None, None, None, None, None, 10, 1, 2, 3, 1, 1, None, DAY])
    ws.append([None] * 14 + [14, None, 999])
    ws.append([None] * 14 + [900])
save(rw, "sample-rw")

dist = Workbook()
ws = dist.active
ws.title = "DPM"
ws.append(["TASK NAME", "JOB URL", "FRAME", "NAME", "INSPECTION"])
ws.append(["Case_1", None, "9-0", "Alpha(0-9)", "My.Linh"])
ws.append([None, None, None, "Beta", "THUY"])
ws.append([None, None, "10~19", "Other"])
ws.append(["Case_2", "https://example.invalid/tasks/6/jobs/42", "200-299", "Gamma"])
ws.merge_cells("A2:A4")
ws.merge_cells("C2:C3")
save(dist, "sample-dist")
