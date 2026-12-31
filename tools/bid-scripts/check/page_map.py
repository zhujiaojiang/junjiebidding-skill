# -*- coding: utf-8 -*-
"""用 Word 逐段取实际页码，输出 段落文本 -> 页码 映射，并列出所有表格所在页。"""
import sys, io, os
import win32com.client as win32
import pythoncom

src = os.path.abspath(sys.argv[1])
out = sys.argv[2]

pythoncom.CoInitialize()
word = win32.gencache.EnsureDispatch('Word.Application')
word.Visible = False
word.DisplayAlerts = 0
doc = None
lines = []
try:
    doc = word.Documents.Open(src, ReadOnly=True, AddToRecentFiles=False, Visible=False)
    doc.Repaginate()
    n = doc.Paragraphs.Count
    for i in range(1, n + 1):
        p = doc.Paragraphs(i)
        rng = p.Range
        txt = rng.Text.strip().replace("\r", "").replace("\x07", "")
        pg = rng.Information(3)  # wdActiveEndPageNumber
        if not txt:
            continue
        lines.append("[pg%03d] %s" % (pg, txt[:200]))
    lines.append("===== TABLES =====")
    for ti in range(1, doc.Tables.Count + 1):
        t = doc.Tables(ti)
        pg0 = t.Range.Information(3)
        try:
            endpg = t.Range.Characters(t.Range.Characters.Count).Information(3)
        except Exception:
            endpg = pg0
        first = t.Cell(1, 1).Range.Text.strip().replace("\r", "").replace("\x07", "")
        lines.append("[table%02d] pg %d-%d | first cell: %s" % (ti, pg0, endpg, first[:60]))
    lines.append("TOTAL PAGES=%s" % doc.ComputeStatistics(2))
finally:
    if doc is not None:
        doc.Close(SaveChanges=0)
    word.Quit()
with io.open(out, 'w', encoding='utf-8') as f:
    f.write("\n".join(lines))
print("WROTE", out, len(lines))
