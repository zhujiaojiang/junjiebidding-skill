# -*- coding: utf-8 -*-
"""Word 只读打开 docx，导出 PDF，并输出实际页数。"""
import sys, os, time
import win32com.client as win32
import pythoncom

src = os.path.abspath(sys.argv[1])
dst = os.path.abspath(sys.argv[2])

pythoncom.CoInitialize()
word = win32.gencache.EnsureDispatch('Word.Application')
word.Visible = False
word.DisplayAlerts = 0
doc = None
try:
    doc = word.Documents.Open(src, ReadOnly=True, AddToRecentFiles=False, Visible=False)
    doc.Repaginate()
    pages = doc.ComputeStatistics(2)  # wdStatisticPages
    print("PAGES=%d" % pages)
    t0 = time.time()
    doc.SaveAs(dst, FileFormat=17)  # wdFormatPDF
    print("EXPORT_SECONDS=%.1f" % (time.time() - t0))
finally:
    if doc is not None:
        doc.Close(SaveChanges=0)
    word.Quit()
print("DONE", dst)
