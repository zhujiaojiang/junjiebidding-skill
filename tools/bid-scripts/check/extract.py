# -*- coding: utf-8 -*-
"""按文档顺序导出 docx 正文（段落+表格）、页眉页脚、批注、修订，输出为便于逐字比对的文本。"""
import sys, os, io, zipfile, re
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

def iter_block_items(parent):
    from docx.document import Document as _Doc
    if isinstance(parent, _Doc):
        parent_elm = parent.element.body
    else:
        parent_elm = parent._element
    for child in parent_elm.iterchildren():
        if child.tag == qn('w:p'):
            yield Paragraph(child, parent)
        elif child.tag == qn('w:tbl'):
            yield Table(child, parent)

def para_text(p):
    return p.text

def cell_text(c):
    parts = []
    for p in c.paragraphs:
        t = p.text.strip()
        if t:
            parts.append(t)
    return ' / '.join(parts)

def dump(path, out):
    doc = Document(path)
    lines = []
    ti = 0
    pi = 0
    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            pi += 1
            t = para_text(block)
            style = block.style.name if block.style is not None else ''
            if t.strip() == '' and 'Heading' not in style and '标题' not in style:
                continue
            lines.append("[P%04d|%s] %s" % (pi, style, t))
        else:
            ti += 1
            lines.append("===== TABLE %d (rows=%d, cols=%d) =====" % (ti, len(block.rows), len(block.columns)))
            for ri, row in enumerate(block.rows):
                cells = []
                seen = set()
                for c in row.cells:
                    key = id(c._tc)
                    if key in seen:
                        continue
                    seen.add(key)
                    cells.append(cell_text(c))
                lines.append("  R%02d | %s" % (ri, " || ".join(cells)))
            lines.append("===== END TABLE %d =====" % ti)
    # 页眉页脚
    for si, sec in enumerate(doc.sections):
        for label, part in (('header', sec.header), ('footer', sec.footer),
                            ('first_header', sec.first_page_header), ('first_footer', sec.first_page_footer),
                            ('even_header', sec.even_page_header), ('even_footer', sec.even_page_footer)):
            try:
                txt = " | ".join(p.text for p in part.paragraphs if p.text.strip())
                for tb in part.tables:
                    for row in tb.rows:
                        txt += " | " + " || ".join(c.text.strip() for c in row.cells)
                if txt.strip():
                    lines.append("[SEC%d %s] %s" % (si, label, txt))
            except Exception as e:
                pass
    with io.open(out, 'w', encoding='utf-8') as f:
        f.write("\n".join(lines))
    print("WROTE", out, "paras+tables lines:", len(lines))

def dump_zip_parts(path, out):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    rep = []
    rep.append("### FILE: %s" % path)
    rep.append("### size=%.1fMB, parts=%d" % (os.path.getsize(path)/1048576.0, len(names)))
    for n in names:
        if n.endswith('.xml') or n.endswith('.rels') or n.endswith('.png') or n.endswith('.jpeg') or n.endswith('.jpg') or n.endswith('.pdf') or n.endswith('.emf') or n.endswith('.wmf'):
            pass
    # 批注
    for n in names:
        if n.startswith('word/comments'):
            data = z.read(n).decode('utf-8', 'ignore')
            txts = re.findall(r'<w:t[^>]*>(.*?)</w:t>', data, re.S)
            rep.append("### %s : %s" % (n, " ".join(txts)[:4000]))
    # 水印/文本框/域
    for n in names:
        if n in ('word/header1.xml',) or n.startswith('word/header') or n.startswith('word/footer'):
            data = z.read(n).decode('utf-8', 'ignore')
            txts = re.findall(r'<w:t[^>]*>(.*?)</w:t>', data, re.S)
            if txts:
                rep.append("### %s : %s" % (n, " ".join(txts)))
    # 修订
    if 'word/document.xml' in names:
        d = z.read('word/document.xml').decode('utf-8', 'ignore')
        rep.append("### 修订标记 w:ins=%d w:del=%d commentReference=%d" % (
            len(re.findall(r'<w:ins ', d)), len(re.findall(r'<w:del ', d)), len(re.findall(r'commentReference', d))))
        rep.append("### 域代码 instrText=%d" % len(re.findall(r'<w:instrText', d)))
        for m in re.findall(r'<w:instrText[^>]*>(.*?)</w:instrText>', d, re.S)[:40]:
            rep.append("      FIELD: %s" % m.strip())
        # 图片数
        rep.append("### 内嵌图 drawing=%d pict=%d" % (len(re.findall(r'<w:drawing', d)), len(re.findall(r'<w:pict', d))))
    # media 列表
    media = [n for n in names if n.startswith('word/media/')]
    rep.append("### media files=%d" % len(media))
    with io.open(out, 'w', encoding='utf-8') as f:
        f.write("\n".join(rep))
    print("WROTE", out)

if __name__ == '__main__':
    cmd = sys.argv[1]
    if cmd == 'dump':
        dump(sys.argv[2], sys.argv[3])
    elif cmd == 'zip':
        dump_zip_parts(sys.argv[2], sys.argv[3])
