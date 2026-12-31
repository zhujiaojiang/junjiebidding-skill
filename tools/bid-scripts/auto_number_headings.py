"""把标书标题从「手打编号」改为 Word 多级列表自动编号。
用法: python autonum.py <docx>
注意（记忆 #63）：lvl 内不加 w:pStyle / w:lvlRestart，否则 Word 保存后会清空 ilvl>=1 的编号；
编号绑定靠每个标题段的 numPr。
"""
import re, sys, copy
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def q(tag): return qn('w:'+tag)

SKIP_PAT = re.compile(r'^业绩合同')

def strip_number(text, level):
    t = text.strip()
    if level == 0:
        return re.sub(r'^[一二三四五六七八九十]+、\s*', '', t)
    if level == 1:
        return re.sub(r'^\d+、\s*', '', t)
    if level == 2:
        return re.sub(r'^\d+\.\d+\s*', '', t)
    return re.sub(r'^\d+\.\d+\.\d+\s*', '', t)

def build_abstract(num_el, abstract_id):
    a = OxmlElement('w:abstractNum'); a.set(q('abstractNumId'), str(abstract_id))
    nsid = OxmlElement('w:nsid'); nsid.set(q('val'), '1A2B3C4D'); a.append(nsid)
    mt = OxmlElement('w:multiLevelType'); mt.set(q('val'), 'multilevel'); a.append(mt)
    spec = [('chineseCounting', '%1、'), ('decimal', '%2、'), ('decimal', '%2.%3'), ('decimal', '%2.%3.%4')]
    for ilvl, (fmt, lvltext) in enumerate(spec):
        lvl = OxmlElement('w:lvl'); lvl.set(q('ilvl'), str(ilvl))
        start = OxmlElement('w:start'); start.set(q('val'), '1'); lvl.append(start)
        nf = OxmlElement('w:numFmt'); nf.set(q('val'), fmt); lvl.append(nf)
        lt = OxmlElement('w:lvlText'); lt.set(q('val'), lvltext); lvl.append(lt)
        jc = OxmlElement('w:lvlJc'); jc.set(q('val'), 'left'); lvl.append(jc)
        suff = OxmlElement('w:suff'); suff.set(q('val'), 'space'); lvl.append(suff)
        ppr = OxmlElement('w:pPr')
        ind = OxmlElement('w:ind'); ind.set(q('left'), '0'); ind.set(q('firstLine'), '0')
        ind.set(q('hanging'), '0'); ppr.append(ind); lvl.append(ppr)
        rpr = OxmlElement('w:rPr')
        rf = OxmlElement('w:rFonts')
        rf.set(q('ascii'), 'Times New Roman'); rf.set(q('hAnsi'), 'Times New Roman')
        rf.set(q('eastAsia'), '黑体'); rf.set(q('cs'), 'Times New Roman')
        rpr.append(rf)
        b = OxmlElement('w:b'); rpr.append(b)
        lvl.append(rpr)
        a.append(lvl)
    return a

def main(path):
    d = docx.Document(path)
    numbering = d.part.numbering_part.element
    exists = [int(x.get(q('abstractNumId'))) for x in numbering.findall(q('abstractNum'))]
    aid = max(exists)+1 if exists else 1
    abstract = build_abstract(numbering, aid)
    # abstractNum 必须排在所有 num 之前
    first_num = numbering.find(q('num'))
    if first_num is not None: first_num.addprevious(abstract)
    else: numbering.append(abstract)
    nums = [int(x.get(q('numId'))) for x in numbering.findall(q('num'))]
    nid = max(nums)+1 if nums else 1
    num = OxmlElement('w:num'); num.set(q('numId'), str(nid))
    ai = OxmlElement('w:abstractNumId'); ai.set(q('val'), str(aid)); num.append(ai)
    numbering.append(num)

    changed = skipped = 0
    for p in d.paragraphs:
        name = p.style.name
        if not name.startswith('Heading'):
            continue
        if not p.text.strip():
            continue
        lvl = int(name[-1]) - 1
        ppr = p._p.get_or_add_pPr()
        for old in ppr.findall(q('numPr')):
            ppr.remove(old)
        numpr = OxmlElement('w:numPr')
        ilvl = OxmlElement('w:ilvl')
        numid = OxmlElement('w:numId')
        if SKIP_PAT.match(p.text.strip()):
            numid.set(q('val'), '0')          # 0 = 不编号
            ilvl.set(q('val'), str(lvl))
            numpr.append(ilvl); numpr.append(numid)
            ppr.append(numpr); skipped += 1
            continue
        ilvl.set(q('val'), str(lvl)); numid.set(q('val'), str(nid))
        numpr.append(ilvl); numpr.append(numid)
        ppr.append(numpr)
        # 剥离手打编号
        new = strip_number(p.text, lvl)
        if new != p.text:
            for r in p.runs:
                r.text = ''
            if p.runs:
                p.runs[0].text = new
            else:
                p.add_run(new)
            changed += 1
    d.save(path)
    print(f'abstractNum={aid} numId={nid} 剥离编号={changed} 跳过(业绩标题)={skipped}')

if __name__ == '__main__':
    main(sys.argv[1])
