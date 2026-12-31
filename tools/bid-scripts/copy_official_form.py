"""按唯一标题迁移官方 DOCX 段表，填入已确认的数据，另存新文件。"""

from __future__ import annotations

import argparse
import json
import re
from copy import deepcopy
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn
from docx.shared import Cm
from docx.table import Table
from docx.text.paragraph import Paragraph


def w(name):
    return qn("w:" + name)


def text(node):
    return "".join(t.text or "" for t in node.iter(w("t")))


def unique(nodes, title):
    key = " ".join(title.split())
    hits = [p for p in nodes if p.tag == w("p") and " ".join(text(p).split()) == key]
    if not key or len(hits) != 1:
        raise ValueError(f"段落锚点应唯一，实际命中 {len(hits)} 处：{title!r}")
    return hits[0]


def extract(source, after, before):
    body = source.element.body
    start = body.index(unique(body, after)) + 1
    end = body.index(unique(body, before)) if before else len(body)
    blocks = list(body)[start:end]
    if blocks and blocks[-1].tag == w("sectPr"):
        blocks.pop()
    # 不把下一节的页面设置、页眉页脚带进目标。只排除末尾纯分节段。
    if blocks and blocks[-1].find("w:pPr/w:sectPr", nsmap) is not None:
        if all(c.tag == w("pPr") for c in blocks[-1]):
            blocks.pop()
    if not blocks or any(b.tag not in (w("p"), w("tbl")) for b in blocks):
        raise ValueError("源区间为空、顺序错误或包含非段表对象，请核对边界")
    part = OxmlElement("w:body")
    for b in blocks:
        part.append(deepcopy(b))
    return part


def check_supported(part):
    # 未迁移的关系、编号或域可能静默指向目标文档中的另一对象。
    unsupported = {w(n) for n in (
        "sectPr drawing pict object hyperlink fldChar fldSimple instrText sdt ins del "
        "moveFrom moveTo footnoteReference endnoteReference commentReference "
        "commentRangeStart commentRangeEnd altChunk"
    ).split()}
    rel_ns = "{" + nsmap["r"] + "}"
    for e in part.iter():
        if e.tag in unsupported or any(a.startswith(rel_ns) for a in e.attrib):
            raise ValueError(f"存在跨文档依赖 {e.tag}，请改填官方副本")
        if e.tag == w("numId") and e.get(w("val")) != "0":
            raise ValueError("选区含自动编号，请改填官方副本或将编号标题作为区间边界")


def remap_styles(part, source, target):
    """同类型同名样式映射到目标 ID；缺失样式连同继承关系按需引入。"""
    src = {s.style_id: s for s in source.styles}
    ids = {s.style_id for s in target.styles}
    names = {}
    for s in target.styles:
        names.setdefault((s.type, s.name.casefold()), []).append(s.style_id)
    mapped = {}
    refs = {w(n) for n in ("pStyle", "rStyle", "tblStyle", "basedOn", "next", "link")}

    def rewrite(root):
        for ref in root.iter(*refs):
            sid = ref.get(w("val"))
            if sid not in src:
                raise ValueError(f"原件缺少样式定义：{sid}")
            if sid not in mapped:
                style = src[sid]
                key = (style.type, style.name.casefold())
                matches = names.get(key, [])
                if len(matches) > 1:
                    raise ValueError(f"目标存在多个同名样式：{style.name}")
                if matches:
                    mapped[sid] = matches[0]
                else:
                    new = "Official" + sid
                    while new in ids:
                        new += "_"
                    ids.add(new)
                    mapped[sid] = new
                    names[key] = [new]
                    clone = deepcopy(style.element)
                    check_supported(clone)
                    clone.set(w("styleId"), new)
                    clone.attrib.pop(w("default"), None)
                    rewrite(clone)
                    target.styles.element.append(clone)
            ref.set(w("val"), mapped[sid])

    rewrite(part)


def fill_fields(part, fields):
    """先在原文定位，再逆序写入；只改命中的 w:t，不清段、不跨制表符或换行。"""
    if not fields:
        return
    for field in fields:
        if not field["old"] or re.search(r"[\r\n\t]", field["old"] + field["new"]):
            raise ValueError("填值只支持单段非空定位文本及单行替换值")
    edits = {}
    counts = [0] * len(fields)
    for p in part.iter(w("p")):
        spans, pieces, pos = [], [], 0
        for node in p.iter(w("t"), w("br"), w("tab"), w("cr")):
            value = (node.text or "") if node.tag == w("t") else "\n"
            if value:
                spans.append((pos, pos + len(value), node))
                pieces.append(value)
                pos += len(value)
        original = "".join(pieces)
        for i, field in enumerate(fields):
            old, new = field["old"], field["new"]
            for hit in re.finditer(re.escape(old), original):
                counts[i] += 1
                edits.setdefault(p, []).append((hit.start(), hit.end(), new, spans))
    for i, field in enumerate(fields):
        if not counts[i] or counts[i] != field.get("count", 1):
            raise ValueError(f"第 {i+1} 个字段命中 {counts[i]} 处，与预期不符")
    for changes in edits.values():
        limit = None
        for start, end, value, spans in sorted(changes, key=lambda x: x[0], reverse=True):
            if limit is not None and end > limit:
                raise ValueError("填值区间重叠")
            limit = start
            hits = [(a, b, t) for a, b, t in spans if a < end and b > start]
            # 方括号与下划线可能分属不同 run，填值应落在原下划线上。
            dest = hits[0][2]
            for _, _, t in hits:
                u = t.getparent().find("w:rPr/w:u", nsmap)
                if u is not None and u.get(w("val")) not in ("none", "0", "false"):
                    dest = t
                    break
            for a, _, t in hits:
                s = t.text
                t.text = s[:max(0, start-a)] + (value if t is dest else "") + s[end-a:]
                t.set(qn("xml:space"), "preserve")


def fill_cells(part, target, cells):
    tables = [Table(t, target) for t in part if t.tag == w("tbl")]
    for entry in cells:
        ti, ri, ci = (entry[k] for k in ("table", "row", "column"))
        if min(ti, ri, ci) < 1:
            raise ValueError("表、行、列从 1 计数")
        row = tables[ti-1].rows[ri-1]
        if row.grid_cols_before or row.grid_cols_after:
            raise ValueError("行含省略单元格，请在副本中核对列位置")
        cell = row.cells[ci-1]
        if (len(cell.paragraphs) != 1 or cell.tables or cell.text.strip()
                or cell._tc.grid_span != 1 or cell._tc.vMerge is not None):
            raise ValueError(f"仅可填普通空白格：表 {ti} 行 {ri} 列 {ci}")
        p = cell.paragraphs[0]
        run = next((r for r in p.runs if r.underline), None)
        if run is None:
            run = p.runs[0] if p.runs else p.add_run()
        for r in p.runs:
            if any(n.tag not in (w("t"), w("rPr")) for n in r._r):
                raise ValueError("空白格含非文本内容")
            r.text = entry["value"] if r._r is run._r else ""


def prepare_photos(part, photos, base):
    pending = []
    for item in photos:
        label = unique(part, item["label"])
        frame = label.getnext()
        token = item["frame"]
        if not token.strip() or frame is None or frame.tag != w("p") or not item["images"]:
            raise ValueError("标签下须有独立照片占位段，并提供对应图片")
        shapes = list(frame.iter(w("drawing"), w("pict")))
        if shapes:
            if any(token not in text(shape) for shape in shapes):
                raise ValueError("照片段含未确认图形")
            if any(not any(a in shapes for a in t.iterancestors())
                   for t in frame.iter(w("t")) if (t.text or "").strip()):
                raise ValueError("照片段含其他文字，请在副本中原位替换")
        elif text(frame).strip() != token:
            raise ValueError("独立照片占位文字不匹配")
        for r in list(frame.findall(w("r"))):
            if any(n.tag not in (w("rPr"), w("t"), w("drawing"), w("pict"),
                                 "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent")
                   for n in r):
                raise ValueError("照片占位段含非照片内容")
            frame.remove(r)
        if text(frame).strip() or item["width_cm"] <= 0:
            raise ValueError("照片框结构或宽度不适用")
        pending.append((label, frame, [base / f for f in item["images"]], Cm(item["width_cm"])))
    return pending


def copy_form(args):
    source, target = Document(args.source), Document(args.target)
    anchor = unique(target.element.body, args.anchor)
    part = extract(source, args.after, args.before)
    data = json.loads(args.data.read_text(encoding="utf-8-sig")) if args.data else {}
    if set(data) - {"fields", "photos", "cells"}:
        raise ValueError("填报数据只接受 fields、photos、cells")
    photos = prepare_photos(part, data.get("photos", []), args.data.parent if args.data else None)
    check_supported(part)
    remap_styles(part, source, target)
    fill_fields(part, data.get("fields", []))
    fill_cells(part, target, data.get("cells", []))
    floats = list(part.iter(w("tblpPr")))
    if floats and not args.floating:
        raise ValueError(f"发现 {len(floats)} 张浮动表格，核对原件后指定 --floating inline 或 keep")
    if args.floating == "inline":
        for pos in floats:
            pos.getparent().remove(pos)
    # 目录书签由目标重排生成；其他书签或跨界引用不盲搬。
    for mark in list(part.iter(w("bookmarkStart"))):
        if mark.get(w("name"), "").startswith("_Toc"):
            ends = [e for e in part.iter(w("bookmarkEnd")) if e.get(w("id")) == mark.get(w("id"))]
            if len(ends) == 1:
                for e in (mark, ends[0]):
                    e.getparent().remove(e)
    if any(True for _ in part.iter(w("bookmarkStart"), w("bookmarkEnd"))):
        raise ValueError("选区含自定义或跨界书签，请改填官方副本")
    blocks = list(part)
    for block in blocks:
        anchor.addnext(block)
        anchor = block
    # 两端接缝都检查；只消除手动分页与显式段前分页的叠加。
    for block in [*blocks, blocks[-1].getnext()]:
        if block is None or block.tag != w("p") or block.getprevious().tag != w("p"):
            continue
        fmt = Paragraph(block, target).paragraph_format
        if fmt.page_break_before:
            last = list(block.getprevious().iter(w("t"), w("br"), w("tab"), w("drawing")))
            if last and last[-1].tag == w("br") and last[-1].get(w("type")) == "page":
                fmt.page_break_before = False
    for label, frame, images, width in photos:
        Paragraph(label, target).paragraph_format.keep_with_next = True
        for path in images:
            Paragraph(frame, target).add_run().add_picture(str(path), width=width)
    buf = BytesIO()
    target.save(buf)
    buf.seek(0)
    Document(buf)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with args.output.open("xb") as f:
        f.write(buf.getvalue())
    print(f"已迁移 {len(blocks)} 个段表块，浮动表格 {len(floats)} 张，照片位 {len(photos)} 处。请据终版 PDF 复核 01d。")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="官方 DOCX 原件")
    parser.add_argument("target", type=Path, help="含唯一正式标题的目标 DOCX")
    parser.add_argument("--after", required=True, help="源起始段（不含）")
    parser.add_argument("--before", help="源截止段（不含），省略取至文末")
    parser.add_argument("--anchor", required=True, help="目标标题，保留并在其后插入")
    parser.add_argument("--data", type=Path, help="填报数据 JSON")
    parser.add_argument("--floating", choices=("inline", "keep"), help="浮动表格改嵌入或保留")
    parser.add_argument("--output", type=Path, required=True, help="新 DOCX，禁止覆盖")
    args = parser.parse_args()
    try:
        copy_form(args)
    except (ValueError, KeyError, IndexError, TypeError, OSError) as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()
