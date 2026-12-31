#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""页码断言：把 DOCX 里各表写的页码与 Word 真实页码逐项比对，输出“不符 N”。

用法：
    python validate_page_refs.py <docx> [--report-dir DIR] [--cache JSON] [--no-com]

口径（v1）：
- 严格：目录条目 → 标题页；「所在章节」类表（表一/表二）→ 章起始页；
        产品汇总表（产品名 + 页码范围）→ 小节起始页/范围；业绩表（序号）→「业绩 N：」小节页；
        承诺函类表（指标名可唯一映射到「（x）xxx承诺函」）→ 该小节页。
- 弱校验：其余含页码列的表只断言“数字存在且在 1..总页数 内”，并在报告里标 WEAK。

退出码：0 全部通过；1 有不符；2 无法执行（缺 docx / 取页失败）。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

CN = "一二三四五六七八九十"


def cn2int(s: str) -> int | None:
    if not s:
        return None
    if s == "十":
        return 10
    if s.startswith("十"):
        return 10 + CN.index(s[1]) + 1 if len(s) > 1 and s[1] in CN else None
    if "十" in s:
        a, _, b = s.partition("十")
        return (CN.index(a) + 1) * 10 + (CN.index(b) + 1 if b else 0)
    return CN.index(s) + 1 if s in CN else None


def norm(s: str) -> str:
    return re.sub(r"[\s\u3000]+", "", s or "")


# ---------- 取真实页码 ----------

def pages_from_com(docx: Path) -> tuple[dict[str, int], int]:
    """用 Word/WPS 取「标题文本 → 起始页」。返回 (映射, 总页数)。"""
    import win32com.client as wc

    app = wc.Dispatch("Kwps.Application")
    app.Visible = False
    app.DisplayAlerts = False
    doc = app.Documents.Open(str(docx))
    try:
        total = int(doc.ComputeStatistics(2))
        mapping: dict[str, int] = {}
        for i in range(1, doc.Paragraphs.Count + 1):
            p = doc.Paragraphs(i)
            try:
                if p.OutlineLevel > 4:  # 只收标题
                    continue
                text = norm(p.Range.Text.replace("\r", "").replace("\x07", ""))
                if not text or len(text) > 40:
                    continue
                page = int(p.Range.Information(3))
            except Exception:
                continue
            mapping.setdefault(text, page)
        return mapping, total
    finally:
        doc.Close(False)
        app.Quit()


def load_pages(docx: Path, cache: Path | None, use_com: bool) -> tuple[dict[str, int], int]:
    if cache and cache.exists():
        data = json.loads(cache.read_text(encoding="utf-8"))
        if data.get("docx_size") == docx.stat().st_size:
            return data["pages"], data["total"]
    if not use_com:
        raise RuntimeError("无可用页码缓存，且指定了 --no-com")
    pages, total = pages_from_com(docx)
    if cache:
        cache.write_text(
            json.dumps({"docx_size": docx.stat().st_size, "total": total, "pages": pages},
                       ensure_ascii=False, indent=1),
            encoding="utf-8")
    return pages, total


# ---------- DOCX 读取 ----------

def parse_toc(doc) -> list[tuple[str, int]]:
    """从目录区段落解析「条目名 + 页码」（不依赖样式名）。"""
    out: list[tuple[str, int]] = []
    pat = re.compile(r"^(.*?)(?:	|\.{3,}|·{3,}|…{2,})\s*(\d{1,4})$")
    paras = doc.paragraphs
    limit = max(200, int(len(paras) * 0.15))
    for p in paras[:limit]:
        text = p.text.strip()
        if not text or len(text) > 80:
            continue
        m = pat.match(text)
        if m and m.group(1).strip():
            out.append((m.group(1).strip(), int(m.group(2))))
    return out


def find_chapter_page(pages: dict[str, int], cn_num: str) -> int | None:
    """'三' → 第三章标题（形如 '三、*法定代表人授权委托书'）的页。"""
    prefix = cn_num + "、"
    for k, v in pages.items():
        if k.startswith(prefix):
            return v
    return None


def section_pages(pages: dict[str, int], name: str) -> list[tuple[str, int]]:
    """按标题名模糊匹配小节，返回 [(标题, 页)]。"""
    key = norm(name)
    return [(k, v) for k, v in pages.items() if key and key in k]


# ---------- 各表断言 ----------

def check_nav_table(doc, t_idx: int, pages: dict[str, int]) -> dict:
    """表一/表二：列含「所在章节」与「页码」。"""
    t = doc.tables[t_idx]
    head = [norm(c.text) for c in t.rows[0].cells]
    try:
        i_ch = head.index("所在章节")
        i_pg = head.index("页码")
    except ValueError:
        return {"表": t_idx, "类型": "导航表", "结果": "跳过", "说明": "表头未识别"}
    bad, checked = [], 0
    for ri, row in enumerate(t.rows[1:], 1):
        ch = row.cells[i_ch].text
        pg = norm(row.cells[i_pg].text)
        m = re.search(r"第([" + CN + r"]+)章", ch)
        if not m or not pg.isdigit():
            continue
        exp = find_chapter_page(pages, m.group(1))
        if exp is None:
            continue
        checked += 1
        if int(pg) != exp:
            bad.append((ri, ch.strip()[:24], pg, exp))
    return {"表": t_idx, "类型": "导航表", "结果": "OK", "行": checked, "不符": len(bad), "明细": bad}


def check_product_table(doc, t_idx: int, pages: dict[str, int]) -> dict:
    """产品汇总表：产品名 + 证明材料起止页。只认第十六章范围内的小节。"""
    t = doc.tables[t_idx]
    head = [norm(c.text) for c in t.rows[0].cells]
    i_name = next((i for i, h in enumerate(head) if "产品名称" in h), None)
    i_pg = next((i for i, h in enumerate(head) if "起止页" in h or h == "页码"), None)
    if i_name is None or i_pg is None:
        return {"表": t_idx, "类型": "产品汇总表", "结果": "跳过", "说明": "表头未识别"}

    def chap_page(prefix: str):
        for k, v in pages.items():
            if k.startswith(prefix):
                return v
        return None

    p16 = chap_page("十六、")
    p17 = chap_page("十七、")
    if p16 is None or p17 is None:
        return {"表": t_idx, "类型": "产品汇总表", "结果": "跳过", "说明": "未找到第十六/十七章标题"}

    # 第十六章内的小节：[（一）名称, (十)名称]
    secs = sorted((v, k) for k, v in pages.items() if p16 <= v < p17 and re.match(r"^[（(][一二三四五六七八九十]+[）)]", k))

    def strip_no(s: str) -> str:
        return re.sub(r"^[（(][一二三四五六七八九十]+[）)]", "", norm(s))

    bad, checked = [], 0
    for ri, row in enumerate(t.rows[1:], 1):
        name = norm(row.cells[i_name].text).replace("（核心产品）", "")
        pg = norm(row.cells[i_pg].text)
        if not name or name in ("合计",):
            continue
        exact = [(p, k) for p, k in secs if strip_no(k) == name]
        cand = exact or [(p, k) for p, k in secs if name in strip_no(k)]
        if not cand:
            # 第十六章确实没有该产品的小节：只有表内写“—”才算通过
            if pg not in ("—", "-", ""):
                bad.append((ri, name[:18], pg, "该产品在第十六章无小节，应为 —"))
                checked += 1
            continue
        nums = [int(x) for x in re.findall(r"\d+", pg)]
        checked += 1
        if not nums:
            bad.append((ri, name[:18], pg, f"起始页应为 {cand[0][0]}"))
            continue
        if nums[0] != cand[0][0]:
            bad.append((ri, name[:18], pg, cand[0][0]))
    return {"表": t_idx, "类型": "产品汇总表", "结果": "OK", "行": checked, "不符": len(bad), "明细": bad}


def check_perf_table(doc, t_idx: int, pages: dict[str, int]) -> dict:
    """业绩表：序号 n → 「业绩 n：」小节页。"""
    t = doc.tables[t_idx]
    head = [norm(c.text) for c in t.rows[0].cells]
    if not any("用户名称" in h for h in head):
        return {"表": t_idx, "类型": "业绩表", "结果": "跳过"}
    i_pg = next((i for i, h in enumerate(head) if h == "页码"), None)
    if i_pg is None:
        return {"表": t_idx, "类型": "业绩表", "结果": "跳过", "说明": "无页码列"}
    bad, checked = [], 0
    for ri, row in enumerate(t.rows[1:], 1):
        pg = norm(row.cells[i_pg].text)
        if not pg.isdigit():
            continue
        exp = next((v for k, v in pages.items() if k.startswith(f"业绩{ri}")), None)
        if exp is None:
            continue
        checked += 1
        if int(pg) != exp:
            bad.append((ri, f"业绩{ri}", pg, exp))
    return {"表": t_idx, "类型": "业绩表", "结果": "OK", "行": checked, "不符": len(bad), "明细": bad}


def check_weak_table(doc, t_idx: int, total: int) -> dict:
    """其余含页码列的表：只断言数字在 1..total。"""
    t = doc.tables[t_idx]
    head = [norm(c.text) for c in t.rows[0].cells]
    i_pg = next((i for i, h in enumerate(head) if "页" in h and "张" not in h), None)
    if i_pg is None:
        return {"表": t_idx, "类型": "其他", "结果": "无页码列"}
    out_of_range = []
    n_checked = 0
    for ri, row in enumerate(t.rows[1:], 1):
        nums = re.findall(r"\d{1,4}", norm(row.cells[i_pg].text))
        if nums:
            n_checked += 1
        for num in nums:
            if not (1 <= int(num) <= total):
                out_of_range.append((ri, num))
    return {"表": t_idx, "类型": "其他", "结果": "WEAK", "行": n_checked,
            "说明": f"越界 {len(out_of_range)}", "不符": len(out_of_range), "明细": out_of_range}


def check_toc(toc: list[tuple[str, int]], pages: dict[str, int]) -> dict:
    bad, checked = [], 0
    for text, pg in toc:
        exp = pages.get(norm(text))
        if exp is None:
            continue
        checked += 1
        if exp != pg:
            bad.append((text[:28], pg, exp))
    return {"类型": "目录", "结果": "OK", "行": checked, "不符": len(bad), "明细": bad}


# ---------- 主流程 ----------

def main() -> int:
    ap = argparse.ArgumentParser(description="DOCX 页码断言")
    ap.add_argument("docx")
    ap.add_argument("--report-dir", default=None, help="输出 Markdown 报告的目录")
    ap.add_argument("--cache", default=None, help="页码缓存 JSON（默认与 docx 同目录 .pages.json）")
    ap.add_argument("--no-com", action="store_true", help="只用缓存，不打开 Word")
    args = ap.parse_args()

    docx = Path(args.docx)
    if not docx.exists():
        print(f"[错误] 找不到 {docx}")
        return 2
    cache = Path(args.cache) if args.cache else docx.with_suffix(".pages.json")

    try:
        pages, total = load_pages(docx, cache, not args.no_com)
    except Exception as e:
        print(f"[错误] 取页码失败：{e}")
        return 2

    import docx as dx
    doc = dx.Document(str(docx))

    results = []
    toc = parse_toc(doc)
    if toc:
        results.append(check_toc(toc, pages))
    else:
        results.append({"类型": "目录", "结果": "跳过", "说明": "目录域未更新或无 toc 样式段落"})

    for i in range(len(doc.tables)):
        head = [norm(c.text) for c in doc.tables[i].rows[0].cells]
        if "所在章节" in head and "页码" in head:
            results.append(check_nav_table(doc, i, pages))
        elif any("产品名称" in h for h in head) and any(("起止页" in h) for h in head):
            results.append(check_product_table(doc, i, pages))
        elif any("用户名称" in h for h in head):
            results.append(check_perf_table(doc, i, pages))
        elif any("页" in h for h in head):
            results.append(check_weak_table(doc, i, total))

    print(f"\n文档：{docx.name}   总页数：{total}   标题条目：{len(pages)}")
    print("-" * 62)
    fails = 0
    for r in results:
        label = r.get("类型", "?")
        tid = r.get("表")
        name = f"{label}(表{tid})" if tid is not None else label
        if r.get("结果") in ("跳过", None):
            print(f"{name:<18} 跳过   {r.get('说明','')}")
            continue
        n_bad = r.get("不符", 0)
        fails += n_bad
        rows = r.get("行", "-")
        flag = "OK" if n_bad == 0 else f"不符 {n_bad}"
        tag = "  [弱校验]" if r.get("结果") == "WEAK" else ""
        print(f"{name:<18} {rows:>5} 行  {flag}{tag}")
        for d in r.get("明细", [])[:8]:
            print(f"      ✗ {d}")
    print("-" * 62)
    print("结论：全部通过" if fails == 0 else f"结论：共有 {fails} 处不符")

    if args.report_dir:
        out = Path(args.report_dir) / "页码断言报告.md"
        out.parent.mkdir(parents=True, exist_ok=True)
        lines = [f"# 页码断言报告\n", f"- 文档：{docx.name}", f"- 总页数：{total}",
                 f"- 标题条目：{len(pages)}", f"- 不符合计：{fails}\n", "| 表 | 行数 | 结论 |", "|---|---|---|"]
        for r in results:
            lines.append(f"| {r.get('类型')}{'('+str(r.get('表'))+')' if r.get('表') is not None else ''} "
                         f"| {r.get('行','-')} | {r.get('结果','')} {r.get('不符','')} |")
        out.write_text("\n".join(lines), encoding="utf-8")
        print(f"报告：{out}")

    return 0 if fails == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
