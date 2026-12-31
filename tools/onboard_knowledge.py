"""Zero-copy knowledge base onboarding & readiness checker for junjiebidding-skill.

Usage:
  # Scan an existing messy folder without copying files (recommended for large libraries):
  python tools/onboard_knowledge.py --source "D:/我的公司资料" --mode index-only

  # Or classify and copy files into knowledge/<category>/:
  python tools/onboard_knowledge.py --source "D:/我的公司资料" --mode copy

  # Check readiness of knowledge/ before starting a bid:
  python tools/onboard_knowledge.py --check
"""

from __future__ import annotations

import argparse
import json
import shutil
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
KNOWLEDGE_DIR = ROOT / "knowledge"
LOCAL_INDEX_MD = KNOWLEDGE_DIR / "LOCAL_INDEX.md"
LOCAL_INDEX_JSON = KNOWLEDGE_DIR / "local_index.json"

IGNORED_NAMES = {"Thumbs.db", ".DS_Store", "README.md", ".gitkeep", "LOCAL_INDEX.md", "local_index.json"}
IGNORED_DIRS = {".git", "__pycache__", "node_modules", ".venv", "venv", "temp", "dist"}

# Order matters: more specific rules come first.
CATEGORY_RULES: list[tuple[str, str, tuple[str, ...]]] = [
    ("pricing", "当期报价表", ("报价", "价格表", "目录价", "pricing", "price", "quote")),
    (
        "company-qualifications",
        "公司与人员资质",
        ("营业执照", "执照", "体系", "iso", "cmmi", "itss", "认证", "资质", "荣誉", "许可证", "社保", "审计", "财务", "纳税", "信用", "简历", "职称", "人员", "证书", "pmp", "qualification", "license"),
    ),
    (
        "cases",
        "历史合同与案例",
        ("合同", "业绩", "验收", "发票", "中标通知", "案例", "case", "contract"),
    ),
    (
        "products",
        "产品能力与检测报告",
        ("产品", "白皮书", "手册", "说明书", "规格", "参数表", "功能清单", "检测报告", "测试报告", "截图", "架构图", "product", "manual", "datasheet", "whitepaper"),
    ),
    (
        "standards",
        "法规与标准原文",
        ("标准", "法规", "办法", "条例", "指南", "规范", "gb", "ydt", "jrt", "iso/", "standard", "regulation"),
    ),
    (
        "templates",
        "版式母本与封面模板",
        ("模板", "母本", "封面", "封套", "背脊", "页眉", "logo", "template"),
    ),
    (
        "historical-bids",
        "历史标书与参数参考",
        ("标书", "应标", "投标", "响应文件", "招标文件", "采购文件", "询比", "比选", "评分", "rfp", "tender", "bid"),
    ),
]

CATEGORY_LABELS: dict[str, str] = {key: label for key, label, _ in CATEGORY_RULES}
CATEGORY_LABELS["uncategorized"] = "待人工归类"

COLD_START_KEYS = ["company-qualifications", "products", "pricing", "cases"]


def classify_file(path: Path, source_root: Path) -> str:
    try:
        rel = path.relative_to(source_root)
    except ValueError:
        rel = path
    searchable = str(rel).lower()
    for key, _, keywords in CATEGORY_RULES:
        if any(kw.lower() in searchable for kw in keywords):
            return key
    return "uncategorized"


def iter_source_files(source_root: Path) -> list[Path]:
    if source_root.is_file():
        return [source_root]
    results: list[Path] = []
    for p in source_root.rglob("*"):
        if not p.is_file():
            continue
        if any(part in IGNORED_DIRS for part in p.parts):
            continue
        if p.name in IGNORED_NAMES or p.name.startswith("~$"):
            continue
        results.append(p)
    return sorted(results, key=lambda x: str(x).lower())


def human_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.1f} MB"


def safe_copy_file(src: Path, dest_dir: Path) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    target = dest_dir / src.name
    if not target.exists():
        shutil.copy2(src, target)
        return target
    stem, suffix = src.stem, src.suffix
    idx = 2
    while True:
        candidate = dest_dir / f"{stem}_{idx}{suffix}"
        if not candidate.exists():
            shutil.copy2(src, candidate)
            return candidate
        idx += 1


def write_local_index(source_root: Path, mode: str, entries: list[dict]) -> None:
    KNOWLEDGE_DIR.mkdir(parents=True, exist_ok=True)
    counts: dict[str, int] = {}
    for e in entries:
        counts[e["category"]] = counts.get(e["category"], 0) + 1

    payload = {
        "schema_version": 1,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "source_root": str(source_root),
        "mode": mode,
        "total_files": len(entries),
        "counts": counts,
        "entries": entries,
    }
    LOCAL_INDEX_JSON.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = [
        "# 本地知识库检索索引（LOCAL_INDEX.md）",
        "",
        "> 本文件由 `tools/onboard_knowledge.py` 自动生成，已被 `.gitignore` 忽略，**严禁提交到公开仓库**。",
        "",
        f"- **来源目录**：`{source_root}`",
        f"- **迁移模式**：`{mode}`（{'零拷贝原地引用' if mode == 'index-only' else '已分类复制到 knowledge/'}）",
        f"- **生成时间**：{payload['generated_at']}",
        f"- **索引文件总数**：{len(entries)}",
        "",
        "## 分类统计",
        "",
        "| 分类目录 | 说明 | 文件数 |",
        "|---|---|---:|",
    ]
    for key in [k for k, _, _ in CATEGORY_RULES] + ["uncategorized"]:
        lines.append(f"| `{key}` | {CATEGORY_LABELS[key]} | {counts.get(key, 0)} |")

    lines.extend(["", "## 文件明细", "", "| 序号 | 分类 | 文件名 | 大小 | 实际路径 |", "|---:|---|---|---:|---|"])
    for idx, e in enumerate(entries, start=1):
        lines.append(
            f"| {idx} | {CATEGORY_LABELS[e['category']]} | {e['name']} | {human_size(e['size_bytes'])} | `{e['path']}` |"
        )
    LOCAL_INDEX_MD.write_text("\n".join(lines) + "\n", encoding="utf-8")


def run_onboard(source: Path, mode: str) -> int:
    source_root = source.expanduser().resolve()
    if not source_root.exists():
        print(f"错误：源路径不存在：{source_root}")
        return 1
    files = iter_source_files(source_root)
    if not files:
        print(f"提示：在 {source_root} 中未扫描到可用文件。")
        return 0

    entries: list[dict] = []
    for src in files:
        category = classify_file(src, source_root)
        actual_path = src
        if mode == "copy":
            target_dir = KNOWLEDGE_DIR / (category if category != "uncategorized" else "uncategorized")
            actual_path = safe_copy_file(src, target_dir)
        entries.append(
            {
                "name": src.name,
                "category": category,
                "size_bytes": src.stat().st_size,
                "path": str(actual_path),
            }
        )

    write_local_index(source_root, mode, entries)

    print(f"已完成知识库建索引：{len(entries)} 个文件（模式：{mode}）")
    print(f"  - Markdown 索引：{LOCAL_INDEX_MD}")
    print(f"  - JSON 索引    ：{LOCAL_INDEX_JSON}")
    print("\n分类汇总：")
    counts: dict[str, int] = {}
    for e in entries:
        counts[e["category"]] = counts.get(e["category"], 0) + 1
    for key in [k for k, _, _ in CATEGORY_RULES] + ["uncategorized"]:
        c = counts.get(key, 0)
        if c or key in COLD_START_KEYS:
            print(f"  - {CATEGORY_LABELS[key]} ({key}): {c} 个文件")
    return 0


def run_check() -> int:
    print("=== knowledge/ 知识库冷启动就绪检查 ===")
    dir_counts: dict[str, int] = {}
    for key, label, _ in CATEGORY_RULES:
        d = KNOWLEDGE_DIR / key
        cnt = 0
        if d.is_dir():
            cnt = sum(1 for p in d.rglob("*") if p.is_file() and p.name not in IGNORED_NAMES and not p.name.startswith("~$"))
        dir_counts[key] = cnt

    index_counts: dict[str, int] = {}
    has_index = LOCAL_INDEX_JSON.is_file()
    if has_index:
        try:
            data = json.loads(LOCAL_INDEX_JSON.read_text(encoding="utf-8"))
            index_counts = data.get("counts", {})
            print(f"已检测到零拷贝索引：{LOCAL_INDEX_MD.name}（来源：{data.get('source_root')}，共 {data.get('total_files', 0)} 个文件）")
        except Exception as exc:
            print(f"警告：读取 {LOCAL_INDEX_JSON.name} 失败：{exc}")
    else:
        print("未检测到 LOCAL_INDEX.md（如已有外部资料目录，可运行 --source <目录> --mode index-only 一键接入）")

    print("\n核心槽位状态：")
    ready_core = 0
    for key, label, _ in CATEGORY_RULES:
        total = dir_counts.get(key, 0) + index_counts.get(key, 0)
        mark = "[OK]" if total > 0 else ("[缺]" if key in COLD_START_KEYS else "[选]")
        if key in COLD_START_KEYS and total > 0:
            ready_core += 1
        print(f"  {mark} {label} ({key}): 目录 {dir_counts.get(key, 0)} / 索引 {index_counts.get(key, 0)}")

    print(f"\n冷启动必需项已就绪：{ready_core}/{len(COLD_START_KEYS)}")
    if ready_core < len(COLD_START_KEYS):
        print("建议：先准备公司营业执照/资质、主力产品资料、当期报价表和 2-3 份历史合同，放入 knowledge/ 或用 --source 零拷贝接入。")
    return 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="零拷贝知识库迁移与冷启动检查工具")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--source", type=Path, help="现有公司/产品/合同/历史标书文件夹路径")
    group.add_argument("--check", action="store_true", help="检查 knowledge/ 与本地索引就绪状态")
    parser.add_argument(
        "--mode",
        choices=("index-only", "copy"),
        default="index-only",
        help="index-only（默认，零拷贝仅建索引）或 copy（分类复制到 knowledge/）",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.check:
        return run_check()
    return run_onboard(args.source, args.mode)


if __name__ == "__main__":
    raise SystemExit(main())
