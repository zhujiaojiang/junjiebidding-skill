"""构建报告和页码表共用的输出目录规则。"""

from pathlib import Path


def report_base(docx_path: Path, report_dir: Path | None = None) -> Path:
    """返回带原文档名的报告基路径；分册子目录同名文件互不覆盖。"""
    if report_dir is not None:
        base = report_dir.expanduser().resolve() / docx_path.name
    else:
        base = docx_path
        for folder in docx_path.parents:
            if folder.name == "05_成品":
                base = folder.parent / "06_终检" / "过程文件" / docx_path.relative_to(folder)
                break
    base.parent.mkdir(parents=True, exist_ok=True)
    return base
