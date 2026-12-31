"""Package junjiebidding-skill into a standalone ZIP ready for Skill marketplaces.

Layout satisfies marketplaces requiring SKILL.md at the ZIP root
(e.g., QwenWork / Tencent WorkBuddy / SkillHub):
  SKILL.md
  主路由.md
  流程总览.md
  1.招标参数.md ~ 6.评标视角自查.md
  references/
  templates/
  scripts/   (tools/bid-scripts/* + tools/onboard_knowledge.py)
"""

from __future__ import annotations

import argparse
import re
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = ROOT / "skills" / "bidding"
BID_SCRIPTS_DIR = ROOT / "tools" / "bid-scripts"
ONBOARD_SCRIPT = ROOT / "tools" / "onboard_knowledge.py"
DEFAULT_VERSION = "v1.1.0"


def rewrite_paths_for_bundle(text: str) -> str:
    text = text.replace("tools/bid-scripts/", "scripts/")
    text = text.replace("tools/onboard_knowledge.py", "scripts/onboard_knowledge.py")
    return text


def validate_zip(zip_path: Path) -> None:
    with zipfile.ZipFile(zip_path, "r") as zf:
        names = zf.namelist()
        if "SKILL.md" not in names:
            raise RuntimeError("ZIP 根目录缺少 SKILL.md")
        content = zf.read("SKILL.md").decode("utf-8")
        if not content.startswith("---"):
            raise RuntimeError("SKILL.md 缺少 YAML frontmatter")
        fm = content.split("---", 2)[1]
        required_keys = [
            "name",
            "version",
            "display_name",
            "display_name_en",
            "description",
            "description_zh",
            "description_en",
        ]
        for key in required_keys:
            if not re.search(rf"^{key}:\s*\S+", fm, re.M):
                raise RuntimeError(f"SKILL.md frontmatter 缺少 {key} 字段")
        print(f"ZIP 校验通过：{zip_path.name}（frontmatter {len(required_keys)} 字段齐全）")
        print(f"  - 文件数：{len(names)}")
        print(f"  - 体积  ：{zip_path.stat().st_size / 1024:.1f} KB")
        print(f"  - 路径  ：{zip_path}")


def build_bundle(output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        # 1. Flatten skills/bidding/ into ZIP root
        for path in sorted(SKILL_DIR.rglob("*")):
            if not path.is_file() or "__pycache__" in path.parts:
                continue
            arcname = path.relative_to(SKILL_DIR).as_posix()
            if path.suffix.lower() == ".md":
                data = rewrite_paths_for_bundle(path.read_text(encoding="utf-8")).encode("utf-8")
                zf.writestr(arcname, data)
            else:
                zf.write(path, arcname)

        # 2. Bundle self-contained scripts/
        for path in sorted(BID_SCRIPTS_DIR.rglob("*")):
            if not path.is_file() or "__pycache__" in path.parts or ".bak" in path.name:
                continue
            arcname = f"scripts/{path.relative_to(BID_SCRIPTS_DIR).as_posix()}"
            zf.write(path, arcname)

        if ONBOARD_SCRIPT.is_file():
            zf.write(ONBOARD_SCRIPT, "scripts/onboard_knowledge.py")

    validate_zip(output_path)
    return output_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Build marketplace-ready Skill ZIP package.")
    parser.add_argument("--version", default=DEFAULT_VERSION, help="Version tag for output filename.")
    parser.add_argument("--output", type=Path, default=None, help="Optional explicit output ZIP path.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    out = args.output or (ROOT / "dist" / f"junjiebidding-skill-{args.version}.zip")
    build_bundle(out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
