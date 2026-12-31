"""Zero-dependency repository health & privacy audit for junjiebidding-skill.

Checks:
1. Python syntax compilation for all scripts under tools/bid-scripts/
2. State enum contract consistency between bid_contract.json and templates
3. Markdown relative links & skill/script path reachability (no dead links)
4. Generic privacy/path regex audit (plus optional local --blocklist-file)
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "tools" / "bid-scripts"
SKILL_DIR = ROOT / "skills" / "bidding"

# Skip scanning this script itself so regex definitions do not trigger false positives.
SELF_REL = Path("tools/check_repo_health.py")

SENSITIVE_PATTERNS: list[tuple[str, str]] = [
    ("local_abs_path", r"(?:[A-Za-z]:[/\\]Users[/\\][^/\\\s`'\"<>]+|/Users/[^/\s`'\"<>]+/Desktop)"),
    ("api_secret", r"(?:sk-[A-Za-z0-9]{16,}|bk_live_[A-Za-z0-9]+|ghp_[A-Za-z0-9]{20,})"),
    ("personal_email", r"[A-Za-z0-9._%+-]+@(?:qq|163|126|gmail|foxmail)\.com"),
    ("phone_like", r"(?<!\d)1[3-9]\d{9}(?!\d)"),
    ("credit_code", r"(?<!\d)91\d{16}(?!\d)"),
    ("id_card_like", r"(?<!\d)[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?!\d)"),
]

PHONE_ALLOWLIST = {"13800000000", "13900000000", "13812345678"}


def load_custom_blocklist(path: Path | None) -> list[tuple[str, str]]:
    if path is None:
        return []
    if not path.is_file():
        raise FileNotFoundError(f"blocklist file not found: {path}")
    patterns: list[tuple[str, str]] = []
    for idx, raw in enumerate(path.read_text(encoding="utf-8-sig").splitlines(), start=1):
        entry = raw.strip()
        if not entry or entry.startswith("#"):
            continue
        patterns.append((f"custom_blocklist:{idx}", entry))
    return patterns


def check_python_syntax() -> list[str]:
    errors: list[str] = []
    py_files = sorted((ROOT / "tools").rglob("*.py"))
    for p in py_files:
        if "__pycache__" in p.parts:
            continue
        try:
            source = p.read_text(encoding="utf-8-sig")
            compile(source, str(p), "exec")
        except Exception as exc:
            errors.append(f"{p.relative_to(ROOT)}: {exc}")
    print(f"[1/4] Python syntax: {len(py_files)} files checked, {len(errors)} error(s)")
    return errors


def check_contract_consistency() -> list[str]:
    errors: list[str] = []
    contract_path = SCRIPTS_DIR / "bid_contract.json"
    if not contract_path.is_file():
        return ["missing tools/bid-scripts/bid_contract.json"]
    contract = json.loads(contract_path.read_text(encoding="utf-8"))
    pairs = [
        ("material", "材料缺口清单.md"),
        ("mandatory", "强制条款追踪表.md"),
    ]
    for key, filename in pairs:
        tpl = SKILL_DIR / "templates" / filename
        if not tpl.is_file():
            errors.append(f"missing template: {tpl.relative_to(ROOT)}")
            continue
        text = tpl.read_text(encoding="utf-8")
        line = next((x for x in text.splitlines() if x.startswith("状态可选：")), None)
        if not line:
            errors.append(f"{tpl.relative_to(ROOT)}: missing '状态可选：' line")
            continue
        actual = set(re.findall(r"`([^`]+)`", line))
        expected = set(contract[key])
        if actual != expected:
            errors.append(f"{tpl.relative_to(ROOT)}: enum mismatch actual={sorted(actual)} expected={sorted(expected)}")
    print(f"[2/4] Contract enums: {len(pairs)} templates checked, {len(errors)} error(s)")
    return errors


def check_markdown_links() -> list[str]:
    errors: list[str] = []
    md_files = sorted(ROOT.rglob("*.md"))
    link_re = re.compile(r"\[[^\]]*\]\(([^)]+)\)")
    backtick_re = re.compile(r"`((?:references|templates|tools/bid-scripts|skills/bidding)/[^`\s*<>{}]+)`")
    checked = 0

    for md in md_files:
        if ".git" in md.parts or "temp" in md.parts:
            continue
        text = md.read_text(encoding="utf-8")
        rel_md = md.relative_to(ROOT)

        for match in link_re.findall(text):
            raw_target = match.split("#", 1)[0].strip()
            if not raw_target or re.match(r"^[a-zA-Z]+://", raw_target) or any(ch in raw_target for ch in "<>{}*"):
                continue
            target = raw_target.strip("<>")
            checked += 1
            if not (md.parent / target).exists() and not (ROOT / target).exists():
                errors.append(f"{rel_md}: broken link -> {target}")

        for ref in backtick_re.findall(text):
            cleaned = ref.rstrip(".,;:、。，；：)")
            if any(ch in cleaned for ch in "<>{}*"):
                continue
            checked += 1
            candidates = [
                md.parent / cleaned,
                SKILL_DIR / cleaned,
                ROOT / cleaned,
            ]
            if not any(c.exists() for c in candidates):
                errors.append(f"{rel_md}: unresolved path ref -> {cleaned}")

    print(f"[3/4] Markdown links/refs: {checked} checked across {len(md_files)} files, {len(errors)} error(s)")
    return errors


def check_desensitization(custom_patterns: list[tuple[str, str]]) -> list[str]:
    errors: list[str] = []
    exts = {".md", ".py", ".json", ".txt", ".yml", ".yaml", ".gitignore"}
    patterns = [*SENSITIVE_PATTERNS, *custom_patterns]
    files_scanned = 0
    for path in sorted(ROOT.rglob("*")):
        if not path.is_file():
            continue
        if ".git" in path.parts or "__pycache__" in path.parts or "temp" in path.parts:
            continue
        rel = path.relative_to(ROOT)
        if rel == SELF_REL:
            continue
        if path.suffix not in exts and path.name != ".gitignore":
            continue
        files_scanned += 1
        try:
            lines = path.read_text(encoding="utf-8-sig").splitlines()
        except Exception as exc:
            errors.append(f"{rel}: failed to read ({exc})")
            continue
        for lineno, line in enumerate(lines, start=1):
            for label, pattern in patterns:
                for m in re.finditer(pattern, line):
                    hit = m.group(0)
                    if label == "phone_like" and hit in PHONE_ALLOWLIST:
                        continue
                    errors.append(f"{rel}:{lineno} [{label}] -> {hit!r}")
    extra = f" (+{len(custom_patterns)} custom)" if custom_patterns else ""
    print(f"[4/4] Privacy/path audit: {files_scanned} files scanned{extra}, {len(errors)} hit(s)")
    return errors


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Check junjiebidding-skill repository health and privacy.")
    parser.add_argument(
        "--blocklist-file",
        type=Path,
        default=None,
        help="Optional local text file with one private term or regex per line (lines starting with # are ignored).",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    custom_patterns = load_custom_blocklist(args.blocklist_file)
    all_errors: list[str] = []
    all_errors.extend(check_python_syntax())
    all_errors.extend(check_contract_consistency())
    all_errors.extend(check_markdown_links())
    all_errors.extend(check_desensitization(custom_patterns))
    if all_errors:
        print("\nFAILED:")
        for err in all_errors:
            print(f"  - {err}")
        return 1
    print("\nALL CHECKS PASSED (0 errors, 0 sensitive hits).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
