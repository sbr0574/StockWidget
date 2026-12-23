"""从 CHANGELOG.md 提取当前版本更新日志，供 GitHub Release 自动发布使用。"""

import argparse
import os
from pathlib import Path
import re
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from stockwidget.constants import APP_VERSION
from stockwidget.core.updates import is_preview


def extract_version_notes(changelog_text: str, version: str) -> str:
    """提取指定版本 `## <version>` 章节的正文，直到下一个同级标题或文件末尾。"""
    pattern = re.compile(rf"^##\s+v?{re.escape(version)}(?:\s|$).*$", re.MULTILINE)
    match = pattern.search(changelog_text)
    if match is None:
        raise ValueError(f"CHANGELOG.md 中未找到版本 {version} 的更新日志章节")
    start = match.end()
    next_heading = re.search(r"^##\s+", changelog_text[start:], re.MULTILINE)
    raw_section = changelog_text[start:start + next_heading.start()] if next_heading else changelog_text[start:]
    notes = raw_section.strip()
    if not notes:
        raise ValueError(f"CHANGELOG.md 中版本 {version} 的更新日志为空")
    if re.search(r"<details\b", notes, re.IGNORECASE):
        raise ValueError(f"CHANGELOG.md 中版本 {version} 不得包含 <details> 开发验证内容")
    return notes + "\n"


def _write_github_output(path: Path, *, version: str, tag: str, prerelease: bool) -> None:
    lines = [
        f"version={version}",
        f"tag={tag}",
        f"prerelease={'true' if prerelease else 'false'}",
    ]
    with path.open("a", encoding="utf-8") as handle:
        handle.write("\n".join(lines) + "\n")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--tag", default=os.environ.get("GITHUB_REF_NAME", ""), help="待发布标签，如 v2.3")
    parser.add_argument("--changelog", type=Path, default=ROOT / "CHANGELOG.md", help="CHANGELOG.md 路径")
    parser.add_argument("--output", type=Path, required=True, help="输出 Release 正文文件路径")
    parser.add_argument("--github-output", type=Path, default=None, help="可选的 GITHUB_OUTPUT 文件路径")
    parser.add_argument("--prerelease", action="store_true", help="将纯数字版本标记为预发布")
    args = parser.parse_args()

    expected_tag = f"v{APP_VERSION}"
    if args.tag != expected_tag:
        raise SystemExit(f"标签 {args.tag!r} 与 APP_VERSION 对应的 {expected_tag!r} 不一致")

    try:
        changelog_text = args.changelog.read_text(encoding="utf-8")
        notes = extract_version_notes(changelog_text, APP_VERSION)
    except (OSError, ValueError) as exc:
        raise SystemExit(f"提取更新日志失败：{exc}") from None

    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(notes, encoding="utf-8")

    prerelease = bool(args.prerelease or is_preview(APP_VERSION))
    if args.github_output is not None:
        _write_github_output(args.github_output, version=APP_VERSION, tag=expected_tag, prerelease=prerelease)
    print(f"已提取 {expected_tag} 更新日志（prerelease={str(prerelease).lower()}）")


if __name__ == "__main__":
    main()
