"""从 CHANGELOG.md 里摘出当前版本的更新说明，写成 Release 说明文件。

用法（CI 与本地通用）:
    python build/release_notes.py [输出文件]

默认输出 release/RELEASE_NOTES.md；版本号取自 detect/__init__.py。
找不到对应版本小节时退化为一行提示，不让发版流程失败。
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from detect import __version__, __repo_url__     # noqa: E402


def extract(changelog: str, version: str) -> str | None:
    """取出 '## vX.Y.Z…' 开头的小节正文（不含该标题行本身）。"""
    pat = re.compile(
        rf"^##\s*v{re.escape(version)}\b[^\n]*\n(.*?)(?=^##\s|\Z)",
        re.S | re.M,
    )
    m = pat.search(changelog)
    if not m:
        return None
    body = m.group(1)
    # 去掉小节之间分隔用的 "---"
    return re.sub(r"^\s*---\s*$", "", body, flags=re.M).strip()


def build_notes(version: str, body: str | None) -> str:
    tag = f"v{version}"
    head = f"## 本次更新（{tag}）\n\n"
    if not body:
        body = "详见仓库中的 `CHANGELOG.md`。"
    tail = (
        "\n\n---\n"
        f"- **完整更新日志**：[`CHANGELOG.md`]({__repo_url__}/blob/main/CHANGELOG.md)\n"
        f"- **版本变更对比**：{__repo_url__}/commits/main\n"
    )
    return head + body + tail


def main(argv: list[str]) -> int:
    out = Path(argv[1]) if len(argv) > 1 else ROOT / "release" / "RELEASE_NOTES.md"
    cl = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    notes = build_notes(__version__, extract(cl, __version__))
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(notes, encoding="utf-8")
    print(f"写入 {out}（{len(notes)} 字符）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
