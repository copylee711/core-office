"""Validate Excel/PowerPoint feature trees against Microsoft desktop command inventories and generate Markdown catalogs."""

from __future__ import annotations

import csv
import re
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TREE_DIR = ROOT / "docs/office-tree"

PRODUCTS = [
    ("excel", "Core Excel 功能树", "X", "excel-core.tsv", "excel.tsv", "excel-core.md"),
    ("ppt", "Core PowerPoint 功能树", "P", "ppt-core.tsv", "powerpoint.tsv", "ppt-core.md"),
]


def _read_tsv(path: Path) -> list[list[str]]:
    with path.open(encoding="utf8", newline="") as f:
        header, *rows = csv.reader(f, delimiter="\t")
    for lineno, row in enumerate(rows, 2):
        if len(row) != len(header):
            raise ValueError(f"{path.name}:{lineno} expected {len(header)} fields, got {len(row)}")
    return rows


def build_product(title: str, prefix: str, core_name: str, desktop_name: str, out_name: str) -> dict[str, int] | None:
    core_path = TREE_DIR / core_name
    if not core_path.exists():
        return None
    core = _read_tsv(core_path)
    desktop = _read_tsv(TREE_DIR / desktop_name)
    valid_ids = {r[1] for r in desktop if len(r) > 1 and r[1]}

    seen: set[str] = set()
    status_counts: Counter[str] = Counter()
    priority_counts: Counter[str] = Counter()
    md = [
        f"# {title}",
        "",
        f"由 [{core_name}]({core_name}) 自动生成，桌面命令标识对照 [{desktop_name}]({desktop_name})（遵循 [通用工作流](../09-office-workflow.md)）。请勿手改本文件。",
    ]
    last_tab = ""
    for key, tab, group, label, status, priority, refs, note in core:
        if not re.fullmatch(rf"{prefix}[0-9]{{2,}}", key):
            raise ValueError(f"{core_name}: invalid ID {key!r}")
        if key in seen:
            raise ValueError(f"{core_name}: duplicate ID {key!r}")
        seen.add(key)
        if priority not in ("P0", "P1", "P2", "P3"):
            raise ValueError(f"{core_name}: invalid priority {priority!r} on {key}")
        if status not in ("回归", "部分", "待核", "已验", "暂缓"):
            raise ValueError(f"{core_name}: invalid status {status!r} on {key}")
        missing = set(refs.split()) - valid_ids
        if missing:
            raise ValueError(f"{core_name}: unknown desktop IDs on {key}: {sorted(missing)}")
        status_counts[status] += 1
        priority_counts[priority] += 1
        if tab != last_tab:
            md.extend(
                [
                    "",
                    "## " + tab,
                    "",
                    "| 编号 | 分组与子项 | 进度 | 桌面标识 | 差距及验收 |",
                    "|---|---|---|---|---|",
                ]
            )
            last_tab = tab
        ref_str = " ".join(f"`{r}`" for r in refs.split()) if refs.strip() else "—"
        md.append(f"| {key} | {group} › {label} | {priority} {status} | {ref_str} | {note} |")

    summary = (
        f"\n## 汇总\n\n"
        f"- 节点总数：{len(core)}（"
        + "，".join(f"{p} {priority_counts[p]}" for p in ("P0", "P1", "P2", "P3") if priority_counts[p])
        + "）\n"
        "- 状态分布："
        + "，".join(f"{s} {status_counts[s]}" for s in ("已验", "回归", "部分", "待核", "暂缓") if status_counts[s])
        + "\n"
    )
    md.insert(3, summary)
    (TREE_DIR / out_name).write_text("\n".join(md) + "\n", encoding="utf8")
    return {"total": len(core), **status_counts}


def main() -> None:
    for slug, title, prefix, core_name, desktop_name, out_name in PRODUCTS:
        stats = build_product(title, prefix, core_name, desktop_name, out_name)
        if stats is not None:
            print(f"{slug}: {stats}")


if __name__ == "__main__":
    main()
