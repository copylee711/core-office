"""Validate the hand-maintained crosswalk and build a private, offline explorer."""

import argparse
import csv
import json
import re
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "docs/word-tree"


def read(name):
    with (DATA / (name + ".tsv")).open(encoding="utf8", newline="") as f:
        header, *rows = csv.reader(f, delimiter="\t")
    for n, row in enumerate(rows, 2):
        if len(row) != len(header):
            raise ValueError(f"{name}:{n} expected {len(header)} fields")
    return rows


def expand(spec):
    for part in spec.split():
        tab, numbers = part.split(":")
        for item in numbers.split(","):
            span = list(map(int, item.split("-")))
            for i in range(span[0], span[-1] + 1):
                yield f"{tab}-{i:02}"


def build(desktop):
    core, web, ms, lo, screens = map(
        read, ("core", "web", "desktop", "writer", "screens")
    )
    nodes = {r[0] for r in core}
    ids = {r[1] for r in ms if r[1]}
    keys = Counter()
    mapped = defaultdict(list)
    if len(nodes) != len(core):
        raise ValueError("duplicate Core ID")
    for key, _, _, _, status, priority, spec, refs, _ in core:
        if not re.fullmatch("[A-Z][0-9]{2,}", key) or priority not in (
            "P0",
            "P1",
            "P2",
            "P3",
        ):
            raise ValueError(key)
        if status not in ("回归", "部分", "待核", "已验", "暂缓"):
            raise ValueError(status)
        missing = set(refs.split()) - ids
        if missing:
            raise ValueError((key, missing))
        for command in refs.split():
            mapped[command].append(key)
        keys.update(expand(spec))
    expected = Counter(r[0] for r in web)
    if keys != expected or any(n != 1 for n in keys.values()):
        raise ValueError(("mapping", keys - expected, expected - keys))
    photos = defaultdict(list)
    found = 0
    for targets, source, state, name in screens:
        base = {"Core": ROOT / "output/playwright", "桌面": desktop, "Web": desktop}[
            source
        ].resolve()
        path = (base / name).resolve()
        if not path.is_relative_to(base) or path.suffix.lower() != ".png":
            raise ValueError(name)
        url, size = "", "本机未找到"
        if path.is_file():
            with path.open("rb") as f:
                header = f.read(24)
            if not header.startswith(b"\x89PNG\r\n\x1a\n"):
                raise ValueError(name)
            size = f"{int.from_bytes(header[16:20])}×{int.from_bytes(header[20:24])} px"
            url = path.as_uri()
            found += 1
        for key in targets.split():
            if key not in nodes:
                raise ValueError(key)
            photos[key].append([source, state, size, url])
    web_ids = {i: r[0] for r in core for i in expand(r[6])}
    web_labels = {r[0]: r[4] or "无标签" for r in web}
    md = [
        "# Core Word 功能树",
        "",
        "由 [core.tsv](core.tsv) 生成。[证据口径和维护方法](../08-word-tree.md) · [截图索引](screens.tsv)。编号跨版本保留，回归表示尚未验收。",
    ]
    last = ""
    rows = [[] for _ in range(4)]
    for key, tab, group, label, status, priority, spec, refs, note in core:
        if tab != last:
            md.extend(
                [
                    "",
                    "## " + tab,
                    "",
                    "| 编号 | 分组与子项 | 进度 | 差距及验收 | 关联截图 |",
                    "|---|---|---|---|---:|",
                ]
            )
            last = tab
        md.append(
            f"| {key} | {group} › {label} | {priority} {status} | {note} | {len(photos.get(key, []))} |"
        )
        labels = "、".join(dict.fromkeys(web_labels[i] for i in expand(spec)))
        rows[0].append(
            [
                tab,
                key,
                group + " › " + label,
                priority + " · " + status,
                note,
                " · ".join(filter(None, (spec, labels, refs))),
                photos.get(key, []),
            ]
        )
    (DATA / "core.md").write_text("\n".join(md) + "\n", encoding="utf8")
    for code, tab, group, role, label, popup, disabled in web:
        flags = ("可展开 " if popup else "") + ("已禁用" if disabled == "true" else "")
        rows[1].append(
            [
                tab,
                web_ids[code],
                label or "无标签",
                flags,
                group,
                code + " · " + role,
                [],
            ]
        )
    names = dict(read("zh"))
    if names.keys() - ids:
        raise ValueError("Unknown localized command ID")

    def localized(key):
        return names[key] + " · " + key if key in names else key

    tabs = {
        "Quick Access Toolbar": "快速访问",
        "None (Not in the Ribbon)": "非功能区",
        "TabInfo": "文件信息",
        "TabRecent": "最近使用",
        "TabPrint": "打印",
        "TabSave": "保存",
        "TabPublish": "发布",
        "TabShare": "共享",
        "TabHelp": "账户与帮助",
        "TabOfficeFeedback": "反馈",
        "TabOfficeStart": "启动",
        "PlaceTabHome": "主页",
    }
    for num, name, kind, context, tab, group, parent, second, policy in ms:
        branch = " › ".join(names.get(x, x) for x in (group, parent, second) if x)
        raw = " › ".join(x for x in (context, group, parent, second) if x)
        rows[2].append(
            [
                ("右键 › " + (group or "菜单定义"))
                if tab == "None (Context Menu)"
                else (
                    tabs[tab] + " · " + tab
                    if tab in tabs
                    else localized(tab) or "未指定"
                ),
                " ".join(mapped[name]),
                localized(name) if name else "无标识",
                kind,
                branch,
                f"{raw} · 行 {num} · Policy ID {policy}",
                [],
            ]
        )
    for kind, path, name in lo:
        rows[3].append([path.split(" > ")[0], "", name, kind, path, "", []])
    out = ROOT / "output/tree/word.html"
    out.parent.mkdir(parents=True, exist_ok=True)
    # File URLs cannot fetch TSV under browser file-origin restrictions.
    # Commit only portable records. Local image paths stay under ignored output/.
    portable = [[r[:6] for r in group] for group in rows]
    lines = ["window.wordRecords=["]
    for group in portable:
        lines.append("[")
        lines.extend(json.dumps(r, ensure_ascii=False) + "," for r in group)
        lines.append("],")
    lines.append("];")
    (DATA / "records.js").write_text("\n".join(lines) + "\n", encoding="utf8")
    local = "window.wordPhotos=" + json.dumps(photos, ensure_ascii=False) + ";"
    (out.parent / "photos.js").write_text(local, encoding="utf8")
    html = (DATA / "explorer.html").read_text(encoding="utf8")
    html = html.replace('src="records.js"', 'src="../../docs/word-tree/records.js"')
    out.write_text(html, encoding="utf8")
    print(
        "Core / Web / Microsoft / Writer",
        list(map(len, rows)),
        "PNG",
        found,
        "/",
        len(screens),
        "nodes",
        len(photos),
    )
    print(out)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--desktop", type=Path, default=Path.home() / "OneDrive/Desktop"
    )
    build(parser.parse_args().desktop)
