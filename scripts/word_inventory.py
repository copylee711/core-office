"""Build public Word and Writer indexes from pinned downloads, without Office or macros."""

import argparse
import csv
import hashlib
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs/word-tree"
CACHE = ROOT / "output/tree"
MS = "b230a0df45036b2d5e8b49ebf368b3f90ada8d63"
LO = "56dcb0c93f273eebfecd58c7f256b4b0a0f3f511"
BASE = f"https://raw.githubusercontent.com/OfficeDev/office-fluent-ui-command-identifiers/{MS}"
URLS = {
    "word.xlsx": BASE + "/Microsoft%20365/Current%20Channel/wordcontrols.xlsx",
    "LICENSE": BASE + "/LICENSE",
    "writer.xml": f"https://raw.githubusercontent.com/LibreOffice/core/{LO}/sw/uiconfig/swriter/menubar/menubar.xml",
}


def write(path, rows):
    with path.open("w", encoding="utf-8", newline="") as file:
        plain = csv.writer(file, delimiter="\t", lineterminator="\n")
        quoted = csv.writer(
            file, delimiter="\t", lineterminator="\n", quoting=csv.QUOTE_ALL
        )
        for row in rows:
            # Preserve an empty final field without leaving a trailing tab.
            (plain if row[-1] else quoted).writerow(row)


def desktop(filename="word.xlsx"):
    with zipfile.ZipFile(CACHE / filename) as z:

        def xml(name):
            return ET.fromstring(z.read("xl/" + name + ".xml"))

        strings = ["".join(i.itertext()) for i in xml("sharedStrings")]
        for row in xml("worksheets/sheet1").iterfind(".//{*}row"):
            cells = {}
            for cell in row.findall("{*}c"):
                value = cell.findtext("{*}v", "")
                cells[cell.get("r")[0]] = (
                    strings[int(value)] if cell.get("t") == "s" else value
                )
            yield [row.get("r"), *(cells.get(k, "") for k in "ABCDEFGH")]


def writer(node, path=()):
    key = node.get("{http://openoffice.org/2001/menu}id")
    if key and key != "menubar":
        path = (*path, key)
        yield (node.tag.split("}")[-1], " > ".join(path), key)
    for child in node:
        yield from writer(child, path)


def public():
    header, *data = desktop()
    assert header[1:3] == ["Control Name", "Control Type"] and len(data) == 5638
    write(OUT / "desktop.tsv", [["row", *header[1:]], *data])
    (OUT / "Microsoft-LICENSE.txt").write_bytes((CACHE / "LICENSE").read_bytes())
    items = list(writer(ET.parse(CACHE / "writer.xml").getroot()))
    write(OUT / "writer.tsv", [("type", "path", "command"), *items])
    stats = ["# 参考树索引", "", "固定版本、下载地址和原始文件 SHA-256", ""]
    for name, url in URLS.items():
        stats.append(
            f"- [{name}]({url}) — {hashlib.sha256((CACHE / name).read_bytes()).hexdigest()}"
        )
    stats.extend(
        [
            "",
            "## Microsoft 365 Current Channel · Word",
            "",
            f"[原表索引](desktop.tsv) 共 {len(data)} 行，非空名称去重后 {len({x[1] for x in data if x[1]})} 个，空名称 {sum(not x[1] for x in data)} 行。[MIT 声明](Microsoft-LICENSE.txt)。",
            "",
            "| Tab 原值 | 记录数 | 不同非空名称 |",
            "|---|---:|---:|",
        ]
    )
    for tab, count in Counter(x[4] for x in data).items():
        names = {x[1] for x in data if x[4] == tab and x[1]}
        stats.append(f"| {tab or '未指定'} | {count} | {len(names)} |")
    stats.extend(
        [
            "",
            "## LibreOffice Writer",
            "",
            f"[菜单路径](writer.tsv) 共 {len(items)} 行，含菜单节点。保留 UNO 名，省略分隔符与无标识容器。仅作功能分类参考。[MPL 2.0](https://www.mozilla.org/MPL/2.0/) · [上游声明](https://github.com/LibreOffice/core/blob/{LO}/sw/uiconfig/swriter/menubar/menubar.xml)。",
            "",
            "| 顶层菜单 | 含自身的记录数 |",
            "|---|---:|",
        ]
    )
    for top, count in Counter(x[1].split(" > ")[0] for x in items).items():
        stats.append(f"| {top} | {count} |")
    (OUT / "index.md").write_text("\n".join(stats) + "\n", encoding="utf8")


def snapshot(source, dest):
    # Keep only reviewed UI metadata. Do not collect document text, input values or session IDs.
    data = json.loads(source.read_text(encoding="utf-8-sig"))
    rows = [["key", "tab", "group", "role", "label", "popup", "disabled"]]
    for tab in data["tabs"]:
        for i, c in enumerate(tab["controls"], 1):
            label = re.sub(r"[\u200b-\u200f]", "", c["label"]).strip()
            rows.append(
                [
                    f"{tab['tab']['id']}-{i:02}",
                    tab["tab"]["name"],
                    c["group"],
                    c["role"],
                    label,
                    c["haspopup"] or "",
                    str(c["disabled"]).lower(),
                ]
            )
    write(dest, rows)


def siblings():
    dest = ROOT / "docs/office-tree"
    dest.mkdir(exist_ok=True)
    (dest / "Microsoft-LICENSE.txt").write_bytes((CACHE / "LICENSE").read_bytes())
    for name, count in (("excel", 4926), ("powerpoint", 5230)):
        header, *rows = desktop(name + ".xlsx")
        if header[1:3] != ["Control Name", "Control Type"] or len(rows) != count:
            raise ValueError(name)
        write(dest / (name + ".tsv"), [["row", *header[1:]], *rows])


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--snapshot", type=Path)
    parser.add_argument("--out", type=Path)
    parser.add_argument("--urls", action="store_true")
    parser.add_argument("--siblings", action="store_true")
    args = parser.parse_args()
    if args.siblings:
        URLS = {
            name + ".xlsx": BASE
            + "/Microsoft%20365/Current%20Channel/"
            + name
            + "controls.xlsx"
            for name in ("excel", "powerpoint")
        }
        URLS["LICENSE"] = BASE + "/LICENSE"
    if args.urls:
        for filename, url in URLS.items():
            print(filename, url)
    elif args.siblings:
        siblings()
    elif args.snapshot:
        if not args.out:
            parser.error("specify --out for a new snapshot")
        snapshot(args.snapshot, args.out)
    else:
        OUT.mkdir(parents=True, exist_ok=True)
        public()
