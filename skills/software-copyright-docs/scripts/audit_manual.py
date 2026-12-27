#!/usr/bin/env python3
"""List places worth reviewing in a Chinese software manual, without modifying files.

The .docx checks use only the standard library. The --pdf checks need PyMuPDF.
"""

from __future__ import annotations

import argparse
import re
import sys
import unicodedata
import zipfile
from collections import defaultdict
from pathlib import Path
from statistics import median
from xml.etree import ElementTree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NUMBER = r"\d+(?:[-.]\d+)?"
CAPTION = re.compile(rf"^([图表])\s*({NUMBER})[\s:：]+\S")
REFERENCE = re.compile(rf"([图表])\s*({NUMBER})(?:\s*(?:至|到|~|～)\s*[图表]?\s*({NUMBER}))?")
SPACED_DIGITS = re.compile(r"(?<![\d.])\d{1,3}(?:[ \u00a0\u2009\u202f]\d{3})+(?!\d)")
VERSION = re.compile(r"(?<![A-Za-z0-9])[Vv]\s?\d+(?:\.\d+)+")
CONTEXT_WORDS = re.compile(r"本例|本次|该次|本轮|上一轮")
CONTENTS_ROW = re.compile(r"(?:\.{6,}|…{3,}|·{6,})\s*\d+$")
PLACEHOLDER = re.compile(r"TODO|TBD|X{3,}|待补|待填|待定|错误[！!]未")


def text_of(element) -> str:
    parts = []
    for node in element.iter():
        if node.tag == W + "t":
            parts.append(node.text or "")
        elif node.tag == W + "tab" and node.get(W + "val") is None:
            parts.append("\t")
        elif node.tag in (W + "br", W + "cr"):
            parts.append("\n")
    return "".join(parts)


class Manual:
    """Paragraphs of a .docx in document order, with the few facts the checks need."""

    def __init__(self, path: Path):
        with zipfile.ZipFile(path) as archive:
            document = ElementTree.fromstring(archive.read("word/document.xml"))
            names = {}
            if "word/styles.xml" in archive.namelist():
                for style in ElementTree.fromstring(archive.read("word/styles.xml")).iter(W + "style"):
                    name = style.find(W + "name")
                    if name is not None:
                        names[style.get(W + "styleId")] = name.get(W + "val", "").lower()
            self.headers = [
                text_of(ElementTree.fromstring(archive.read(name))).strip()
                for name in archive.namelist()
                if re.fullmatch(r"word/header\d*\.xml", name)
            ]
        self.margins = [(72.0, 72.0)]
        margins = [
            (abs(int(m.get(W + "top", 1440))) / 20, abs(int(m.get(W + "bottom", 1440))) / 20)
            for m in document.iter(W + "pgMar")
        ]
        if margins:
            self.margins = margins
        self.paragraphs = []
        cells = {p for table in document.iter(W + "tbl") for p in table.iter(W + "p")}
        for element in document.iter(W + "p"):
            style = element.find(f"{W}pPr/{W}pStyle")
            style_name = names.get(style.get(W + "val"), "") if style is not None else ""
            text = text_of(element).strip()
            if not text:
                continue
            contents = style_name.startswith("toc") or "table of figures" in style_name
            contents = contents or bool(re.search(r"(\t|\.{4,}|…{2,})\s*\d+$", text))
            self.paragraphs.append(
                {
                    "text": text,
                    "heading": style_name.startswith("heading"),
                    "contents": contents,
                    "cell": element in cells,
                    "caption": None if contents or text.endswith("。") else CAPTION.match(text),
                }
            )


def expand(first: str, last: str | None) -> list[str]:
    if not last:
        return [first]
    head, tail = first.rpartition("-")[0::2], last.rpartition("-")[0::2]
    if head[0] == tail[0] and head[1].isdigit() and tail[1].isdigit():
        prefix = head[0] + "-" if head[0] else ""
        low, high = int(head[1]), int(tail[1])
        if low <= high <= low + 200:
            return [f"{prefix}{n}" for n in range(low, high + 1)]
    return [first, last]


def audit_numbering(manual: Manual) -> list[str]:
    captions, mentions, order, notes = {}, {}, defaultdict(list), []
    for index, paragraph in enumerate(manual.paragraphs):
        if paragraph["contents"]:
            continue
        if paragraph["caption"]:
            key = paragraph["caption"].groups()
            if key in captions:
                notes.append(f"编号重复：{key[0]} {key[1]}")
            captions.setdefault(key, index)
            order[key[0]].append(key[1])
            continue
        for kind, first, last in REFERENCE.findall(paragraph["text"]):
            for number in expand(first, last):
                mentions.setdefault((kind, number), index)
    for kind, numbers in order.items():
        expected = defaultdict(int)
        for number in numbers:
            chapter, _, serial = number.replace(".", "-").rpartition("-")
            expected[chapter] += 1
            if int(serial) != expected[chapter]:
                notes.append(f"编号不连续：{kind} {number}，按顺序应为第 {expected[chapter]} 个")
                expected[chapter] = int(serial)
    for key, index in captions.items():
        label = f"{key[0]} {key[1]}"
        if key not in mentions:
            notes.append(f"正文没有提到：{label}")
        elif mentions[key] > index:
            notes.append(f"排在第一次提到它的文字之前：{label}")
    for key, index in mentions.items():
        if key not in captions:
            notes.append(f"引用的编号不存在：{key[0]} {key[1]}，见“{manual.paragraphs[index]['text'][:24]}”")
    return notes


def audit_wording(manual: Manual, name: str | None, version: str | None) -> list[str]:
    notes = []
    headers = [header for header in manual.headers if header]
    for label, value in (("软件全称", name), ("版本号", version)):
        if value and not any(value.replace(" ", "") in header.replace(" ", "") for header in headers):
            notes.append(f"页眉里没有找到{label}：{value}")
    previous_blank = None
    for paragraph in manual.paragraphs + [{"text": "", "heading": True, "contents": False, "cell": False}]:
        text = paragraph["text"]
        if previous_blank and (paragraph["heading"] or text.endswith(("：", ":"))):
            notes.append(f"栏目可能没填：“{previous_blank}”")
        short_field = len(text) <= 14 and text.endswith(("：", ":")) and not paragraph["cell"]
        previous_blank = text if short_field and not paragraph["heading"] else None
        if paragraph["contents"]:
            continue
        for pattern, label in (
            (SPACED_DIGITS, "数字内部有空格"),
            (CONTEXT_WORDS, "读者可能不知道指什么"),
            (PLACEHOLDER, "待补标记"),
        ):
            for match in pattern.finditer(text):
                near = text[max(0, match.start() - 8) : match.end() + 8]
                notes.append(f"{label}：“{match.group(0)}”，见“{near}”")
        if version:
            for match in VERSION.finditer(text):
                if match.group(0).replace(" ", "").lower() != version.replace(" ", "").lower():
                    notes.append(f"出现其他版本号：{match.group(0)}，见“{text[:24]}”")
    return notes


def squash(text: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))


def read_pages(path: Path, margins: list[tuple[float, float]]) -> list[dict]:
    try:
        import pymupdf
    except ImportError:
        sys.exit("检查 PDF 需要先安装 PyMuPDF：python -m pip install pymupdf")
    top = min(margin[0] for margin in margins)
    bottom = min(margin[1] for margin in margins)
    pages = []
    with pymupdf.open(path) as document:
        for page in document:
            low, high = top - 3, page.rect.height - bottom + 3
            rows, extents = [], []
            for block in page.get_text("dict")["blocks"]:
                x0, y0, x1, y1 = block["bbox"]
                if block["type"] == 1:
                    if y1 > low and y0 < high:
                        extents.append((min(y1, high), "图片", y0))
                    continue
                for line in block["lines"]:
                    text = "".join(span["text"] for span in line["spans"])
                    if not text.strip() or line["bbox"][1] < low or line["bbox"][3] > high + 6:
                        continue
                    base = line["spans"][0]["origin"][1]
                    size = max(span["size"] for span in line["spans"] if span["text"].strip())
                    rows.append([base, line["bbox"][0], line["bbox"][2], text, size, line["bbox"][3]])
                    extents.append((line["bbox"][3], text.strip()[:18], line["bbox"][1]))
            for drawing in page.get_drawings():
                rect = drawing["rect"]
                if low < rect.y1 < high and rect.y0 > low:
                    extents.append((rect.y1, "图形", rect.y0))
            rows.sort(key=lambda row: (round(row[0]), row[1]))
            merged = []
            for row in rows:
                if merged and abs(merged[-1][0] - row[0]) < 3:
                    last = merged[-1]
                    last[2], last[3], last[4] = max(last[2], row[2]), last[3] + row[3], max(last[4], row[4])
                else:
                    merged.append(row[:])
            pages.append({"rows": merged, "extents": extents, "floor": page.rect.height - bottom, "top": top})
    return pages


def first_body_page(pages: list[dict]) -> int:
    """Cover and contents pages are laid out on purpose, so start after the last contents page."""
    contents = [n for n, page in enumerate(pages) if any(CONTENTS_ROW.search(row[3].strip()) for row in page["rows"])]
    return contents[-1] + 1 if contents else 0


def match_paragraphs(manual: Manual, pages: list[dict]) -> tuple[list[dict], int]:
    """Locate body paragraphs in the PDF line by line, in document order."""
    first = first_body_page(pages)
    lines = [(number, row) for number, page in enumerate(pages) if number >= first for row in page["rows"]]
    texts = [squash(row[3]) for _, row in lines]
    found, missed, cursor = [], 0, 0
    contents = [index for index, paragraph in enumerate(manual.paragraphs) if paragraph["contents"]]
    for paragraph in manual.paragraphs[contents[-1] + 1 if contents else 0 :]:
        if any(paragraph[key] for key in ("heading", "contents", "cell", "caption")):
            continue
        target = squash(paragraph["text"])
        if len(target) < 12:
            continue
        hit = None
        for start in range(cursor, len(lines)):
            offset = texts[start].find(target[:8])
            if not 0 <= offset <= 6:
                continue
            used, stop = 0, start
            while stop < len(lines) and used < len(target):
                piece = texts[stop][offset:] if stop == start else texts[stop]
                if not target.startswith(piece, used):
                    break
                used, stop = used + len(piece), stop + 1
            if used == len(target):
                hit = (start, stop)
                break
        if hit is None:
            missed += 1
            continue
        cursor = hit[1]
        found.append({"text": paragraph["text"], "lines": lines[hit[0] : hit[1]]})
    return found, missed


def audit_layout(manual: Manual, pages: list[dict], min_tail: float, max_blank: float) -> tuple[list[str], str]:
    found, missed = match_paragraphs(manual, pages)
    multi = [item["lines"] for item in found if len(item["lines"]) > 1]
    steps = [
        after[1][0] - before[1][0]
        for lines in multi
        for before, after in zip(lines, lines[1:])
        if before[0] == after[0]
    ]
    if not steps:
        return ["没有在 PDF 里找到多行段落，请确认两份文件是同一版"], ""
    pitch, notes = median(steps), []
    for item in found:
        if len(item["lines"]) < 2:
            continue
        page, row = item["lines"][-1]
        tail = (row[2] - row[1]) / row[4]
        if tail < min_tail:
            notes.append(f"第 {page + 1} 页，段落末行约 {tail:.1f} 个字：“{item['text'][:14]}……{row[3].strip()}”")
    first = min(first_body_page(pages), len(pages) - 1)
    for number in range(first, len(pages) - 1):
        page = pages[number]
        if not page["extents"]:
            notes.append(f"第 {number + 1} 页没有内容")
            continue
        lowest = max(page["extents"])
        blank = (page["floor"] - lowest[0]) / pitch
        if blank > max_blank + 0.5:
            following = min(pages[number + 1]["extents"], key=lambda item: item[2], default=(0, "空白", 0))
            notes.append(f"第 {number + 1} 页底部约空 {blank:.1f} 行，下一页开头是：{following[1]}")
    if len(pages) > 60:
        notes.append(f"共 {len(pages)} 页，登记时取前、后各连续 30 页")
    per_page = int((pages[first]["floor"] - pages[first]["top"]) / pitch + 0.3)
    summary = f"PDF 共 {len(pages)} 页，正文行距约 {pitch:.1f} 磅，满页约 {per_page} 行；核对 {len(found)} 段"
    if missed:
        summary += f"，另有 {missed} 段没有对上，需要人工看"
    if per_page < 30:
        summary += "\n  登记指南写明文档每页不少于 30 行（除特定情况外），请对照本单位以往通过的材料"
    return notes, summary


def report(title: str, notes: list[str]) -> int:
    print(f"\n{title}：{len(notes) or '没有发现问题'}")
    for note in notes:
        print(f"  {note}")
    return len(notes)


def main() -> int:
    parser = argparse.ArgumentParser(description="列出软件说明书中需要人看一眼的位置，只读，不修改文件。")
    parser.add_argument("docx", type=Path)
    parser.add_argument("--pdf", type=Path, help="由同一份 Word 文件导出的 PDF")
    parser.add_argument("--name", help="软件全称，用来核对页眉")
    parser.add_argument("--version", help="版本号，例如 V1.0")
    parser.add_argument("--min-tail", type=float, default=6, help="段落末行至少几个字，默认 6")
    parser.add_argument("--max-blank", type=float, default=2, help="页底最多空几行，默认 2")
    args = parser.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    manual = Manual(args.docx)
    total = report("图表编号", audit_numbering(manual))
    total += report("名称与用语", audit_wording(manual, args.name, args.version))
    if args.pdf:
        notes, summary = audit_layout(manual, read_pages(args.pdf, manual.margins), args.min_tail, args.max_blank)
        total += report("版面", notes)
        if summary:
            print(f"  {summary}")
    print(f"\n需要看的位置：{total}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
