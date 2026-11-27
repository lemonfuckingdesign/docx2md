#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Word 内嵌图片提取与 Markdown 引用插入。

设计要点：
- 图片本体写到「输出目录/images/<文档名>/」下，Markdown 用相对路径引用；
- 不把占位符混进正文段落，避免影响原有的标题识别、段落清洗与覆盖率校验；
- 先按原文顺序收集图片，再把Markdown 生成完毕后的引用插到对应段落之后。
"""

from __future__ import annotations

import hashlib
import re
from collections import defaultdict
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


# 匹配 Markdown 结构符号与常见中文标点，用于把段落文字归一成查找用的 needle
_CLEAN_RE = re.compile(
    r"[\s#>*`_~|\[\]()（）【】\[\]《》〈〉、，。！？；：\"'…—－\-]"
)


def _safe_name(stem: str) -> str:
    """把文档名洗成安全的目录名。"""
    name = re.sub(r"[^\w\u4e00-\u9fff\-]+", "_", stem).strip("._-")
    return name or "doc"


def _paragraph_image_rids(paragraph):
    """按出现顺序返回段落内嵌图片的 rId（含重复引用）。"""
    rids = []
    for blip in paragraph._p.xpath(".//a:blip"):
        rid = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
        if rid:
            rids.append(rid)
    return rids


def collect_images(src_path: Path, dst_dir: Path, doc_stem: str, log=None):
    """提取 docx 中的图片，返回按文档顺序排列的引用信息。

    返回列表每项：
        {
            "index": 1,                       # 图片序号，用于 ![图片N]
            "anchor": "最近的正文段落文本",     # 用于定位插入位置
            "occurrence": 1,                  # 该段落文本在原文中是第几次出现
            "rel_path": "images/文档名/image_001.png",
        }

    提取失败的图片会被跳过并写日志，不影响正文转换。
    """
    src_path = Path(src_path)
    dst_dir = Path(dst_dir)
    images_dir = dst_dir / "images" / _safe_name(doc_stem)

    try:
        doc = Document(str(src_path))
    except Exception as exc:  # noqa: BLE001
        if log:
            log(f"  [警告] 无法读取图片信息：{exc}")
        return []

    refs = []
    written = {}                 # 图片内容 SHA1 -> 相对路径（同一图片只存一份）
    text_occurrences = defaultdict(int)
    last_anchor = ""
    last_occurrence = 0

    def _handle(paragraph):
        nonlocal last_anchor, last_occurrence

        text = paragraph.text.strip()
        rids = _paragraph_image_rids(paragraph)
        if text:
            text_occurrences[text] += 1
            last_anchor = text
            last_occurrence = text_occurrences[text]

        for rid in rids:
            part = doc.part.related_parts.get(rid)
            if part is None or not hasattr(part, "blob"):
                continue
            blob = part.blob
            if not blob:
                continue

            digest = hashlib.sha1(blob).hexdigest()
            rel_path = written.get(digest)
            if rel_path is None:
                suffix = Path(str(part.partname)).suffix.lower() or ".png"
                filename = f"image_{len(written) + 1:03d}{suffix}"
                try:
                    images_dir.mkdir(parents=True, exist_ok=True)
                    (images_dir / filename).write_bytes(blob)
                except OSError as exc:
                    if log:
                        log(f"  [警告] 图片写入失败 {filename}：{exc}")
                    continue
                rel_path = (Path("images") / _safe_name(doc_stem) / filename).as_posix()
                written[digest] = rel_path
                if log:
                    log(f"  提取图片：{rel_path}")

            refs.append({
                "index": len(refs) + 1,
                "anchor": last_anchor,
                "occurrence": last_occurrence,
                "rel_path": rel_path,
            })

    # 与 core.text.read_paragraphs 的顺序保持一致：先正文段落，再表格段落
    for paragraph in doc.paragraphs:
        _handle(paragraph)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    _handle(paragraph)

    return refs


def _clean(text: str) -> str:
    """把文本归一成便于匹配的形态。"""
    return _CLEAN_RE.sub("", text)


def _needles(anchor: str):
    """从锚点段落生成若干候选查找词。

    正文经结构化后，形如「第一条 正文」的段落会变成「### 第一条」+「正文」，
    因此需要同时尝试完整文本、去掉编号前缀后的文本、以及首尾片段。
    """
    cleaned = _clean(anchor or "")
    if not cleaned:
        return []

    candidates = []

    def add(value):
        value = value.strip()
        if len(value) >= 4 and value not in candidates:
            candidates.append(value)

    add(cleaned[:30])
    stripped = re.sub(
        r"^(?:第[一二三四五六七八九十百零〇\d]+[条章节篇问]"
        r"|[一二三四五六七八九十百]+[、．.]"
        r"|[（(]\d+[)）]"
        r"|\d+[、．.])",
        "", cleaned)
    add(stripped[:30])
    if len(cleaned) > 6:
        add(cleaned[-12:])
        add(cleaned[:12])
    return candidates


def _body_start(lines):
    """返回 YAML front matter 之后第一行正文的下标。"""
    if lines and lines[0].strip() == "---":
        for i in range(1, len(lines)):
            if lines[i].strip() == "---":
                return i + 1
    return 0


def insert_images(md_text: str, refs) -> str:
    """把图片引用插回 Markdown。

    refs 来自 collect_images。找不到锚点的图片统一放到文末「图片附件」小节，
    保证图片引用不会丢失。
    """
    if not refs:
        return md_text

    lines = md_text.splitlines()
    start = _body_start(lines)
    insertions = defaultdict(list)
    unanchored = []

    for ref in refs:
        md_line = f"![图片{ref['index']}]({ref['rel_path']})"
        matches = []
        for needle in _needles(ref.get("anchor", "")):
            matches = [i for i in range(start, len(lines)) if needle in _clean(lines[i])]
            if matches:
                break
        if not matches:
            unanchored.append(md_line)
            continue

        occurrence = max(1, int(ref.get("occurrence", 1) or 1))
        target = matches[min(occurrence - 1, len(matches) - 1)]
        insertions[target].append(md_line)

    if not insertions and not unanchored:
        return md_text

    out = []
    for i, line in enumerate(lines):
        out.append(line)
        if i in insertions:
            out.append("")
            out.extend(insertions[i])
            out.append("")

    if unanchored:
        if out and out[-1].strip():
            out.append("")
        out.append("## 图片附件")
        out.append("")
        out.extend(unanchored)
        out.append("")

    # 插入图片后可能与原有空行叠加，统一压成单空行
    return re.sub(r"\n{3,}", "\n\n", "\n".join(out)).rstrip() + "\n"
