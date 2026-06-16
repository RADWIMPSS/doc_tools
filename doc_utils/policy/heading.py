"""按标题层级拆分 DOCX。

给定一个用 Word 标题样式（``Heading 1``、``Heading 2`` …… 或它们的本地化等价
样式，或任何带有大纲级别 outline level 的样式）标记各章节的文档，本策略会检测
出每一个标题，并为每个标题产出一个部分。

主要行为
--------
* ``include_subsections=False`` —— 每个标题的部分在「下一个任意级别的标题」处
  截止。于是 ``1`` / ``1.1`` / ``2`` / ``3`` 会产出四个部分，其中 ``1`` 只包含
  自己的正文（不含 ``1.1``）。
* ``include_subsections=True`` —— 每个标题的部分延伸到「下一个同级或更高级的
  标题」处。此时 ``1`` 也会包含 ``1.1``，但 ``1.1`` 仍会作为独立的一个部分被
  产出。
* ``output_as_document=True`` —— 每个部分都写成一个独立的 ``.docx``。我们的做
  法是：克隆*原始包*，再删除不属于该部分的块级元素。这样可以让样式、编号、
  主题、页眉/页脚以及媒体资源都与源文档保持一致，并保证产出的文件合法。

标题检测基于文档真实的样式表以及段落的直接大纲级别，因此对本地化和自定义样式
名都很健壮。
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union

from docx import Document
from docx.oxml.ns import qn

from ..doc_splitter.models import Section, SectionNode, SectionTree, SplitResult
from ..exceptions import SplitError
from .base import BaseSplitPolicy
from .registry import register_policy

PathLike = Union[str, Path]

# 当缺少大纲级别时，作为回退手段识别内置标题样式的*名称*。
# 涵盖英文（"Heading 1"）和简体中文（"标题 1"）。
_HEADING_NAME_PATTERNS = (
    re.compile(r"^\s*heading\s*(\d+)\s*$", re.IGNORECASE),
    re.compile(r"^\s*标题\s*(\d+)\s*$"),
)

_MAX_FILENAME_LEN = 80


@dataclass
class _BlockInfo:
    """针对单个正文块级元素的内部记账信息。"""

    index: int
    level: int            # 0 表示不是标题
    title: str


def _heading_level_from_name(name: Optional[str]) -> Optional[int]:
    if not name:
        return None
    for pattern in _HEADING_NAME_PATTERNS:
        m = pattern.match(name)
        if m:
            lvl = int(m.group(1))
            return lvl if 1 <= lvl <= 9 else None
    return None


def _outline_to_level(val: Optional[str]) -> Optional[int]:
    """把 ``w:outlineLvl`` 的值（0 起算）转换为以 1 起算的标题级别。"""

    if val is None:
        return None
    try:
        ival = int(val)
    except (TypeError, ValueError):
        return None
    # 0..8 对应级别 1..9。9 按惯例表示「正文」（无大纲级别）。
    if 0 <= ival <= 8:
        return ival + 1
    return None


class _StyleLevelResolver:
    """解析某个段落样式 id 所隐含的标题级别。

    它会查看每个样式自身的大纲级别和内置名称；当某个样式未声明自己的大纲级别
    时，则沿着 ``basedOn`` 继承链向上追溯。
    """

    def __init__(self, doc) -> None:
        self._info: Dict[str, dict] = {}
        styles_root = doc.styles.element
        for style in styles_root.findall(qn("w:style")):
            style_id = style.get(qn("w:styleId"))
            if not style_id:
                continue
            name_el = style.find(qn("w:name"))
            name = name_el.get(qn("w:val")) if name_el is not None else None
            p_pr = style.find(qn("w:pPr"))
            outline_el = p_pr.find(qn("w:outlineLvl")) if p_pr is not None else None
            outline_val = outline_el.get(qn("w:val")) if outline_el is not None else None
            based_el = style.find(qn("w:basedOn"))
            based_on = based_el.get(qn("w:val")) if based_el is not None else None
            self._info[style_id] = {
                "name": name,
                "outline": outline_val,
                "based_on": based_on,
            }
        self._cache: Dict[str, Optional[int]] = {}

    def level_for(self, style_id: Optional[str]) -> Optional[int]:
        if not style_id:
            return None
        return self._resolve(style_id, set())

    def _resolve(self, style_id: str, seen: set) -> Optional[int]:
        if style_id in self._cache:
            return self._cache[style_id]
        if style_id in seen:  # 防范畸形的循环 basedOn 链
            return None
        seen.add(style_id)

        info = self._info.get(style_id)
        if info is None:
            self._cache[style_id] = None
            return None

        level = _outline_to_level(info["outline"])
        if level is None:
            level = _heading_level_from_name(info["name"])
        if level is None and info["based_on"]:
            level = self._resolve(info["based_on"], seen)

        self._cache[style_id] = level
        return level


def _paragraph_text(p) -> str:
    return "".join(node.text or "" for node in p.iter(qn("w:t")))


def _paragraph_heading_level(p, resolver: _StyleLevelResolver) -> int:
    """返回某个段落元素的标题级别；若它不是标题则返回 0。"""

    p_pr = p.find(qn("w:pPr"))
    if p_pr is not None:
        outline_el = p_pr.find(qn("w:outlineLvl"))
        if outline_el is not None:
            lvl = _outline_to_level(outline_el.get(qn("w:val")))
            if lvl is not None:
                return lvl
        style_el = p_pr.find(qn("w:pStyle"))
        if style_el is not None:
            lvl = resolver.level_for(style_el.get(qn("w:val")))
            if lvl is not None:
                return lvl
    return 0


def _iter_body_blocks(body) -> Tuple[List, Optional[object]]:
    """返回 ``(块级元素列表, 正文级 sectPr)``。

    ``块级元素列表`` 是有序的正文级段落/表格（以及任何其它直接子节点），但不
    包含正文末尾的 ``w:sectPr``（页面设置），后者会单独返回，以便始终保留它。
    """

    sect_pr_tag = qn("w:sectPr")
    blocks: List = []
    body_sect_pr = None
    for child in body.iterchildren():
        if child.tag == sect_pr_tag:
            body_sect_pr = child
            continue
        blocks.append(child)
    return blocks, body_sect_pr


def _sanitize_filename(name: str, fallback: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", name).strip(" ._")
    cleaned = re.sub(r"\s+", " ", cleaned)
    if not cleaned:
        cleaned = fallback
    if len(cleaned) > _MAX_FILENAME_LEN:
        cleaned = cleaned[:_MAX_FILENAME_LEN].rstrip(" ._")
    return cleaned


@register_policy("heading")
class HeadingSplitPolicy(BaseSplitPolicy):
    """把文档按「每个标题一个部分」进行拆分。"""

    name = "heading"

    def split(
        self,
        input_path: PathLike,
        output_path: Optional[PathLike] = None,
        *,
        include_subsections: bool = False,
        output_as_document: bool = True,
        **kwargs,
    ) -> SplitResult:
        src = self.validate_input(input_path)

        doc = Document(str(src))
        resolver = _StyleLevelResolver(doc)
        body = doc.element.body
        blocks, _body_sect_pr = _iter_body_blocks(body)

        block_infos: List[_BlockInfo] = []
        for idx, block in enumerate(blocks):
            if block.tag == qn("w:p"):
                level = _paragraph_heading_level(block, resolver)
                title = _paragraph_text(block).strip() if level else ""
            else:
                level, title = 0, ""
            block_infos.append(_BlockInfo(index=idx, level=level, title=title))

        headings = [b for b in block_infos if b.level > 0]
        if not headings:
            raise SplitError(
                "No heading-styled paragraphs were found; cannot split by heading. "
                "Ensure the document uses Word heading styles / outline levels."
            )

        # 建立章节树，作为「哪些块属于哪一段」的单一事实源。扁平结果与
        # 文档渲染都从同一棵树派生，因此两者始终一致。
        tree = self._build_tree(headings, len(blocks))

        out_dir: Optional[Path] = None
        if output_as_document:
            out_dir = Path(output_path) if output_path else src.parent / f"{src.stem}_split"
            out_dir.mkdir(parents=True, exist_ok=True)

        sections: List[Section] = []
        for node in tree:  # 先序遍历 == 文档顺序
            keep_indices = node.block_indices(include_subsections)
            keep_set = set(keep_indices)
            text = self._collect_text(blocks, keep_set)

            section = Section(
                title=node.title,
                level=node.level,
                order=node.order,
                text=text,
                block_count=len(keep_set),
            )

            if output_as_document and out_dir is not None:
                filename = (
                    f"{node.order + 1:02d}_"
                    f"{_sanitize_filename(node.title, f'section_{node.order + 1}')}.docx"
                )
                out_path = out_dir / filename
                self._write_section_document(src, keep_set, out_path)
                section.output_path = out_path

            sections.append(section)

        return SplitResult(
            source_path=src,
            strategy=self.name,
            sections=sections,
            output_dir=out_dir,
            output_as_document=output_as_document,
            tree=tree,
        )

    @staticmethod
    def _build_tree(headings: List[_BlockInfo], total_blocks: int) -> SectionTree:
        """根据标题序列构建章节层级树。

        每个节点的 ``own_block_indices`` 为「不含子章节」时的块区间（即到下一个
        *任意级别* 标题为止）；父子关系用一个栈来确定：新标题挂到栈中最近的、
        级别严格更小的祖先之下。这种方式对跳级标题（如 1 直接到 1.1.1）也能稳
        健处理。
        """

        own_ranges = HeadingSplitPolicy._compute_ranges(
            headings, total_blocks, include_subsections=False
        )

        tree = SectionTree()
        stack: List[SectionNode] = []
        for order, (heading, start, end) in enumerate(own_ranges):
            node = SectionNode(
                title=heading.title or f"section_{order + 1}",
                level=heading.level,
                order=order,
                heading_index=heading.index,
                own_block_indices=list(range(start, end)),
            )
            while stack and stack[-1].level >= node.level:
                stack.pop()
            if stack:
                stack[-1].add_child(node)
            else:
                tree.roots.append(node)
            stack.append(node)
        return tree

    @staticmethod
    def _compute_ranges(
        headings: List[_BlockInfo],
        total_blocks: int,
        include_subsections: bool,
    ) -> List[Tuple[_BlockInfo, int, int]]:
        """为每个标题计算其 ``[start, end)`` 块区间。"""

        ranges: List[Tuple[_BlockInfo, int, int]] = []
        for i, heading in enumerate(headings):
            start = heading.index
            end = total_blocks
            for nxt in headings[i + 1:]:
                if include_subsections:
                    if nxt.level <= heading.level:
                        end = nxt.index
                        break
                else:
                    end = nxt.index
                    break
            ranges.append((heading, start, end))
        return ranges

    @staticmethod
    def _collect_text(blocks: List, keep_indices: set) -> str:
        parts: List[str] = []
        for idx in sorted(keep_indices):
            block = blocks[idx]
            if block.tag == qn("w:p"):
                parts.append(_paragraph_text(block))
            else:  # 表格及其它块：收集其中所有文本节点
                parts.append("".join(n.text or "" for n in block.iter(qn("w:t"))))
        return "\n".join(p for p in parts if p is not None)

    @staticmethod
    def _write_section_document(src: Path, keep_indices: set, out_path: Path) -> None:
        """克隆源包，并只保留该部分的块。

        重新打开原文档可保证得到完全一致的部件树（样式、主题、编号、媒体、
        页眉/页脚）；我们只删除不需要的正文块，从而得到一个合法且忠实于原文
        的文档。
        """

        section_doc = Document(str(src))
        section_body = section_doc.element.body
        section_blocks, _sect_pr = _iter_body_blocks(section_body)
        for idx, block in enumerate(section_blocks):
            if idx not in keep_indices:
                section_body.remove(block)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        section_doc.save(str(out_path))
