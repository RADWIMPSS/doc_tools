"""在各拆分策略与拆分器门面之间共享的数据模型。

刻意只依赖标准库，因此可以被任意层级导入而不会造成循环引用。

这里提供两套互补的视图：

* :class:`Section` / :class:`SplitResult` —— 扁平的、按文档顺序排列的结果，
  适合"每个标题一份"这类直接消费场景。
* :class:`SectionNode` / :class:`SectionTree` —— 章节的层级树，显式持有父子
  关系与各自的块索引，适合递归查询、生成目录、按任意层级折叠等富操作。

两套视图共享同一份「块索引」事实源，因此结果始终一致。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterator, List, Optional


@dataclass
class Section:
    """一次拆分操作产出的单个部分（扁平视图）。

    属性
    ----
    title:
        人类可读的标题文本（不含标题样式标记）。
    level:
        标题/大纲级别（以 1 起算）。对于非标题或前言为 ``0``。
    order:
        本部分在源文档中的位置（以 0 起算，即文档顺序）。
    text:
        本部分的纯文本内容（标题 + 正文；当合并了子章节时也包含它们）。
    output_path:
        当启用 ``output_as_document`` 时为产出的 ``.docx`` 路径，否则为
        ``None``。
    block_count:
        本部分中块级元素（段落/表格）的数量。
    """

    title: str
    level: int
    order: int
    text: str = ""
    output_path: Optional[Path] = None
    block_count: int = 0

    @property
    def has_document(self) -> bool:
        return self.output_path is not None


@dataclass(eq=False)
class SectionNode:
    """章节树中的一个节点。

    每个节点对应文档中的一个标题，并持有「**仅属于自身**」的块索引
    （即标题本身及其正文，但*不含*更低层级的子孙章节）。子孙内容通过
    :attr:`children` 递归获得，因此「是否包含子章节」可以纯靠递归表达。

    属性
    ----
    title / level / order:
        含义同 :class:`Section`。
    heading_index:
        该标题段落在正文块列表中的索引。
    own_block_indices:
        仅属于本章节自身的块索引（升序，已排除子孙章节）。
    parent / children:
        树的父子链接。``parent`` 不参与 repr/eq，以避免无限递归。
    """

    title: str
    level: int
    order: int
    heading_index: int
    own_block_indices: List[int] = field(default_factory=list)
    children: List["SectionNode"] = field(default_factory=list)
    parent: Optional["SectionNode"] = field(default=None, repr=False)

    def add_child(self, child: "SectionNode") -> None:
        child.parent = self
        self.children.append(child)

    def iter_preorder(self) -> Iterator["SectionNode"]:
        """先序遍历自身及全部子孙（对标题树而言即文档顺序）。"""

        yield self
        for child in self.children:
            yield from child.iter_preorder()

    def descendants(self) -> Iterator["SectionNode"]:
        """遍历全部子孙节点（不含自身）。"""

        for child in self.children:
            yield from child.iter_preorder()

    def block_indices(self, include_subsections: bool = False) -> List[int]:
        """返回本章节对应的块索引（升序）。

        ``include_subsections=False`` 时只返回自身的块；为 ``True`` 时递归并入
        全部子孙章节的块。
        """

        collected = set(self.own_block_indices)
        if include_subsections:
            for node in self.descendants():
                collected.update(node.own_block_indices)
        return sorted(collected)

    @property
    def depth(self) -> int:
        """本节点在树中的深度（根节点为 0）。"""

        depth = 0
        node = self.parent
        while node is not None:
            depth += 1
            node = node.parent
        return depth


@dataclass
class SectionTree:
    """章节层级树。

    ``roots`` 是文档中最高层级的章节（通常是各个一级标题）。首个标题之前的
    「前言」内容不挂入树中，与扁平视图的行为保持一致。
    """

    roots: List[SectionNode] = field(default_factory=list)

    def __iter__(self) -> Iterator[SectionNode]:
        """先序遍历全部节点（文档顺序）。"""

        for root in self.roots:
            yield from root.iter_preorder()

    def __len__(self) -> int:
        return sum(1 for _ in self)

    def flatten(self) -> List[SectionNode]:
        """按文档顺序返回全部节点的扁平列表。"""

        return list(self)


@dataclass
class SplitResult:
    """用某个策略拆分文档后的结果。"""

    source_path: Path
    strategy: str
    sections: List[Section] = field(default_factory=list)
    output_dir: Optional[Path] = None
    output_as_document: bool = False
    #: 层级视图。支持层级的策略会填充它；其它策略保持为 ``None``。
    tree: Optional[SectionTree] = None

    def __iter__(self):
        return iter(self.sections)

    def __len__(self) -> int:
        return len(self.sections)

    @property
    def document_paths(self) -> List[Path]:
        """所有产出文档的路径（若未产出任何文档则为空）。"""

        return [s.output_path for s in self.sections if s.output_path is not None]
