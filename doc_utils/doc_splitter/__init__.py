"""高层文档拆分。

对外暴露 :class:`DocSplitter`（门面）以及结果数据模型。导入本包时也会确保内置
策略已完成注册。
"""

from __future__ import annotations

from .models import Section, SectionNode, SectionTree, SplitResult
from .splitter import DocSplitter

# 通过副作用导入，确保内置策略把自己注册到默认注册表。
from .. import policy as _policy  # noqa: F401  （副作用导入）

__all__ = [
    "DocSplitter",
    "Section",
    "SectionNode",
    "SectionTree",
    "SplitResult",
]
