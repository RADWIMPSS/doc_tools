"""用于拆分文档的高层门面。

:class:`DocSplitter` 把各部分串联起来：它按内容校验输入、从策略注册表中解析出
所请求的策略，然后把工作委派出去。这样既能让调用处保持简单且稳定，又能仅通过
注册新策略来扩展功能。
"""

from __future__ import annotations

from pathlib import Path
from typing import List, Optional, Union

from ..policy.base import BaseSplitPolicy
from ..policy.registry import PolicyRegistry, default_registry
from .models import SplitResult

PathLike = Union[str, Path]


class DocSplitter:
    """使用具名、可插拔的策略来拆分文档。"""

    def __init__(self, registry: Optional[PolicyRegistry] = None) -> None:
        self._registry = registry or default_registry

    def available_strategies(self) -> List[str]:
        """返回所有已注册策略的名称。"""

        return self._registry.names()

    def get_policy(self, strategy: str) -> BaseSplitPolicy:
        """实例化以 ``strategy`` 注册的策略。"""

        return self._registry.create(strategy)

    def split(
        self,
        input_path: PathLike,
        output_path: Optional[PathLike] = None,
        *,
        strategy: str = "heading",
        include_subsections: bool = False,
        output_as_document: bool = True,
        **policy_kwargs,
    ) -> SplitResult:
        """使用 ``strategy`` 拆分 ``input_path``。

        参数
        ----
        input_path:
            源文档。其格式按内容（而非后缀）校验；非 DOCX 输入会抛出
            :class:`~doc_utils.exceptions.UnsupportedFormatError`。
        output_path:
            产出 ``.docx`` 部分的输出目录（仅当 ``output_as_document`` 为真时
            使用）。
        strategy:
            某个已注册拆分策略的名称（默认 ``"heading"``）。
        include_subsections:
            每个部分是否吸收其更低层级的子孙章节。
        output_as_document:
            是否把每个部分落地为独立的 ``.docx``。
        **policy_kwargs:
            透传给策略，用于策略特有的选项。
        """

        policy = self._registry.create(strategy)
        return policy.split(
            input_path,
            output_path,
            include_subsections=include_subsections,
            output_as_document=output_as_document,
            **policy_kwargs,
        )
