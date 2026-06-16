"""拆分策略的抽象基类。

一个*策略（policy）*封装了一种把文档切分成若干部分的方法（按标题层级、按页、
按书签、按大小……）。所有策略共享统一的调用签名，因此
:class:`~doc_utils.doc_splitter.splitter.DocSplitter` 门面可以无差别地驱动任意
策略；而新增策略只需继承本类并注册即可。
"""

from __future__ import annotations

import abc
from pathlib import Path
from typing import Optional, Union

from ..doc_processor.format_detector import DocFormat, detect_format
from ..exceptions import UnsupportedFormatError
from ..doc_splitter.models import SplitResult

PathLike = Union[str, Path]


class BaseSplitPolicy(abc.ABC):
    """每个拆分策略都必须实现的基类。

    子类需设置唯一的 :attr:`name`（用于注册表查找）并实现 :meth:`split`。
    通用的 ``input_path`` / ``output_path`` / ``include_subsections`` /
    ``output_as_document`` 参数是共享契约的一部分；各策略可额外接受其它关键字
    参数。
    """

    #: 唯一的策略标识符，例如 ``"heading"``。子类必须覆盖。
    name: str = ""

    def validate_input(self, input_path: PathLike) -> Path:
        """确保输入确实是 DOCX（按内容校验，而非看后缀）。"""

        fmt = detect_format(input_path)
        if fmt is not DocFormat.DOCX:
            raise UnsupportedFormatError(
                f"Split policy '{self.name}' requires a DOCX document, "
                f"but detected '{fmt}' for: {input_path}"
            )
        return Path(input_path)

    @abc.abstractmethod
    def split(
        self,
        input_path: PathLike,
        output_path: Optional[PathLike] = None,
        *,
        include_subsections: bool = False,
        output_as_document: bool = True,
        **kwargs,
    ) -> SplitResult:
        """拆分 ``input_path`` 并返回一个 :class:`SplitResult`。

        参数
        ----
        input_path:
            源文档路径。
        output_path:
            产出文档的输出目录（当 ``output_as_document`` 为真时使用）。
        include_subsections:
            某个章节是否吸收其更低层级的子孙章节。
        output_as_document:
            是否把每个部分落地为一个 ``.docx`` 文件。
        """

        raise NotImplementedError
