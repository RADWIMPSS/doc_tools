"""针对 DOC/DOCX 包的底层操作。

本包汇集了上层功能所依赖的基础构件：

* :mod:`format_detector` —— 基于内容的格式检测（绝不看后缀名）。
* :mod:`converter` —— 按平台把传统 ``.doc``/RTF 转换为 ``.docx``。
* :mod:`namespace` —— 从包中提取 XML 命名空间。
* :mod:`archive` —— 解压/压缩 DOCX 的部件树。
"""

from __future__ import annotations

from .archive import compress, decompress
from .converter import (
    ConversionBackend,
    LibreOfficeBackend,
    WordComBackend,
    to_docx,
)
from .format_detector import (
    DocFormat,
    detect_format,
    ensure_docx,
    is_doc,
    is_docx,
)
from .namespace import WELL_KNOWN_NAMESPACES, extract_namespaces

__all__ = [
    "DocFormat",
    "detect_format",
    "is_docx",
    "is_doc",
    "ensure_docx",
    "to_docx",
    "ConversionBackend",
    "LibreOfficeBackend",
    "WordComBackend",
    "extract_namespaces",
    "WELL_KNOWN_NAMESPACES",
    "decompress",
    "compress",
]
