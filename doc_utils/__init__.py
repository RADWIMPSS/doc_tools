"""doc_utils：通用、可扩展的 DOC/DOCX 文件工具库。

对外暴露的接口刻意保持精简且稳定。包含以下子包：

* :mod:`doc_utils.doc_processor` —— 针对 docx 包的底层操作
  （格式检测、doc->docx 转换、命名空间提取、压缩/解压）。
* :mod:`doc_utils.policy` —— 可插拔的拆分策略（例如按标题层级拆分）。
* :mod:`doc_utils.doc_splitter` —— 驱动某个策略的高层门面。
"""

from .exceptions import (
    DocUtilsError,
    UnsupportedFormatError,
    ConversionError,
    SplitError,
    PolicyNotFoundError,
)
from .doc_processor import (
    DocFormat,
    detect_format,
    is_docx,
    is_doc,
    ensure_docx,
    to_docx,
    extract_namespaces,
    compress,
    decompress,
)
from .doc_splitter import DocSplitter, Section, SectionNode, SectionTree, SplitResult

__all__ = [
    # 异常
    "DocUtilsError",
    "UnsupportedFormatError",
    "ConversionError",
    "SplitError",
    "PolicyNotFoundError",
    # 处理器
    "DocFormat",
    "detect_format",
    "is_docx",
    "is_doc",
    "ensure_docx",
    "to_docx",
    "extract_namespaces",
    "compress",
    "decompress",
    # 拆分器
    "DocSplitter",
    "Section",
    "SectionNode",
    "SectionTree",
    "SplitResult",
    "__version__",
]

__version__ = "0.1.0"
