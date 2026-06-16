"""基于内容的文档格式检测。

本库的黄金法则：*绝不相信文件后缀名*。一个 ``.docx`` 文件可能实际上是传统的
``.doc``（OLE2）文件、RTF，或者其它任何东西。每个读取或修改文档的操作都会先
向本模块询问该文件「到底是什么」——通过查看它的字节内容，以及（对于 ZIP 容器）
它的内部结构。

检测出的格式用 :class:`DocFormat` 枚举表示。
"""

from __future__ import annotations

import enum
import zipfile
from pathlib import Path
from typing import Union

from ..exceptions import UnsupportedFormatError

PathLike = Union[str, Path]

# magic byte 特征签名。
_ZIP_MAGIC = b"PK\x03\x04"
_ZIP_EMPTY_MAGIC = b"PK\x05\x06"  # 空归档
_ZIP_SPANNED_MAGIC = b"PK\x07\x08"  # 分卷归档
_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"  # 传统 .doc / .xls / .ppt
_RTF_MAGIC = b"{\\rtf"


class DocFormat(str, enum.Enum):
    """高层的文档格式族。"""

    DOCX = "docx"            # Office Open XML WordprocessingML（一个 ZIP 包）
    DOC = "doc"              # 传统二进制 Word（OLE2 复合文件）
    RTF = "rtf"              # 富文本格式
    ZIP = "zip"             # 一个不被识别为 Office 包的普通 ZIP
    OLE2 = "ole2"           # 一个不被识别为 .doc 的 OLE2 容器
    UNKNOWN = "unknown"

    def __str__(self) -> str:  # 让提示信息更友好
        return self.value


def _read_header(path: Path, size: int = 8) -> bytes:
    with path.open("rb") as fh:
        return fh.read(size)


def _is_wordprocessing_package(path: Path) -> bool:
    """若某个 ZIP 容器是 WordprocessingML 包则返回 ``True``。

    我们查找主文档部件而非依赖后缀名。同时也会查看 ``[Content_Types].xml``，
    以便使用 ``glossary``/``macroEnabled`` 变体的文档同样能被识别。
    """

    try:
        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
            if "word/document.xml" in names:
                return True
            # 对于不寻常的布局，回退到 content-types 清单进行判断。
            if "[Content_Types].xml" in names:
                try:
                    manifest = zf.read("[Content_Types].xml").decode(
                        "utf-8", errors="ignore"
                    )
                except KeyError:
                    return False
                return "wordprocessingml.document.main" in manifest
    except (zipfile.BadZipFile, OSError):
        return False
    return False


def detect_format(path: PathLike) -> DocFormat:
    """根据内容检测 ``path`` 的真实格式。

    参数
    ----
    path:
        指向一个已存在文件的路径。

    返回
    ----
    DocFormat
        检测到的格式。对于无法识别的内容不会抛异常，而是返回
        :attr:`DocFormat.UNKNOWN`。（但若文件不存在*会*抛异常。）
    """

    p = Path(path)
    if not p.is_file():
        raise UnsupportedFormatError(f"Not a file: {p}")

    header = _read_header(p, 8)

    if header[:5] == _RTF_MAGIC:
        return DocFormat.RTF

    if header[:8] == _OLE2_MAGIC:
        # OLE2 涵盖 .doc/.xls/.ppt。这里乐观地将其视为传统 Word 文档；
        # 需要更严格判断的调用方可自行检查内部 stream。
        return DocFormat.DOC

    if header[:4] in (_ZIP_MAGIC, _ZIP_EMPTY_MAGIC, _ZIP_SPANNED_MAGIC):
        if _is_wordprocessing_package(p):
            return DocFormat.DOCX
        return DocFormat.ZIP

    return DocFormat.UNKNOWN


def is_docx(path: PathLike) -> bool:
    """仅当 ``path`` 确实是一个 DOCX 包时返回 ``True``。"""

    return detect_format(path) is DocFormat.DOCX


def is_doc(path: PathLike) -> bool:
    """若 ``path`` 是传统二进制 Word（OLE2）文档则返回 ``True``。"""

    return detect_format(path) is DocFormat.DOC


def ensure_docx(path: PathLike) -> Path:
    """校验 ``path`` 是真正的 DOCX，并将其作为 :class:`Path` 返回。

    异常
    ----
    UnsupportedFormatError
        当内容不是 WordprocessingML 包时抛出。
    """

    fmt = detect_format(path)
    if fmt is not DocFormat.DOCX:
        raise UnsupportedFormatError(
            f"Expected a DOCX package but detected '{fmt}' for: {path}"
        )
    return Path(path)
