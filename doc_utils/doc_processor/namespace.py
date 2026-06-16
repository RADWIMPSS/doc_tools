"""OOXML 文档的命名空间工具。

WordprocessingML 的 XML 部件会声明若干 XML 命名空间（``w``、``r``、``wp``、
``a`` ……）。本模块从包的各个部件中提取实际的「前缀 -> URI」映射，便于调用方
构造正确的 XPath/qname；同时也把常见命名空间以常量形式暴露出来。
"""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Dict, Iterable, Optional, Union

from lxml import etree

from ..exceptions import UnsupportedFormatError
from .format_detector import DocFormat, detect_format

PathLike = Union[str, Path]

# 常见的 OOXML 命名空间，可作为稳定的参考 / 回退。
WELL_KNOWN_NAMESPACES: Dict[str, str] = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ve": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def _nsmap_from_xml_bytes(data: bytes) -> Dict[str, str]:
    """返回某个 XML 部件上（及其内部）所声明的命名空间映射。"""

    parser = etree.XMLParser(recover=True, resolve_entities=False)
    root = etree.fromstring(data, parser=parser)
    if root is None:
        return {}

    collected: Dict[str, str] = {}
    # ``root.nsmap`` 只包含在根节点处生效的声明；遍历整棵树以捕获在更深层
    # 节点上声明的前缀（少见，但有可能）。
    for element in root.iter():
        if not hasattr(element, "nsmap"):
            continue
        for prefix, uri in element.nsmap.items():
            key = prefix if prefix is not None else "default"
            collected.setdefault(key, uri)
    return collected


def extract_namespaces(
    path: PathLike,
    *,
    parts: Optional[Iterable[str]] = None,
) -> Dict[str, str]:
    """从一个 DOCX 包中提取「前缀 -> URI」命名空间映射。

    参数
    ----
    path:
        一个 DOCX 包（按内容校验，而非后缀）。
    parts:
        可选的、要扫描的内部部件名集合（例如
        ``["word/document.xml", "word/styles.xml"]``）。默认只扫描主文档部件。
        传入显式列表可以跨多个部件合并命名空间。

    返回
    ----
    dict
        前缀（无前缀命名空间用 ``"default"``）到 URI 的映射。
    """

    src = Path(path)
    fmt = detect_format(src)
    if fmt is not DocFormat.DOCX:
        raise UnsupportedFormatError(
            f"Expected DOCX for namespace extraction, detected '{fmt}': {src}"
        )

    target_parts = list(parts) if parts is not None else ["word/document.xml"]
    merged: Dict[str, str] = {}
    with zipfile.ZipFile(src) as zf:
        available = set(zf.namelist())
        for part in target_parts:
            if part not in available:
                continue
            merged.update(_nsmap_from_xml_bytes(zf.read(part)))
    return merged
