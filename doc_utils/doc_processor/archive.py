"""DOCX 包的压缩/解压辅助函数。

一个 DOCX 文件其实就是一个由 XML 部件加媒体资源（图片、字体……）组成的 ZIP
容器。这些辅助函数让你可以把包解开到磁盘上以检查/修补其部件，再把目录重新打
包成合法的 DOCX。

与 ODF/EPUB 不同，OOXML 并不要求存在一个以「存储（不压缩）」方式写入的
``mimetype`` 条目，因此对部件树做一个普通的 deflate ZIP 就是合法的包。
"""

from __future__ import annotations

import os
import zipfile
from pathlib import Path
from typing import Iterable, Optional, Union

from ..exceptions import DocUtilsError
from .format_detector import DocFormat, detect_format

PathLike = Union[str, Path]


def decompress(path: PathLike, dest_dir: PathLike, *, require_docx: bool = True) -> Path:
    """将一个 DOCX（或任意 ZIP）包解压到 ``dest_dir``。

    参数
    ----
    path:
        要解压的包。其格式会按内容校验。
    dest_dir:
        目标目录。若不存在则创建。
    require_docx:
        为 ``True``（默认）时输入必须是真正的 DOCX 包；
        设为 ``False`` 则允许解压任意 ZIP 容器。

    返回
    ----
    Path
        部件被解压到的目录。
    """

    src = Path(path)
    fmt = detect_format(src)
    if require_docx and fmt is not DocFormat.DOCX:
        raise DocUtilsError(f"Refusing to decompress non-DOCX content ({fmt}): {src}")
    if fmt not in (DocFormat.DOCX, DocFormat.ZIP):
        raise DocUtilsError(f"Not a ZIP-based package ({fmt}): {src}")

    dest = Path(dest_dir)
    dest.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src) as zf:
        # 防范路径穿越攻击（“zip slip”）。
        for member in zf.namelist():
            target = (dest / member).resolve()
            if not str(target).startswith(str(dest.resolve())):
                raise DocUtilsError(f"Unsafe path in archive: {member}")
        zf.extractall(dest)
    return dest


def compress(
    src_dir: PathLike,
    output_path: PathLike,
    *,
    compression: int = zipfile.ZIP_DEFLATED,
    exclude: Optional[Iterable[str]] = None,
) -> Path:
    """把一个装有 OOXML 部件的目录重新打包成 DOCX 文件。

    ``src_dir`` 中必须存在 ``[Content_Types].xml`` 清单——它是合法 OOXML 包的
    必备项，因此一旦缺失我们就立即失败。

    参数
    ----
    src_dir:
        之前由 :func:`decompress` 产生（或手工组装）的目录。
    output_path:
        生成的 ``.docx`` 的写入位置。
    compression:
        一个 ``zipfile`` 压缩常量。
    exclude:
        可选的、要从归档中排除的相对 POSIX 路径集合。
    """

    root = Path(src_dir)
    if not root.is_dir():
        raise DocUtilsError(f"Not a directory: {root}")
    if not (root / "[Content_Types].xml").is_file():
        raise DocUtilsError(
            f"Missing mandatory '[Content_Types].xml' in {root}; not a valid OOXML part tree."
        )

    excluded = {e.replace(os.sep, "/") for e in (exclude or ())}
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    files = []
    for dirpath, _dirnames, filenames in os.walk(root):
        for name in filenames:
            abs_path = Path(dirpath) / name
            rel = abs_path.relative_to(root).as_posix()
            if rel in excluded:
                continue
            files.append((abs_path, rel))

    # 确定性排序，并把 content-types 清单放在最前。
    files.sort(key=lambda item: (item[1] != "[Content_Types].xml", item[1]))

    with zipfile.ZipFile(out, "w", compression=compression) as zf:
        for abs_path, rel in files:
            zf.write(abs_path, rel)
    return out
