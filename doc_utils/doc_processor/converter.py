"""文档转换（目前支持：传统 ``.doc`` -> ``.docx``）。

转换后端依赖具体平台：

* **Windows** —— 通过 COM 自动化驱动 Microsoft Word（``pywin32``）。
* **Linux / macOS** —— 以无头（headless）模式驱动 LibreOffice/soffice。

对外的 :func:`to_docx` 函数会自动挑选合适的后端，但你也可以在测试时强制指定某
个后端。各后端刻意保持小巧且可插拔，这样新增后端（例如某个云服务）时无需改动
调用处。
"""

from __future__ import annotations

import abc
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Optional, Union

from ..exceptions import ConversionError, UnsupportedFormatError
from .format_detector import DocFormat, detect_format

PathLike = Union[str, Path]


class ConversionBackend(abc.ABC):
    """抽象转换后端：把一个源文件转换成 DOCX。"""

    name = "base"

    @abc.abstractmethod
    def available(self) -> bool:
        """若本后端能在当前环境运行则返回 ``True``。"""

    @abc.abstractmethod
    def convert_to_docx(self, src: Path, output_path: Path) -> Path:
        """把 ``src`` 转换为 ``output_path``（一个 ``.docx``）。"""


class LibreOfficeBackend(ConversionBackend):
    """使用无头的 LibreOffice/OpenOffice 进行转换（Linux/macOS/Windows）。"""

    name = "libreoffice"

    #: 候选可执行文件名，按优先级排列。
    _CANDIDATES = ("libreoffice", "soffice")

    def __init__(self, executable: Optional[str] = None) -> None:
        self._executable = executable or self._discover()

    def _discover(self) -> Optional[str]:
        for candidate in self._CANDIDATES:
            found = shutil.which(candidate)
            if found:
                return found
        # macOS 上常见的应用包路径。
        mac_path = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        if os.path.isfile(mac_path):
            return mac_path
        return None

    def available(self) -> bool:
        return self._executable is not None

    def convert_to_docx(self, src: Path, output_path: Path) -> Path:
        if not self.available():
            raise ConversionError("LibreOffice/soffice executable not found on PATH.")

        output_path.parent.mkdir(parents=True, exist_ok=True)
        # soffice 会把 "<stem>.docx" 写入 --outdir 中；这里在临时目录里转换，
        # 以便无论目标文件名是什么，都能把结果精确放置到 output_path。
        with tempfile.TemporaryDirectory(prefix="doc_utils_lo_") as tmp:
            cmd = [
                self._executable,
                "--headless",
                "--norestore",
                "--convert-to",
                "docx:MS Word 2007 XML",
                "--outdir",
                tmp,
                str(src),
            ]
            try:
                proc = subprocess.run(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    timeout=180,
                    check=False,
                )
            except (OSError, subprocess.TimeoutExpired) as exc:
                raise ConversionError(f"LibreOffice conversion failed: {exc}") from exc

            produced = Path(tmp) / (src.stem + ".docx")
            if proc.returncode != 0 or not produced.is_file():
                raise ConversionError(
                    "LibreOffice conversion did not produce an output file. "
                    f"returncode={proc.returncode}, stderr={proc.stderr.decode('utf-8', 'ignore').strip()}"
                )
            shutil.move(str(produced), str(output_path))
        return output_path


class WordComBackend(ConversionBackend):
    """通过 COM 自动化使用 Microsoft Word 进行转换（仅限 Windows）。"""

    name = "word-com"

    # Word 中对应 .docx 的 WdSaveFormat 枚举值。
    _WD_FORMAT_DOCX = 16

    def available(self) -> bool:
        if sys.platform != "win32":
            return False
        try:
            import win32com.client  # noqa: F401
        except Exception:
            return False
        return True

    def convert_to_docx(self, src: Path, output_path: Path) -> Path:
        if not self.available():
            raise ConversionError("Word COM backend unavailable (needs Windows + pywin32).")

        import pythoncom  # type: ignore
        import win32com.client  # type: ignore

        output_path.parent.mkdir(parents=True, exist_ok=True)
        pythoncom.CoInitialize()
        word = None
        doc = None
        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = False
            doc = word.Documents.Open(str(src.resolve()), ReadOnly=True)
            doc.SaveAs(str(output_path.resolve()), FileFormat=self._WD_FORMAT_DOCX)
        except Exception as exc:  # pragma: no cover - 仅 Windows 才会走到
            raise ConversionError(f"Word COM conversion failed: {exc}") from exc
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()
        return output_path


def _default_backends() -> list[ConversionBackend]:
    """按当前平台的适配程度，返回排好序的后端列表。"""

    if sys.platform == "win32":
        return [WordComBackend(), LibreOfficeBackend()]
    return [LibreOfficeBackend()]


def to_docx(
    path: PathLike,
    output_path: Optional[PathLike] = None,
    *,
    backend: Optional[ConversionBackend] = None,
    overwrite: bool = True,
) -> Path:
    """把文档转换为 DOCX，并返回输出路径。

    输入格式按内容检测。真正的 DOCX 会原样返回（可选地复制到 ``output_path``）；
    传统的 ``.doc``/RTF 则用与平台匹配的后端进行转换。

    参数
    ----
    path:
        源文档。
    output_path:
        目标 ``.docx``。默认是源路径换成 ``.docx`` 后缀。
    backend:
        强制使用某个特定后端。省略时使用当前平台上可用的最佳后端。
    overwrite:
        是否覆盖已存在的 ``output_path``。
    """

    src = Path(path)
    if not src.is_file():
        raise UnsupportedFormatError(f"Not a file: {src}")

    out = Path(output_path) if output_path else src.with_suffix(".docx")
    if out.exists() and not overwrite:
        raise ConversionError(f"Output already exists and overwrite=False: {out}")

    fmt = detect_format(src)

    if fmt is DocFormat.DOCX:
        # 已经是 DOCX。仅当请求了不同的目标位置时才复制。
        if out.resolve() != src.resolve():
            out.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(src, out)
            return out
        return src

    if fmt not in (DocFormat.DOC, DocFormat.RTF):
        raise UnsupportedFormatError(
            f"Cannot convert content of type '{fmt}' to DOCX: {src}"
        )

    candidates = [backend] if backend is not None else _default_backends()
    errors = []
    for be in candidates:
        if be is None:
            continue
        if not be.available():
            errors.append(f"{be.name}: unavailable")
            continue
        return be.convert_to_docx(src, out)

    raise ConversionError(
        "No usable conversion backend. Tried: " + "; ".join(errors or ["<none>"])
    )
