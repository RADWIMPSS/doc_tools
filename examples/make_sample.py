"""生成一个包含标题、正文、表格和图片的示例 DOCX。

供 demo 和测试使用，这样我们始终有一个真实的、含多个章节的文档可供拆分。
"""

from __future__ import annotations

import struct
import zlib
from pathlib import Path

from docx import Document
from docx.shared import Inches


def _tiny_png(path: Path) -> Path:
    """写出一个最小的合法 1x1 红色 PNG（无需任何外部素材）。"""

    def chunk(tag: bytes, data: bytes) -> bytes:
        return (
            struct.pack(">I", len(data))
            + tag
            + data
            + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
        )

    sig = b"\x89PNG\r\n\x1a\n"
    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)  # 1x1，8 位 RGB
    raw = b"\x00\xff\x00\x00"  # 一条经过过滤的扫描行：滤波器 0 + 红色像素
    idat = zlib.compress(raw)
    png = sig + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")
    path.write_bytes(png)
    return path


def build_sample(output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()

    doc.add_paragraph("Preamble text before any heading.")

    doc.add_heading("xxx (Section 1)", level=1)
    doc.add_paragraph("Body of section 1, paragraph one.")
    doc.add_paragraph("Body of section 1, paragraph two.")

    doc.add_heading("xxx (Section 1.1)", level=2)
    doc.add_paragraph("Body of subsection 1.1 with an inline image:")
    img = _tiny_png(output_path.parent / "_sample_pixel.png")
    doc.add_picture(str(img), width=Inches(0.5))

    doc.add_heading("xx (Section 2)", level=1)
    doc.add_paragraph("Body of section 2.")
    table = doc.add_table(rows=2, cols=2)
    table.style = "Table Grid"
    table.cell(0, 0).text = "A"
    table.cell(0, 1).text = "B"
    table.cell(1, 0).text = "C"
    table.cell(1, 1).text = "D"

    doc.add_heading("xxx (Section 3)", level=1)
    doc.add_paragraph("Body of section 3.")

    doc.save(str(output_path))
    img.unlink(missing_ok=True)
    return output_path


if __name__ == "__main__":
    out = build_sample(Path(__file__).parent / "output" / "sample.docx")
    print(f"Wrote sample document: {out}")
