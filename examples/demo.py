"""doc_utils 的端到端演示。

生成一个示例文档，用处理器层进行检视，并在几种参数组合下按标题层级拆分它，
同时校验每个产出的文件都是合法的 DOCX。
"""

from __future__ import annotations

from pathlib import Path

from docx import Document

from doc_utils import (
    DocSplitter,
    detect_format,
    extract_namespaces,
    is_docx,
)
from examples.make_sample import build_sample


def _verify_docx(path: Path) -> int:
    """打开一个产出文件以证明其合法；返回它的段落数量。"""

    assert is_docx(path), f"Produced file is not a valid DOCX: {path}"
    doc = Document(str(path))
    return len(doc.paragraphs)


def main() -> None:
    here = Path(__file__).parent
    out_root = here / "output"
    sample = build_sample(out_root / "sample.docx")

    print("== Processor layer ==")
    print(f"detect_format(sample) -> {detect_format(sample)}")
    ns = extract_namespaces(sample, parts=["word/document.xml", "word/styles.xml"])
    print(f"namespaces: {sorted(ns)}")

    splitter = DocSplitter()
    print(f"\nAvailable strategies: {splitter.available_strategies()}")

    print("\n== Split by heading (no subsections) ==")
    result = splitter.split(
        sample,
        out_root / "heading_flat",
        strategy="heading",
        include_subsections=False,
        output_as_document=True,
    )
    for sec in result:
        paras = _verify_docx(sec.output_path)
        print(f"  L{sec.level} '{sec.title}' -> {sec.output_path.name} ({paras} paragraphs)")

    print("\n== Split by heading (with subsections) ==")
    result2 = splitter.split(
        sample,
        out_root / "heading_nested",
        strategy="heading",
        include_subsections=True,
        output_as_document=True,
    )
    for sec in result2:
        paras = _verify_docx(sec.output_path)
        print(f"  L{sec.level} '{sec.title}' -> {sec.output_path.name} ({paras} paragraphs)")

    print("\n== Split without writing documents (data only) ==")
    result3 = splitter.split(sample, output_as_document=False)
    for sec in result3:
        preview = sec.text.replace("\n", " / ")[:60]
        print(f"  L{sec.level} '{sec.title}': {preview!r}")

    print("\n== Hierarchical section tree ==")
    for node in result3.tree:
        indent = "  " * (node.depth + 1)
        own = len(node.own_block_indices)
        full = len(node.block_indices(include_subsections=True))
        print(f"{indent}L{node.level} '{node.title}' (own={own} blocks, with subs={full})")

    print("\nDemo complete.")


if __name__ == "__main__":
    main()
