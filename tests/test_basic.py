"""doc_utils 的冒烟测试与行为测试。"""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document

from doc_utils import (
    DocFormat,
    DocSplitter,
    SplitError,
    UnsupportedFormatError,
    compress,
    decompress,
    detect_format,
    extract_namespaces,
    is_docx,
)
from examples.make_sample import build_sample


@pytest.fixture()
def sample(tmp_path: Path) -> Path:
    return build_sample(tmp_path / "sample.docx")


def test_format_detection_by_content(sample: Path, tmp_path: Path):
    assert detect_format(sample) is DocFormat.DOCX
    assert is_docx(sample)

    # 一个带 .docx 后缀的文本文件绝不能被当作 DOCX。
    fake = tmp_path / "fake.docx"
    fake.write_text("this is plainly not a docx package")
    assert detect_format(fake) is DocFormat.UNKNOWN
    assert not is_docx(fake)


def test_namespace_extraction(sample: Path):
    ns = extract_namespaces(sample)
    assert ns.get("w", "").endswith("wordprocessingml/2006/main")


def test_archive_roundtrip(sample: Path, tmp_path: Path):
    extracted = decompress(sample, tmp_path / "parts")
    assert (extracted / "word" / "document.xml").is_file()

    repacked = compress(extracted, tmp_path / "repacked.docx")
    assert is_docx(repacked)
    # 重新打包后的文件必须仍能正常打开。
    Document(str(repacked))


def test_split_heading_flat(sample: Path, tmp_path: Path):
    result = DocSplitter().split(
        sample,
        tmp_path / "flat",
        strategy="heading",
        include_subsections=False,
        output_as_document=True,
    )
    # 标题：S1、S1.1、S2、S3 —— 共 4 个部分。
    assert len(result) == 4
    for sec in result:
        assert sec.output_path is not None and is_docx(sec.output_path)
        Document(str(sec.output_path))  # 能无错打开


def test_subsections_include_children(sample: Path, tmp_path: Path):
    flat = DocSplitter().split(
        sample, tmp_path / "f", include_subsections=False, output_as_document=False
    )
    nested = DocSplitter().split(
        sample, tmp_path / "n", include_subsections=True, output_as_document=False
    )

    flat_s1 = next(s for s in flat if s.title.startswith("xxx (Section 1)"))
    nested_s1 = next(s for s in nested if s.title.startswith("xxx (Section 1)"))

    # 启用子章节后，Section 1 会吸收 Section 1.1 的内容 —— 块/文本更多。
    assert nested_s1.block_count > flat_s1.block_count
    assert "Section 1.1" in nested_s1.text
    assert "Section 1.1" not in flat_s1.text


def test_data_only_split_writes_no_files(sample: Path, tmp_path: Path):
    result = DocSplitter().split(sample, output_as_document=False)
    assert len(result) == 4
    assert all(s.output_path is None for s in result)
    assert result.document_paths == []


def test_non_docx_rejected(tmp_path: Path):
    bogus = tmp_path / "note.docx"
    bogus.write_text("not a real document")
    with pytest.raises(UnsupportedFormatError):
        DocSplitter().split(bogus, tmp_path / "out")


def test_section_tree_structure(sample: Path, tmp_path: Path):
    result = DocSplitter().split(sample, output_as_document=False)
    tree = result.tree
    assert tree is not None

    # 一级标题：Section 1、Section 2、Section 3 —— 共 3 个根节点。
    assert len(tree.roots) == 3
    # Section 1 下挂着 Section 1.1。
    s1 = tree.roots[0]
    assert s1.title.startswith("xxx (Section 1)")
    assert len(s1.children) == 1
    assert s1.children[0].title.startswith("xxx (Section 1.1)")
    assert s1.children[0].parent is s1
    assert s1.children[0].depth == 1

    # 先序遍历应等于文档顺序，节点总数与扁平结果一致。
    flat = tree.flatten()
    assert [n.order for n in flat] == [0, 1, 2, 3]
    assert len(flat) == len(result)


def test_tree_block_indices_recursion(sample: Path):
    result = DocSplitter().split(sample, output_as_document=False)
    s1 = result.tree.roots[0]
    # 含子章节时，Section 1 的块应是「自身块」与「子孙块」的超集。
    own = s1.block_indices(include_subsections=False)
    with_subs = s1.block_indices(include_subsections=True)
    assert set(own).issubset(set(with_subs))
    assert len(with_subs) > len(own)
    # 子孙（1.1）的自身块应全部包含在父级的递归块里。
    child_own = s1.children[0].own_block_indices
    assert set(child_own).issubset(set(with_subs))


def test_no_headings_raises(tmp_path: Path):
    plain = tmp_path / "plain.docx"
    doc = Document()
    doc.add_paragraph("Just a normal paragraph, no headings.")
    doc.save(str(plain))
    with pytest.raises(SplitError):
        DocSplitter().split(plain, tmp_path / "out")
