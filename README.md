# doc_utils

A general, extensible toolkit for working with **DOC/DOCX** files. It focuses on
two things:

1. **Reliable low-level operations** on Word packages (format detection,
   conversion, namespace extraction, (de)compression).
2. **Content-aware splitting** of documents through pluggable strategies
   ("policies").

A core principle: **format is always decided by file content, never by the
extension.** Every operation validates the input first.

## Layout

```
doc_utils/
├── doc_processor/        # low-level package operations
│   ├── format_detector.py  # detect docx/doc/rtf by magic bytes + package contents
│   ├── converter.py        # doc/rtf -> docx (Windows: Word COM, Linux/macOS: LibreOffice)
│   ├── namespace.py        # extract XML namespaces from a package
│   └── archive.py          # decompress / compress a DOCX part tree
├── policy/               # pluggable split strategies
│   ├── base.py             # BaseSplitPolicy (the contract)
│   ├── registry.py         # name -> policy registry (the extension point)
│   └── heading.py          # split by heading level
└── doc_splitter/         # high-level facade
    ├── splitter.py         # DocSplitter
    └── models.py           # Section, SplitResult
```

## Install

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e .
# On Windows, for the Word COM conversion backend:
#   pip install -e ".[windows]"
```

`doc -> docx` conversion needs a backend at runtime:

- **Linux / macOS**: a LibreOffice install (`libreoffice` or `soffice` on `PATH`).
- **Windows**: Microsoft Word + `pywin32`.

## Quick start

```python
from doc_utils import DocSplitter, detect_format, to_docx

# 1. Format is checked from content, not the file name.
print(detect_format("report.docx"))   # DocFormat.DOCX / DOC / RTF / ...

# 2. Convert a legacy .doc to .docx (auto-selects a platform backend).
docx_path = to_docx("legacy.doc", "legacy.docx")

# 3. Split by heading level into standalone .docx files.
splitter = DocSplitter()
result = splitter.split(
    "report.docx",
    "out/",
    strategy="heading",
    include_subsections=False,   # True -> a section absorbs its sub-sections
    output_as_document=True,     # False -> return section data only, write nothing
)
for section in result:
    print(section.level, section.title, "->", section.output_path)
```

### Splitting semantics (heading policy)

Given headings `1`, `1.1`, `2`, `3`:

- `include_subsections=False` → four pieces; piece `1` holds only its own body.
- `include_subsections=True` → four pieces; piece `1` also contains `1.1`, while
  `1.1` is still emitted on its own.

Output documents are produced by **cloning the original package and removing the
blocks that don't belong to the piece**, so styles, numbering, theme, headers/
footers and media stay identical to the source and the result is always a valid
DOCX.

### Two views of the result: flat list + hierarchy tree

`SplitResult` exposes both a flat, document-ordered list of `Section`s and a
`SectionTree` describing the heading hierarchy. They share a single source of
truth (block indices), so they always agree.

```python
result = splitter.split("report.docx", output_as_document=False)

# Flat view (document order):
for section in result:
    print(section.order, section.level, section.title)

# Hierarchy view:
for node in result.tree:                 # pre-order == document order
    own = node.block_indices(include_subsections=False)
    full = node.block_indices(include_subsections=True)   # self + descendants
    print("  " * node.depth, node.title, len(own), len(full))

root = result.tree.roots[0]
print(root.children)        # direct sub-sections
print(root.parent)          # None for a top-level section
```

`SectionNode` holds only its **own** block indices and links to `parent` /
`children`; whether to include sub-sections is just `block_indices(True)`, which
recurses over descendants. This makes richer operations (TOC generation, folding
to an arbitrary level, partial subtree export) straightforward, while document
rendering still uses the clone-and-prune approach for fidelity.

## Adding a new strategy

```python
from doc_utils.policy import BaseSplitPolicy, register_policy
from doc_utils.doc_splitter.models import SplitResult

@register_policy("page")
class PageSplitPolicy(BaseSplitPolicy):
    name = "page"

    def split(self, input_path, output_path=None, *,
              include_subsections=False, output_as_document=True, **kwargs):
        self.validate_input(input_path)   # content-based DOCX check
        ...
        return SplitResult(...)
```

It is now usable as `DocSplitter().split(..., strategy="page")`.

## Run the demo & tests

```bash
python -m examples.demo
pytest
```
