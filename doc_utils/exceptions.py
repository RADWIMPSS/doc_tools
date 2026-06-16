"""doc_utils 的异常体系。

本库抛出的所有错误都继承自 :class:`DocUtilsError`，因此调用方既可以用一个
``except`` 子句捕获整个家族，也能针对具体的失败类型分别处理。
"""

from __future__ import annotations


class DocUtilsError(Exception):
    """doc_utils 抛出的所有错误的基类。"""


class UnsupportedFormatError(DocUtilsError):
    """当文件不是某项操作所要求的格式时抛出。

    格式始终通过检查文件*内容*（magic bytes / 包结构）来判断，绝不依赖文件
    后缀名。
    """


class ConversionError(DocUtilsError):
    """文档格式转换失败时抛出。"""


class SplitError(DocUtilsError):
    """当文档无法用所请求的策略拆分时抛出。"""


class PolicyNotFoundError(DocUtilsError):
    """当请求的拆分策略名称未注册时抛出。"""
