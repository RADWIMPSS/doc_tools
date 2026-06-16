"""可插拔的文档拆分策略。

导入本包会把内置策略（目前是按标题层级拆分的策略）注册到
:data:`doc_utils.policy.registry.default_registry`。新增策略时，继承
:class:`BaseSplitPolicy` 并用 :func:`register_policy` 装饰即可。
"""

from __future__ import annotations

from .base import BaseSplitPolicy
from .heading import HeadingSplitPolicy
from .registry import PolicyRegistry, default_registry, register_policy

__all__ = [
    "BaseSplitPolicy",
    "HeadingSplitPolicy",
    "PolicyRegistry",
    "default_registry",
    "register_policy",
]
