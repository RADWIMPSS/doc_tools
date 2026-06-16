"""一个把「策略名称」映射到「策略实例」的小型注册表。

这是本库的扩展点：注册一个新的
:class:`~doc_utils.policy.base.BaseSplitPolicy` 子类，它就能通过名称被拆分器门面
使用，而无需改动任何调用处。
"""

from __future__ import annotations

from typing import Callable, Dict, List, Type, Union

from ..exceptions import PolicyNotFoundError
from .base import BaseSplitPolicy

PolicyFactory = Callable[[], BaseSplitPolicy]


class PolicyRegistry:
    """按策略的 ``name`` 进行索引的拆分策略注册表。"""

    def __init__(self) -> None:
        self._factories: Dict[str, PolicyFactory] = {}

    def register(
        self,
        policy: Union[BaseSplitPolicy, Type[BaseSplitPolicy], PolicyFactory],
        name: str = "",
        *,
        overwrite: bool = False,
    ) -> None:
        """注册一个策略实例、策略类或工厂函数。

        策略名称：若提供了 ``name`` 则取之，否则取策略的 ``name`` 属性。
        """

        if isinstance(policy, BaseSplitPolicy):
            key = name or policy.name
            factory: PolicyFactory = lambda p=policy: p
        elif isinstance(policy, type) and issubclass(policy, BaseSplitPolicy):
            key = name or getattr(policy, "name", "")
            factory = lambda cls=policy: cls()
        elif callable(policy):
            key = name
            factory = policy
        else:  # pragma: no cover - 防御性分支
            raise TypeError(f"Cannot register policy of type {type(policy)!r}")

        if not key:
            raise ValueError("A non-empty strategy name is required to register a policy.")
        if key in self._factories and not overwrite:
            raise ValueError(f"Policy '{key}' is already registered (use overwrite=True).")
        self._factories[key] = factory

    def create(self, name: str) -> BaseSplitPolicy:
        """实例化以 ``name`` 注册的策略。"""

        try:
            factory = self._factories[name]
        except KeyError:
            available = ", ".join(sorted(self._factories)) or "<none>"
            raise PolicyNotFoundError(
                f"No split policy named '{name}'. Available: {available}"
            ) from None
        return factory()

    def names(self) -> List[str]:
        return sorted(self._factories)

    def __contains__(self, name: object) -> bool:
        return name in self._factories


#: 进程级的默认注册表。内置策略会把自己注册到这里。
default_registry = PolicyRegistry()


def register_policy(name: str = "", *, overwrite: bool = False):
    """把策略注册到 :data:`default_registry` 的类装饰器。"""

    def _decorator(cls: Type[BaseSplitPolicy]) -> Type[BaseSplitPolicy]:
        default_registry.register(cls, name or getattr(cls, "name", ""), overwrite=overwrite)
        return cls

    return _decorator
