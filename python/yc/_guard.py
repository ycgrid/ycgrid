# SPDX-License-Identifier: Apache-2.0
"""Objects refuse members they don't have: `Borders.ColorIndex = 3` or a misspelled `Axes(2).MaxScale = 10` was kept as a
Python attribute and did nothing, so the macro ran on as if it had worked."""
from __future__ import annotations

import dis
import inspect


def _assigned(cls) -> set:
    """The names the class' own code uses, and every one its __init__ sets."""
    names: set = set()
    for base in cls.__mro__:
        code = getattr(inspect.unwrap(vars(base).get("__init__", None)) if vars(base).get("__init__") else None, "__code__", None)
        if code is not None:
            names.update(i.argval for i in dis.get_instructions(code) if i.opname == "STORE_ATTR")
    for base in cls.__mro__:
        for attr in vars(base).values():
            for fn in (attr, getattr(attr, "fget", None), getattr(attr, "fset", None), getattr(attr, "__func__", None)):
                fn = inspect.unwrap(fn) if callable(fn) and not isinstance(fn, type) else fn
                code = getattr(fn, "__code__", None)
                if code is not None:
                    names.update(n for n in code.co_names if not n[:1].isupper())
    return names


def guard(namespace: dict, module: str, package: str = "yc") -> None:
    """Every plain class of the module that takes any attribute gets a __setattr__ that takes its own only. A class a user
    derives from one keeps its freedom."""
    for cls in list(namespace.values()):
        if type(cls) is not type or cls.__module__ != module or issubclass(cls, BaseException) or cls.__setattr__ is not object.__setattr__:
            continue
        if hasattr(cls, "__dataclass_fields__") or "__slots__" in vars(cls):
            continue
        allowed = _assigned(cls)

        def __setattr__(self, name, value, allowed=allowed):
            t = type(self)
            if not name.startswith("_") and name not in allowed and t.__module__.split(".")[0] == package:
                attr = inspect.getattr_static(t, name, None)
                if attr is None or inspect.isfunction(attr):
                    if name not in getattr(self, "__dict__", {}) and not _class_default(t, name):
                        raise AttributeError(f"{t.__name__.lstrip('_')} has no settable property {name}")
            object.__setattr__(self, name, value)

        cls.__setattr__ = __setattr__


def _class_default(cls, name) -> bool:
    """Whether the class gives the name a value (None for an event handler)."""
    return any(name in vars(b) and not inspect.isfunction(vars(b)[name]) for b in cls.__mro__)
