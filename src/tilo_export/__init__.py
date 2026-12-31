"""tilo_export — `docx_kit` 的向后兼容别名层（过渡期保留）。

请新代码统一改用 `import docx_kit` / `pip install docx-kit`。
本模块通过 `sys.meta_path` 将 `tilo_export.<submodule>` 直接映射到同一个
`docx_kit.<submodule>` 模块对象，确保零重复加载、`isinstance` 与 `mock.patch` 一致。
"""

from __future__ import annotations

import importlib
import importlib.abc
import importlib.machinery
import importlib.util
import sys
import types
from typing import Any, Sequence

import docx_kit as _docx_kit
from docx_kit import *  # noqa: F403

__version__ = _docx_kit.__version__
__all__ = list(_docx_kit.__all__)


class _AliasLoader(importlib.abc.Loader):
    def __init__(
        self, target_name: str, target_spec: importlib.machinery.ModuleSpec
    ) -> None:
        self._target_name = target_name
        self._target_spec = target_spec

    def create_module(self, spec: importlib.machinery.ModuleSpec) -> types.ModuleType:
        target = importlib.import_module(self._target_name)
        sys.modules[spec.name] = target
        return target

    def exec_module(self, module: types.ModuleType) -> None:
        # 恢复真实模块 __spec__，避免 Python 3.12+ 延迟相对导入触发 __package__ != __spec__.parent 警告
        module.__spec__ = self._target_spec

    def get_code(self, fullname: str) -> Any:
        loader = self._target_spec.loader
        if loader is not None and hasattr(loader, "get_code"):
            return loader.get_code(self._target_name)
        return None

    def get_source(self, fullname: str) -> str | None:
        loader = self._target_spec.loader
        if loader is not None and hasattr(loader, "get_source"):
            return loader.get_source(self._target_name)
        return None

    def is_package(self, fullname: str) -> bool:
        return self._target_spec.submodule_search_locations is not None


class _DocxKitAliasFinder(importlib.abc.MetaPathFinder):
    _PREFIX = "tilo_export."

    def find_spec(
        self,
        fullname: str,
        path: Sequence[str] | None,
        target: types.ModuleType | None = None,
    ) -> importlib.machinery.ModuleSpec | None:
        if not fullname.startswith(self._PREFIX):
            return None
        real_name = "docx_kit." + fullname[len(self._PREFIX) :]
        real_spec = importlib.util.find_spec(real_name)
        if real_spec is None:
            return None
        return importlib.machinery.ModuleSpec(
            fullname,
            _AliasLoader(real_name, real_spec),
            is_package=real_spec.submodule_search_locations is not None,
        )


def _install_alias_finder() -> None:
    if not any(isinstance(f, _DocxKitAliasFinder) for f in sys.meta_path):
        sys.meta_path.insert(0, _DocxKitAliasFinder())


_install_alias_finder()


def __getattr__(name: str) -> Any:
    return getattr(_docx_kit, name)
