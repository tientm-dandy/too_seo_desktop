from __future__ import annotations

from dataclasses import dataclass
from typing import Callable

from PySide6.QtWidgets import QWidget


@dataclass(frozen=True)
class FeatureSpec:
    """Metadata used by the application shell to register a feature module."""

    feature_id: str
    title: str
    description: str
    factory: Callable[[], QWidget]


class FeatureRegistry:
    """Small registry so future tools can be added without changing MainWindow logic."""

    def __init__(self) -> None:
        self._items: list[FeatureSpec] = []

    def register(self, spec: FeatureSpec) -> None:
        if any(item.feature_id == spec.feature_id for item in self._items):
            raise ValueError(f"Feature đã tồn tại: {spec.feature_id}")
        self._items.append(spec)

    def all(self) -> list[FeatureSpec]:
        return list(self._items)
