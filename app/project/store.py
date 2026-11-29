# -*- coding: utf-8 -*-
"""项目数据 JSON 本地持久化。"""
from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from project.models import Project, now_iso


def app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent.parent


def data_dir() -> Path:
    d = app_base_dir() / "data"
    d.mkdir(parents=True, exist_ok=True)
    return d


def store_path() -> Path:
    return data_dir() / "projects.json"


class ProjectStore:
    """读写 data/projects.json，内存中维护项目列表。"""

    def __init__(self, path: Path | None = None) -> None:
        self.path = path or store_path()
        self.projects: dict[str, Project] = {}
        self.load()

    def load(self) -> None:
        self.projects.clear()
        if not self.path.exists():
            return
        try:
            raw = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return
        items = raw.get("projects") if isinstance(raw, dict) else raw
        if not isinstance(items, list):
            return
        for item in items:
            if not isinstance(item, dict):
                continue
            prj = Project.from_dict(item)
            self.projects[prj.id] = prj

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        payload: dict[str, Any] = {
            "version": 1,
            "saved_at": now_iso(),
            "projects": [p.to_dict() for p in self.ordered()],
        }
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(self.path)

    def ordered(self) -> list[Project]:
        return sorted(self.projects.values(), key=lambda p: p.updated_at, reverse=True)

    def get(self, project_id: str) -> Project | None:
        return self.projects.get(project_id)

    def upsert(self, project: Project, *, persist: bool = True) -> None:
        project.touch()
        self.projects[project.id] = project
        if persist:
            self.save()

    def delete(self, project_id: str, *, persist: bool = True) -> bool:
        if project_id not in self.projects:
            return False
        del self.projects[project_id]
        if persist:
            self.save()
        return True

    def import_project_dict(self, data: dict[str, Any], *, overwrite_id: bool = False) -> Project:
        prj = Project.from_dict(data)
        if not overwrite_id and prj.id in self.projects:
            # 导入冲突时生成新 id，保留内容
            from project.models import new_id
            prj.id = new_id("prj_")
        self.upsert(prj)
        return prj

    def export_project_dict(self, project_id: str) -> dict[str, Any] | None:
        prj = self.get(project_id)
        if not prj:
            return None
        return prj.to_dict()
