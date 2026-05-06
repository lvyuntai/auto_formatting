from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from . import DEFAULT_PROFILE_ID
from .paths import PROFILE_DIR


@dataclass(frozen=True)
class FormatProfile:
    id: str
    name: str
    profile_dir: Path
    rules: dict[str, Any]
    references: dict[str, Any]

    @property
    def template_path(self) -> Path:
        return self.profile_dir / self.rules["template"]


def list_profiles() -> list[str]:
    return sorted(p.name for p in PROFILE_DIR.iterdir() if p.is_dir())


def load_profile(profile_id: str = DEFAULT_PROFILE_ID) -> FormatProfile:
    profile_dir = PROFILE_DIR / profile_id
    profile_path = profile_dir / "profile.json"
    references_path = profile_dir / "gbt7714_examples.json"
    if not profile_path.exists():
        raise FileNotFoundError(f"Unknown format profile: {profile_id}")
    rules = json.loads(profile_path.read_text(encoding="utf-8"))
    references = json.loads(references_path.read_text(encoding="utf-8"))
    return FormatProfile(
        id=rules["id"],
        name=rules["name"],
        profile_dir=profile_dir,
        rules=rules,
        references=references,
    )
