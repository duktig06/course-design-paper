"""Declarative university formatting rule presets loader & schema validator."""
from presets import PRESETS, apply_preset_to_draft, build_preset_draft, get_preset, list_presets, load_all_presets, preset_from_extracted, validate_preset_data

__all__ = [
    "PRESETS",
    "apply_preset_to_draft",
    "build_preset_draft",
    "get_preset",
    "list_presets",
    "load_all_presets",
    "preset_from_extracted",
    "validate_preset_data",
]
