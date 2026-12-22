"""Slow / full regression tier wrapping scripts/selftest.py (all 64+ regression tests)."""
from __future__ import annotations

from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "scripts") not in sys.path:
    sys.path.insert(0, str(ROOT / "scripts"))

from selftest import PaperTests  # noqa: E402, F401


if __name__ == "__main__":
    unittest.main()
