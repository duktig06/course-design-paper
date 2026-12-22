"""Modular internal package for course-design-paper (v1.2.0+).
Re-exports domain modules cleanly while preserving 100% backward compatibility
for direct scripts/*.py CLI invocations."""
from _version import VERSION

__all__ = ["VERSION"]
