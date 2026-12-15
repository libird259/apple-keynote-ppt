"""Domain exceptions for apple-keynote-ppt v2.0.0."""
from __future__ import annotations


class AppleKeynoteError(Exception):
    """Base exception for all apple-keynote-ppt errors."""


class InvalidParameterError(AppleKeynoteError, ValueError):
    """Raised when public API arguments fail validation."""


class ThemeNotFoundError(AppleKeynoteError, KeyError):
    """Raised when a requested theme name or JSON file cannot be resolved."""


class MaterialNotFoundError(AppleKeynoteError, KeyError):
    """Raised when a requested material component is not registered."""


class ProtectedInputError(AppleKeynoteError, PermissionError):
    """Raised when attempting to overwrite a protected source presentation."""


class OoxmlError(AppleKeynoteError):
    """Raised when OOXML structure or XML manipulation fails."""


class MorphAuditError(AppleKeynoteError):
    """Raised when structural, visual, or motion audit encounters a fatal failure."""


class FactGroundingError(AppleKeynoteError):
    """Raised when ungrounded quantitative claims are detected in strict mode."""


class BlenderUnavailableError(AppleKeynoteError, RuntimeError):
    """Raised when Blender rendering is requested but Blender is unavailable."""


class PowerPointComError(AppleKeynoteError, RuntimeError):
    """Raised when Windows PowerPoint COM automation fails or times out."""
