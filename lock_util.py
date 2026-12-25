"""Thread-safe / process-safe mutex lock utility for COM Word operations.

Coordinates Microsoft Word COM calls during docx2pdf conversions in Stage 2+.
"""

from __future__ import annotations

from contextlib import contextmanager
from pathlib import Path
from typing import Iterator


@contextmanager
def word_com_lock(lock_path: Path | None = None) -> Iterator[None]:
    """Placeholder context manager for Word COM synchronization."""
    _ = lock_path
    yield
