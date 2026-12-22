"""Test package.

Some regression modules import their sibling fixtures as top-level modules
when discovery starts in ``tests/``.  Keep that working when the suite is
invoked as ``unittest tests.test_*`` too.
"""

import sys
from pathlib import Path


_TESTS_DIR = str(Path(__file__).resolve().parent)
if _TESTS_DIR not in sys.path:
    sys.path.insert(0, _TESTS_DIR)
