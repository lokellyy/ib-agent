"""Compatibility shim. The builder is now `ib_build.py`; old `import sibc_build` code keeps working.

    from sibc_build import Deck      # still works
    from ib_build import Deck        # preferred
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ib_build  # noqa: E402

sys.modules[__name__] = ib_build
