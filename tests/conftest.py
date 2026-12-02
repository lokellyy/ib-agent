import os
import sys

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SCRIPTS = os.path.join(ROOT, 'scripts')
sys.path.insert(0, SCRIPTS)

GENERIC = (os.path.join(ROOT, 'assets', 'templates', 'generic-ib.pptx'),
           os.path.join(ROOT, 'assets', 'templates', 'generic-ib.profile.json'))


@pytest.fixture
def deck():
    """A Deck on the generic IB template, which ships with the repo (no private decks needed)."""
    import ib_build
    return ib_build.Deck(*GENERIC)
