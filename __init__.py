"""SD Tracker (shop drawing tracker with S-curve)."""
import sys
from pathlib import Path

# The scripts import their helpers by plain name (``from parsers import ...``).
_here = str(Path(__file__).resolve().parent)
if _here not in sys.path:
    sys.path.insert(0, _here)
