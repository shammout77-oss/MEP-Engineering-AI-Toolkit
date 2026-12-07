import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
for sub in ("aconex_donuts", "plan_compare", "sd_tracker"):
    sys.path.insert(0, str(ROOT / sub))

SAMPLES = ROOT / "samples"
