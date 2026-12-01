import sys
from pathlib import Path

# Let the tests import student_tracker from the repo root.
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
