import sys
from pathlib import Path

# Tests import the app the way the server runs it: from the app folder.
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
