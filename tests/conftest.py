import os
import pathlib
import sys

os.environ.setdefault("GHOSTFOLIO_URL", "http://ghostfolio.test")
os.environ.setdefault("GHOSTFOLIO_SECURITY_TOKEN", "test")
sys.path.insert(0, str(pathlib.Path(__file__).parents[1]))
