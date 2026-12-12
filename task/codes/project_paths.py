"""Paths shared by the archived EI-836 run scripts."""
from os import environ
from pathlib import Path

CODES_DIR = Path(__file__).resolve().parent
REPO_ROOT = CODES_DIR.parents[1]
TASK_DIR = Path(environ.get('EI836_TASK_DIR', CODES_DIR.parent)).expanduser().resolve()
RUN_DIR = Path(environ.get('EI836_RUN_DIR', TASK_DIR / '.ei836-run')).expanduser().resolve()
original = environ.get('EI836_ORIGINAL_WORKBOOK')
ORIGINAL_WORKBOOK = Path(original).expanduser().resolve() if original else None


def run_dir(stage):
    path = RUN_DIR / stage
    path.mkdir(parents=True, exist_ok=True)
    return path
