import sys
from pathlib import Path


BASE_PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE_PROJECT_DIR))

from clear_scripts.common import clear_directory, is_yes_confirmation, run_clear  # noqa: E402
from script_kontracts.settings import BASE_DIR, INPUT_DIR, OUTPUT_DIR  # noqa: E402


TARGET_DIRS = [
    INPUT_DIR,
    OUTPUT_DIR,
]


def main():
    run_clear("Будут очищены рабочие папки input и output:", TARGET_DIRS, BASE_DIR)


if __name__ == "__main__":
    main()
