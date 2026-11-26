import shutil
from pathlib import Path


PRESERVED_NAMES = {".gitkeep"}


def is_yes_confirmation(answer):
    return str(answer or "").strip().lower() == "yes"


def clear_directory(directory):
    directory = Path(directory)
    directory.mkdir(exist_ok=True)
    removed = 0

    for path in directory.iterdir():
        if path.name in PRESERVED_NAMES:
            continue
        if path.is_symlink() or not path.is_dir():
            path.unlink()
        else:
            shutil.rmtree(path)
        removed += 1

    return removed


def run_clear(title, directories, base_dir, prompt=None):
    directories = [Path(directory) for directory in directories]
    base_dir = Path(base_dir)

    print(title)
    for directory in directories:
        try:
            display_path = directory.relative_to(base_dir)
        except ValueError:
            display_path = directory
        print(f"- {display_path}")

    if prompt is None:
        if len(directories) == 1:
            prompt = "Удалить все файлы из этой папки? Напиши YES для подтверждения: "
        else:
            prompt = "Удалить все файлы из этих папок? Напиши YES для подтверждения: "

    answer = input(prompt)
    if not is_yes_confirmation(answer):
        print("Очистка отменена")
        return 0

    total_removed = 0
    for directory in directories:
        removed = clear_directory(directory)
        total_removed += removed
        try:
            display_path = directory.relative_to(base_dir)
        except ValueError:
            display_path = directory
        print(f"{display_path}: удалено {removed}")

    if len(directories) == 1:
        print("Готово")
    else:
        print(f"Готово. Всего удалено: {total_removed}")

    return total_removed
