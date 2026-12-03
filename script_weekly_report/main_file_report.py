import argparse
from datetime import date
from pathlib import Path
import shutil
import sys

from .report_builder import WeeklyReportResult, build_weekly_report, find_source_publication_excel
from .settings import BASE_DIR, INPUT_DIR, OUTPUT_DIR, WEEKLY_REPORT_TEMPLATE_PATH


class TeeOutput:
    def __init__(self, *streams):
        self.streams = streams

    def write(self, message):
        for stream in self.streams:
            stream.write(message)
            stream.flush()

    def flush(self):
        for stream in self.streams:
            stream.flush()


def validate_output_directory(input_dir, output_dir, source_excel_path=None):
    output_resolved = Path(output_dir).resolve()
    protected_paths = [Path(input_dir).resolve()]
    if source_excel_path is not None:
        protected_paths.append(Path(source_excel_path).resolve())

    for protected in protected_paths:
        if (
            output_resolved == protected
            or output_resolved in protected.parents
            or protected in output_resolved.parents
        ):
            raise ValueError(
                f"выходная папка ({output_resolved}) пересекается со входной ({protected}); "
                "очистка отменена для сохранности исходных файлов"
            )


def clear_output_directory(output_dir):
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    for path in output_dir.iterdir():
        if path.name == ".gitkeep":
            continue
        if path.is_symlink() or not path.is_dir():
            path.unlink()
        else:
            shutil.rmtree(path)


def format_display_path(path):
    path = Path(path)
    try:
        return path.relative_to(BASE_DIR)
    except ValueError:
        return path


def main(
    input_dir=INPUT_DIR,
    output_dir=OUTPUT_DIR,
    template_path=WEEKLY_REPORT_TEMPLATE_PATH,
    source_excel_path=None,
    report_date=None,
):
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)
    validate_output_directory(input_dir, output_dir, source_excel_path=source_excel_path)
    clear_output_directory(output_dir)

    today = report_date or date.today()
    date_label = today.strftime("%d.%m.%Y")
    log_path = output_dir / f"на {date_label}.txt"
    original_stdout = sys.stdout
    result = WeeklyReportResult()

    with open(log_path, "w", encoding="utf-8") as log_file:
        sys.stdout = TeeOutput(original_stdout, log_file)
        try:
            print(f"Входная папка: {input_dir}")
            try:
                resolved_source = (
                    Path(source_excel_path)
                    if source_excel_path is not None
                    else find_source_publication_excel(input_dir)
                )
                print(f"Входной Excel публикации: {resolved_source.name}")
                result = build_weekly_report(
                    input_dir=input_dir,
                    output_dir=output_dir,
                    template_path=template_path,
                    source_excel_path=resolved_source,
                    report_date=today,
                )
            except (FileNotFoundError, ValueError) as error:
                print(f"ERR: {error}")
                print(f"Отчет сохранен: {format_display_path(log_path)}")
                return result

            for warning in result.warnings:
                print(f"WARN: {warning}")

            print("")
            print("Сформированные листы:")
            for sheet_name, row_count in result.sheet_row_counts.items():
                print(f"  - {sheet_name}: {row_count} строк")

            if result.output_excel_path:
                print("")
                print(f"Готовый еженедельный отчет сохранен: {format_display_path(result.output_excel_path)}")
            else:
                print("WARN: Excel-файл отчета не создан")

            print(f"Отчет сохранен: {format_display_path(log_path)}")
        finally:
            sys.stdout = original_stdout

    return result


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Формирование еженедельного отчета из Публикации")
    parser.add_argument(
        "--input",
        default=str(INPUT_DIR),
        help="папка со входным Excel-файлом публикации",
    )
    parser.add_argument(
        "--output",
        default=str(OUTPUT_DIR),
        help="папка для сохранения готового отчета",
    )
    return parser.parse_args(argv)


if __name__ == "__main__":
    args = parse_args()
    main(input_dir=args.input, output_dir=args.output)
