import argparse
import re
import sys
import unicodedata
from pathlib import Path


BASE_PROJECT_DIR = Path(__file__).resolve().parent
CONTRACTS_DIR = BASE_PROJECT_DIR / "script_kontracts"
INPUT_DIR = BASE_PROJECT_DIR / "input"
OUTPUT_DIR = BASE_PROJECT_DIR / "output"

if str(BASE_PROJECT_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_PROJECT_DIR))
if str(CONTRACTS_DIR) not in sys.path:
    sys.path.insert(0, str(CONTRACTS_DIR))


KONTRACTS_EXACT = {"к", "k", "гк", "1"}
KONTRACTS_PREFIXES = ("контракт", "контр", "договор", "contract", "kontract")

ZAKUPKI_EXACT = {"з", "z", "2"}
ZAKUPKI_PREFIXES = ("закуп", "заказ", "извещ", "zakup")

WEEKLY_EXACT = {"о", "е", "o", "e", "3"}
WEEKLY_PREFIXES = ("отчет", "еженед", "недел", "report", "weekly")

EXIT_TOKENS = {"выход", "отмена", "exit", "quit", "q"}


def normalize_mode_token(raw_text):
    text = unicodedata.normalize("NFC", str(raw_text or "")).strip().casefold().replace("ё", "е")
    tokens = re.findall(r"[а-яa-z0-9]+", text)
    return tokens


def resolve_mode(raw_text):
    tokens = normalize_mode_token(raw_text)
    if not tokens:
        return None

    for token in tokens:
        if token in EXIT_TOKENS:
            return "exit"
        if token in KONTRACTS_EXACT or token.startswith(KONTRACTS_PREFIXES):
            return "kontracts"
        if token in ZAKUPKI_EXACT or token.startswith(ZAKUPKI_PREFIXES):
            return "zakupki"
        if token in WEEKLY_EXACT or token.startswith(WEEKLY_PREFIXES):
            return "weekly_report"

    return None


def prompt_for_mode():
    while True:
        try:
            answer = input("Выбери режим (Контракты / Закупки / Еженедельный отчёт): ")
        except (EOFError, KeyboardInterrupt):
            print("\nЗапуск отменен")
            return None

        mode = resolve_mode(answer)
        if mode == "exit":
            print("Запуск отменен")
            return None
        if mode in ("kontracts", "zakupki", "weekly_report"):
            return mode

        print("Не понял режим. Напиши «Контракты», «Закупки» или «Отчёт» (или «выход» для отмены).")


def run_mode(mode, input_dir=INPUT_DIR, output_dir=OUTPUT_DIR):
    if mode == "kontracts":
        from script_kontracts.main_file_kontract import main as run_kontracts

        return run_kontracts(input_dir=input_dir, output_dir=output_dir)

    if mode == "zakupki":
        from script_zakupki.main_file_zakupki import main as run_zakupki

        return run_zakupki(input_dir=input_dir, output_dir=output_dir)

    if mode == "weekly_report":
        from script_weekly_report.main_file_report import main as run_weekly_report

        return run_weekly_report(input_dir=input_dir, output_dir=output_dir)

    raise ValueError(f"Неизвестный режим: {mode}")


def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description="Единый запуск парсера контрактов, закупок и еженедельного отчета (input/ -> output/)"
    )
    parser.add_argument(
        "mode",
        nargs="?",
        help="режим работы: Контракты, Закупки или Отчёт (в любом регистре и падеже)",
    )
    parser.add_argument(
        "--input",
        default=str(INPUT_DIR),
        help="папка со входными файлами (по умолчанию input/)",
    )
    parser.add_argument(
        "--output",
        default=str(OUTPUT_DIR),
        help="папка для готовых Excel и отчетов (по умолчанию output/)",
    )
    return parser.parse_args(argv)


def get_cli_exit_code(result):
    """Return 0 when an Excel file was produced, or 1 on total failure (no output Excel)."""
    if result is None:
        return 1

    if isinstance(result, Path):
        return 0 if result.exists() else 1

    output_excel = getattr(result, "output_excel_path", None)
    if output_excel is not None:
        return 0 if Path(output_excel).exists() else 1

    return 1


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass

    args = parse_args(argv)
    if args.mode:
        mode = resolve_mode(args.mode)
        if mode not in ("kontracts", "zakupki", "weekly_report"):
            print(f"ERR: неизвестный режим «{args.mode}». Укажи «Контракты», «Закупки» или «Отчёт».")
            sys.exit(2)
    else:
        mode = prompt_for_mode()
        if not mode:
            return None

    return run_mode(mode, input_dir=Path(args.input), output_dir=Path(args.output))


if __name__ == "__main__":
    cli_result = main()
    sys.exit(get_cli_exit_code(cli_result))
