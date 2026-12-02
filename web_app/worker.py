import argparse
from pathlib import Path
import sys


BASE_DIR = Path(__file__).resolve().parents[1]
CONTRACTS_DIR = BASE_DIR / "script_kontracts"

if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))
if str(CONTRACTS_DIR) not in sys.path:
    sys.path.insert(0, str(CONTRACTS_DIR))


def run_mode_isolated(mode, input_dir, output_dir):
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


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
            except Exception:
                pass

    parser = argparse.ArgumentParser(description="Изолированный воркер задачи веб-интерфейса")
    parser.add_argument("--mode", required=True)
    parser.add_argument("--input", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args(argv)

    try:
        run_mode_isolated(args.mode, Path(args.input), Path(args.output))
    except Exception as exc:
        print(f"ERR: {exc}", flush=True)
        sys.exit(1)


if __name__ == "__main__":
    main()
