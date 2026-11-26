from datetime import datetime
from pathlib import Path

from settings import OUTPUT_DIR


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


def make_run_timestamp():
    return datetime.now().strftime('%Y-%m-%d_%H-%M-%S')


def create_log_path(reports_dir=OUTPUT_DIR, prefix='kontracts', timestamp=None):
    reports_dir = Path(reports_dir)
    reports_dir.mkdir(parents=True, exist_ok=True)
    timestamp = timestamp or make_run_timestamp()
    return reports_dir / f'{prefix}_{timestamp}.txt'
