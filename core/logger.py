import logging
import sys
from pathlib import Path
from datetime import datetime

from tqdm import tqdm

class TqdmLoggingHandler(logging.Handler):
    """Logging handler that uses tqdm.write() so logs do not distort stacked progress bars."""
    def emit(self, record):
        try:
            msg = self.format(record)
            tqdm.write(msg)
        except Exception:
            self.handleError(record)

class FlushFileHandler(logging.FileHandler):
    """FileHandler that flushes to disk immediately after every write."""
    def emit(self, record):
        super().emit(record)
        self.flush()

class MigrationLogger:
    r"""
    Thread-safe, structured timestamped logger that writes to both console
    and persistent rotating/dated log files under C:\temp\logs\.
    """
    _logger = None

    @classmethod
    def get_logger(cls, name: str = "MigrationEngine") -> logging.Logger:
        if cls._logger is not None:
            return cls._logger

        log_dir = Path("C:\\temp\\logs")
        try:
            log_dir.mkdir(parents=True, exist_ok=True)
            # Test writability
            test_file = log_dir / ".write_test"
            test_file.touch()
            test_file.unlink()
        except (PermissionError, OSError):
            log_dir = Path(__file__).resolve().parent.parent / "logs"
            log_dir.mkdir(parents=True, exist_ok=True)

        session_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_file = log_dir / f"migration_session_{session_id}.log"
        error_file = log_dir / f"migration_errors_{session_id}.log"

        logger = logging.getLogger(name)
        logger.setLevel(logging.DEBUG)

        # Formatter with exact ISO-like timestamps and thread IDs
        formatter = logging.Formatter(
            fmt="[%(asctime)s.%(msecs)03d] [%(levelname)-7s] [%(threadName)-12s] %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S"
        )

        # 1. Main Session File Handler (All info, debug, warnings, errors) - Immediate flush
        file_handler = FlushFileHandler(log_file, encoding="utf-8")
        file_handler.setLevel(logging.DEBUG)
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)

        # 2. Dedicated Error File Handler - Immediate flush
        err_handler = FlushFileHandler(error_file, encoding="utf-8")
        err_handler.setLevel(logging.WARNING)
        err_handler.setFormatter(formatter)
        logger.addHandler(err_handler)

        # 3. Console Stream Handler (Writes detailed INFO/DEBUG to terminal using tqdm.write)
        console_handler = TqdmLoggingHandler()
        console_handler.setLevel(logging.INFO)
        console_formatter = logging.Formatter("[%(asctime)s.%(msecs)03d] [%(levelname)s] %(message)s", datefmt="%H:%M:%S")
        console_handler.setFormatter(console_formatter)
        logger.addHandler(console_handler)

        cls._logger = logger
        logger.info(f"Migration logger initialized. Session ID: {session_id}")
        return logger
