"""Central logging configuration."""
import logging
from pathlib import Path

def configure_logging(log_dir: Path) -> None:
    log_dir.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(name)s | %(message)s", handlers=[logging.FileHandler(log_dir / "process.log", encoding="utf-8"), logging.StreamHandler()], force=True)
