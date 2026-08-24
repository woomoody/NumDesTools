import re
from datetime import datetime
from pathlib import Path


def make_run_dir(root: Path, kind: str) -> Path:
    path = (
        root / kind / datetime.now().strftime("%Y-%m-%d") / datetime.now().strftime("%Y%m%d-%H%M%S")
    )
    path.mkdir(parents=True, exist_ok=True)
    return path


def safe_filename(name: str, fallback: str) -> str:
    cleaned = re.sub(r"[^\w.() -]+", "_", Path(name).name).strip(" .")
    return cleaned or fallback
