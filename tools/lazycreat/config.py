import os
from pathlib import Path


DEFAULT_OUTPUT_DIR = Path(r"C:\Users\cent\Documents\NumDesOutput\lazycreat")


class Config:
    def __init__(self) -> None:
        self.cdp_endpoint = os.getenv("LAZYCREAT_CDP_ENDPOINT", "http://127.0.0.1:9222")
        self.output_dir = Path(os.getenv("LAZYCREAT_OUTPUT_DIR", str(DEFAULT_OUTPUT_DIR)))
        self.cdp_timeout_ms = int(os.getenv("LAZYCREAT_CDP_TIMEOUT_MS", "10000"))
        self.generation_timeout_sec = int(os.getenv("LAZYCREAT_GENERATION_TIMEOUT_SEC", "1800"))
        self.download_timeout_sec = int(os.getenv("LAZYCREAT_DOWNLOAD_TIMEOUT_SEC", "300"))
