import os
from dataclasses import dataclass
from pathlib import Path

DEFAULT_OUTPUT_DIR = Path(r"C:\Users\cent\Documents\NumDesOutput\lazycreat")
DEFAULT_CHROME = Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")
DEFAULT_PROFILE = (
    Path(os.getenv("LOCALAPPDATA", r"C:\Users\cent\AppData\Local"))
    / "lazycreat"
    / "browser-profile"
)


@dataclass(frozen=True, slots=True)
class Config:
    cdp_port: int
    chrome_path: Path
    chrome_profile: Path
    output_dir: Path
    generation_timeout_sec: int
    download_max_bytes: int

    def __init__(self) -> None:
        endpoint = os.getenv("LAZYCREAT_CDP_ENDPOINT")
        port = int(
            os.getenv("LAZYCREAT_CDP_PORT", endpoint.rsplit(":", 1)[-1] if endpoint else "9222")
        )
        object.__setattr__(self, "cdp_port", port)
        object.__setattr__(self, "chrome_path", Path(os.getenv("CHROME_PATH", str(DEFAULT_CHROME))))
        object.__setattr__(
            self, "chrome_profile", Path(os.getenv("CHROME_PROFILE", str(DEFAULT_PROFILE)))
        )
        object.__setattr__(
            self, "output_dir", Path(os.getenv("LAZYCREAT_OUTPUT_DIR", str(DEFAULT_OUTPUT_DIR)))
        )
        object.__setattr__(
            self,
            "generation_timeout_sec",
            int(os.getenv("LAZYCREAT_GENERATION_TIMEOUT_SEC", "1800")),
        )
        object.__setattr__(
            self,
            "download_max_bytes",
            int(os.getenv("LAZYCREAT_DOWNLOAD_MAX_BYTES", str(512 * 1024 * 1024))),
        )

    @property
    def cdp_endpoint(self) -> str:
        return os.getenv("LAZYCREAT_CDP_ENDPOINT", f"http://127.0.0.1:{self.cdp_port}")
