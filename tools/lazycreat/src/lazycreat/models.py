from enum import StrEnum
from pathlib import Path

from pydantic import BaseModel, ConfigDict, Field, field_validator


class AssetKind(StrEnum):
    IMAGE = "image"
    VIDEO = "video"
    VOICE = "voice"


class GenerateRequest(BaseModel):
    model_config = ConfigDict(frozen=True, extra="ignore")

    kind: AssetKind
    prompt: str = Field(min_length=1)
    reference_images: list[Path] = Field(default_factory=list)
    model: str | None = None
    parameters: dict[str, str | int | float | bool] = Field(default_factory=dict)
    count: int = Field(default=1, ge=1, le=4)
    output_dir: Path

    @field_validator("reference_images")
    @classmethod
    def validate_reference_images(cls, paths: list[Path]) -> list[Path]:
        for path in paths:
            if not path.is_file():
                raise ValueError(f"附件不存在：{path}")
            if path.suffix.lower() not in {".png", ".jpg", ".jpeg", ".webp", ".heic"}:
                raise ValueError(f"不支持的附件格式：{path.name}")
            if path.stat().st_size > 10 * 1024 * 1024:
                raise ValueError(f"附件超过 10MB：{path.name}")
        return paths
