from __future__ import annotations

import argparse
from pathlib import Path

import anyio

from lazycreat.browser import connect
from lazycreat.config import Config
from lazycreat.errors import DownloadError, GenerationError, LazycreatError
from lazycreat.models import GenerateRequest
from lazycreat.workflows import generate as run_workflow


async def run_request(path: Path) -> int:
    request = GenerateRequest.model_validate_json(path.read_text(encoding="utf-8"))
    config = Config()
    print(f"已接收 {request.kind.value} 请求，附件 {len(request.reference_images)} 个")
    results = await generate_request(request, config)
    for result in results:
        print(f"已下载：{result}")
    return 0


async def generate_request(request: GenerateRequest, config: Config) -> list[Path]:
    session = await connect(config, f"/{request.kind.value}")
    try:
        return await run_workflow(request, session.page, config)
    finally:
        await session.close()


def main() -> int:
    parser = argparse.ArgumentParser(prog="lazycreat backend")
    parser.add_argument("--request", type=Path, required=True)
    args = parser.parse_args()
    try:
        return anyio.run(run_request, args.request)
    except DownloadError as exc:
        print(f"错误：{exc}")
        return 3
    except GenerationError as exc:
        print(f"错误：{exc}")
        return 2
    except LazycreatError as exc:
        print(f"错误：{exc}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
