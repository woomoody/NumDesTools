import argparse
import asyncio

from .browser import connect
from .config import Config
from .errors import LazycreatError


async def doctor(config: Config) -> int:
    session = await connect(config.cdp_endpoint, "/hotlist")
    try:
        print(f"CDP: connected ({config.cdp_endpoint})")
        print(f"Page: {session.page.url}")
        print(f"Output: {config.output_dir}")
        return 0
    finally:
        await session.close()


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="lazycreat")
    subparsers = parser.add_subparsers(dest="command", required=True)
    subparsers.add_parser("doctor")
    subparsers.add_parser("tui")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    config = Config()
    try:
        if args.command == "doctor":
            return asyncio.run(doctor(config))
        print("TUI 尚未启用；先运行 lazycreat doctor 检查独立浏览器。")
        return 0
    except LazycreatError as exc:
        print(f"错误：{exc}")
        return 2
