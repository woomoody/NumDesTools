from __future__ import annotations

import argparse

import anyio

from lazycreat.backend import main as backend_main
from lazycreat.browser import connect
from lazycreat.config import Config
from lazycreat.errors import LazycreatError


async def doctor(config: Config) -> int:
    session = await connect(config, "/hotlist")
    try:
        print(f"CDP: connected ({config.cdp_endpoint})")
        print(f"Page: {session.page.url}")
        print(f"Output: {config.output_dir}")
        return 0
    finally:
        await session.close()


def main() -> int:
    parser = argparse.ArgumentParser(prog="lazycreat")
    subparsers = parser.add_subparsers(dest="command", required=True)
    subparsers.add_parser("doctor")
    subparsers.add_parser("tui")
    backend = subparsers.add_parser("backend")
    backend.add_argument("--request", required=True)
    args = parser.parse_args()
    config = Config()
    try:
        if args.command == "doctor":
            return anyio.run(doctor, config)
        if args.command == "backend":
            import sys

            sys.argv = [sys.argv[0], "--request", args.request]
            return backend_main()
        print("请从 tools/lazycreat 运行 Rust TUI：cargo run")
        return 0
    except LazycreatError as exc:
        print(f"错误：{exc}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
