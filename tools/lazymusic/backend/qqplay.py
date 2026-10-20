"""qq-tui 验证脚本：扫码登录 → 取播放地址 → 交给播放器流式播放（不落盘）。

用法:
    python qqplay.py login [qq|wx|mobile]     # 扫码登录，登录态存 credential.json
    python qqplay.py whoami                   # 看当前登录态 / VIP 信息
    python qqplay.py guess [-n 10]            # 猜你喜欢
    python qqplay.py favs [-n 10]             # 我喜欢(红心)
    python qqplay.py search <关键词> [-n 10]   # 搜索歌曲
    python qqplay.py play <songmid> [--quality FLAC|MP3_320|MP3_128] [--seconds 20]

设计约束（有意为之）：
  * 播放地址**每次实时取**，不缓存、不写文件；
  * 只交给播放器流式播放，脚本本身不下载音频；
  * 串行请求（Sleep 冷却），不做并发批量。
"""

from __future__ import annotations

import argparse
import asyncio
import random
import shutil
import subprocess
import sys
import time
from pathlib import Path

from qqmusic_api import Client, Credential
from qqmusic_api.models.login import QRLoginType
from qqmusic_api.modules.login_utils import QRCodeLoginSession
from qqmusic_api.modules.song import SongFileInfo, SongFileType

HERE = Path(__file__).resolve().parent
CRED = HERE / "credential.json"

QUALITY_CHAIN = [SongFileType.FLAC, SongFileType.MP3_320, SongFileType.MP3_128]
COOLDOWN = 1.0  # 秒：请求之间的最小间隔，避免机器特征


def new_client(cred: Credential | None = None) -> Client:
    """统一带设备指纹文件；CGi/扫码流程需要稳定 device，否则可能被拒（无效 qrsig 之类）。"""
    return Client(cred, device_path=str(HERE / "device.json"))


def load_cred() -> Credential | None:
    if not CRED.exists():
        return None
    try:
        return Credential.model_validate_json(CRED.read_text(encoding="utf-8"))
    except Exception as e:  # noqa: BLE001
        print(f"[cred] 读取失败: {type(e).__name__}: {e}")
        return None


def save_cred(cred: Credential) -> None:
    CRED.write_text(cred.model_dump_json(indent=2), encoding="utf-8")
    print(f"[cred] 登录态已保存 → {CRED}")


def dump(obj, limit: int = 400) -> str:
    for attr in ("model_dump_json", "to_json"):
        fn = getattr(obj, attr, None)
        if callable(fn):
            try:
                return fn(indent=None)[:limit]
            except TypeError:
                return fn()[:limit]
            except Exception:  # noqa: BLE001
                pass
    return str(obj)[:limit]


# ---------------------------------------------------------------- 登录

async def cmd_login(kind: str) -> None:
    lt = {"qq": QRLoginType.QQ, "wx": QRLoginType.WX, "mobile": QRLoginType.MOBILE}[kind]
    async with new_client() as client:
        # 官方推荐：QRCodeLoginSession 负责维持 qrsig 会话与轮询（手写 get_qrcode/check_qrcode 会“无效 qrsig”）
        session = QRCodeLoginSession(
            client.login, lt, interval=2.0, timeout_seconds=300.0
        )
        qr = await session.get_qrcode()
        saved = qr.save(HERE / "qrcode")
        print(f"[qr] 二维码图片: {saved}", flush=True)
        print("[qr] 请用手机扫码（等待中，最多 5 分钟）…", flush=True)
        try:
            cred = await session.wait_qrcode_login()
        except Exception as e:  # noqa: BLE001
            print(f"[qr] 登录失败/超时: {type(e).__name__}: {e}", flush=True)
            return
        if cred:
            save_cred(cred)
            print(f"[qr] 登录成功 musicid={getattr(cred, 'musicid', '?')}", flush=True)
        else:
            print("[qr] 未取得登录态", flush=True)


# ---------------------------------------------------------------- 查询

async def cmd_whoami() -> None:
    cred = load_cred()
    if not cred:
        print("[whoami] 未登录，先跑 login")
        return
    async with new_client(cred) as client:
        info = await client.user.get_vip_info(credential=cred)
        print("[whoami] musicid =", getattr(cred, "musicid", "?"))
        print("[whoami] vip:", dump(info, 300))

        home = await client.user.get_homepage(str(getattr(cred, "str_musicid", cred.musicid)), credential=cred)
        print("[whoami] homepage:", dump(home, 300))


async def _print_songs(songs, title: str, limit: int) -> None:
    print(f"== {title} （{len(songs)} 首，显示前 {limit}）==")
    for i, s in enumerate(songs[:limit], 1):
        mid = getattr(s, "mid", None) or getattr(s, "songmid", None)
        name = getattr(s, "name", None) or getattr(s, "title", None) or "?"
        singers = getattr(s, "singer", None) or getattr(s, "singers", None)
        who = ""
        if isinstance(singers, list):
            who = " / ".join(str(getattr(x, "name", x)) for x in singers)
        elif singers:
            who = str(getattr(singers, "name", singers))
        print(f"  {i:2d}. {name}  —  {who}   [{mid}]")


async def cmd_guess(limit: int) -> None:
    cred = load_cred()
    if not cred:
        print("[guess] 未登录，先跑 login")
        return
    async with new_client(cred) as client:
        res = await client.recommend.get_guess_recommend(credential=cred)
        items = None
        for attr in ("songs", "song", "data", "list", "items"):
            v = getattr(res, attr, None)
            if v:
                items = v
                break
        if items is None:
            print("[guess] 结构不认识，原始返回：", dump(res, 800))
            return
        await _print_songs(list(items), "猜你喜欢", limit)


async def cmd_favs(limit: int) -> None:
    cred = load_cred()
    if not cred:
        print("[favs] 未登录，先跑 login")
        return
    euin = str(getattr(cred, "str_musicid", None) or cred.musicid)
    async with new_client(cred) as client:
        page = await client.user.get_fav_song(euin, page=1, num=max(limit, 10), credential=cred)
        items = getattr(page, "songs", None) or getattr(page, "data", None)
        if items is None:
            print("[favs] 结构不认识，原始返回：", dump(page, 800))
            return
        await _print_songs(list(items), "我喜欢(红心)", limit)


async def cmd_search(keyword: str, limit: int) -> None:
    async with new_client(load_cred()) as client:
        res = await client.search.search_by_type(keyword, num=max(limit, 10))
        items = getattr(res, "song", None) or getattr(res, "songs", None) or getattr(res, "data", None)
        if items is None:
            print("[search] 结构不认识，原始返回：", dump(res, 800))
            return
        await _print_songs(list(items), f"搜索 {keyword}", limit)


# ---------------------------------------------------------------- 播放

async def pick_url(client: Client, cred: Credential | None, mid: str, want: str | None) -> tuple[str, str]:
    chain = [q for q in QUALITY_CHAIN if q.name == want] or QUALITY_CHAIN if want else QUALITY_CHAIN
    cdn_dispatch = await client.song.get_cdn_dispatch()
    cdn = random.choice(list(cdn_dispatch.sip))
    for q in chain:
        await asyncio.sleep(COOLDOWN)
        data = await client.song.get_song_urls([SongFileInfo(mid=mid)], file_type=q, credential=cred)
        for info in (getattr(data, "data", None) or []):
            purl = getattr(info, "purl", None)
            if purl:
                return q.name, cdn + purl
    return "", ""


async def cmd_play(mid: str, quality: str | None, seconds: int) -> None:
    cred = load_cred()
    async with new_client(cred) as client:
        name, url = await pick_url(client, cred, mid, quality)
    if not url:
        print("[play] 没拿到播放地址（可能是 VIP 曲目/版权限制/登录态失效）")
        return
    print(f"[play] 音质={name} 地址长度={len(url)}")
    if shutil.which("mpv"):
        cmd = ["mpv", "--no-video", "--really-quiet", "--msg-level=all=warn"]
        if seconds:
            cmd.append(f"--length={seconds}")
        cmd.append(url)
    elif shutil.which("ffplay"):
        cmd = ["ffplay", "-nodisp", "-autoexit", "-loglevel", "error"]
        if seconds:
            cmd += ["-t", str(seconds)]
        cmd.append(url)
    else:
        print("[play] 没有 mpv/ffplay，无法播放")
        return
    print("[play] 启动播放器:", " ".join(cmd[:3]), "…")
    p = subprocess.Popen(cmd)
    print(f"[play] pid={p.pid}（流式播放，不落盘）")
    if seconds:
        try:
            p.wait(timeout=seconds + 20)
        except subprocess.TimeoutExpired:
            p.kill()
        print(f"[play] 播放结束，退出码 {p.returncode}")


# ---------------------------------------------------------------- main

def main() -> None:
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("login"); p.add_argument("kind", nargs="?", default="mobile", choices=["qq", "wx", "mobile"])
    sub.add_parser("whoami")
    for name in ("guess", "favs"):
        sp = sub.add_parser(name); sp.add_argument("-n", type=int, default=10)
    sp = sub.add_parser("search"); sp.add_argument("keyword"); sp.add_argument("-n", type=int, default=10)
    sp = sub.add_parser("play"); sp.add_argument("mid")
    sp.add_argument("--quality", default=None); sp.add_argument("--seconds", type=int, default=20)
    a = ap.parse_args()

    if a.cmd == "login":
        asyncio.run(cmd_login(a.kind))
    elif a.cmd == "whoami":
        asyncio.run(cmd_whoami())
    elif a.cmd == "guess":
        asyncio.run(cmd_guess(a.n))
    elif a.cmd == "favs":
        asyncio.run(cmd_favs(a.n))
    elif a.cmd == "search":
        asyncio.run(cmd_search(a.keyword, a.n))
    elif a.cmd == "play":
        asyncio.run(cmd_play(a.mid, a.quality, a.seconds))
    else:
        ap.print_help(); sys.exit(1)


if __name__ == "__main__":
    main()
