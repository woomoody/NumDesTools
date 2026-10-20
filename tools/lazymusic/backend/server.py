"""lazymusic 后端：QQMusicApi 的薄 HTTP 服务（只绑 127.0.0.1）。

TUI 通过它取歌单/播放地址/歌词/二维码；**播放地址每次实时取，不缓存、不落盘**。
刻意保持低风控形态：无并发批量、请求间有冷却。

启动: python server.py [--port 0]
     --port 0 = 自动选端口，就绪后 stdout 打印: LAZYMUSIC_BACKEND_READY port=NNNN

接口（全部 GET，JSON）:
  /state                      {logged_in, musicid, vip{...}}
  /login/qr                   {qr_text, qr_png}      二维码内容串 + 落盘 PNG 路径
  /login/status               {status: waiting|done|expired|error, musicid?}
  /lists                      [{id, name}]            猜你喜欢 / 红心 / 每日30首
  /list/<id>?limit=N          [{mid, name, singer, album, duration}]
  /search?q=..&limit=N        [{mid, name, singer, album, duration}]
  /play?mid=..&quality=auto   {quality, url}          auto=sq优先, sq=只要无损, hq=320, std=128
  /lyric?mid=..               {text}
  /like?id=..&type=1&on=1|0   收藏/取消收藏到「我喜欢」
"""

from __future__ import annotations

import argparse
import asyncio
import json
import os
import random
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from qqmusic_api import Client, Credential
from qqmusic_api.models.login import QRLoginType
from qqmusic_api.modules.login_utils import QRCodeLoginSession
from qqmusic_api.modules.song import SongFileInfo, SongFileType

HERE = Path(__file__).resolve().parent  # 源码目录（进仓库）

# 运行产物（登录态 / 设备指纹 / 二维码）放本机用户目录，不进仓库
HOME = Path(os.environ.get("LAZYMUSIC_HOME")
            or Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "lazymusic")
HOME.mkdir(parents=True, exist_ok=True)
CRED = HOME / "credential.json"
DEVICE = HOME / "device.json"
QRDIR = HOME / "qrcode"

COOLDOWN = 0.8  # 秒：请求间隔下限（低风控形态）

LIKE_DIRID = 201  # 「我喜欢」的 dirid（实测取消收藏要走这个）

QUALITY_CHAIN = {
    "auto": [SongFileType.FLAC, SongFileType.MP3_320, SongFileType.MP3_128],
    "sq": [SongFileType.FLAC],
    "hq": [SongFileType.MP3_320],
    "std": [SongFileType.MP3_128],
}

# ---------------------------------------------------------------- 凭据

_cred_lock = threading.Lock()
_login_state: dict = {"status": "idle", "qr_text": None, "qr_png": None}


def load_cred() -> Credential | None:
    if not CRED.exists():
        return None
    try:
        return Credential.model_validate_json(CRED.read_text(encoding="utf-8"))
    except Exception as e:  # noqa: BLE001
        log(f"[cred] 读取失败: {type(e).__name__}: {e}")
        return None


def save_cred(cred: Credential) -> None:
    with _cred_lock:
        CRED.write_text(cred.model_dump_json(indent=2), encoding="utf-8")
    log("[cred] 登录态已保存")


def qr_text_from_png(data: bytes) -> str:
    """把 QQ 返回的二维码 PNG 解回内容串（用 zxing 解码，最稳）。

    QQ 的二维码是图片字节，库里不给内容串；TUI 需要内容串才能自己重画。
    """
    import io

    from PIL import Image
    import zxingcpp

    img = Image.open(io.BytesIO(data))
    res = zxingcpp.read_barcode(img)
    if res is None:
        # 小图偶尔需要放大后再解
        big = img.convert("L").resize((img.width * 4, img.height * 4), Image.NEAREST)
        res = zxingcpp.read_barcode(big)
    return res.text if res else ""


def _cleanup_port_file() -> None:
    try:
        (HOME / "backend.port").unlink(missing_ok=True)
    except Exception:  # noqa: BLE001
        pass


def client(cred: Credential | None = None) -> Client:
    return Client(cred, device_path=str(DEVICE))


def log(msg: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


# ---------------------------------------------------------------- 领域逻辑

def _song_dict(s) -> dict:
    singers = getattr(s, "singer", None) or getattr(s, "singers", None)
    if isinstance(singers, list):
        who = " / ".join(str(getattr(x, "name", x)) for x in singers)
    else:
        who = str(getattr(singers, "name", "")) if singers else ""
    album = getattr(s, "album", None)
    return {
        "id": int(getattr(s, "id", 0) or 0),
        "mid": getattr(s, "mid", None) or getattr(s, "songmid", None) or "",
        "name": getattr(s, "name", None) or getattr(s, "title", None) or "?",
        "singer": who,
        "album": getattr(album, "name", "") if album else (getattr(s, "album_name", "") or ""),
        "duration": int(getattr(s, "interval", 0) or getattr(s, "duration", 0) or 0),
        "type": int(getattr(s, "type", 1) or 1),
    }


def _pick_list(res) -> list | None:
    for attr in ("songs", "song", "data", "list", "items", "reco_songs"):
        v = getattr(res, attr, None)
        if v:
            return list(v)
    return None


async def api_state() -> dict:
    cred = load_cred()
    if not cred:
        return {"logged_in": False}
    out = {"logged_in": True, "musicid": getattr(cred, "musicid", None), "vip": None}
    try:
        async with client(cred) as c:
            info = await c.user.get_vip_info(credential=cred)
            out["vip"] = json.loads(info.model_dump_json()) if hasattr(info, "model_dump_json") else None
    except Exception as e:  # noqa: BLE001
        out["vip_error"] = f"{type(e).__name__}: {e}"
    return out


async def api_lists() -> list[dict]:
    """来源清单：三个固定来源 + 我创建/收藏的歌单（歌单 id 形如 pl:<id>）。"""
    # 分区沿用 QQ 音乐自己的叫法（推荐 / 我的音乐），名称一律照搬 QQ，不自造
    items: list[dict] = [
        {"id": "guess", "name": "猜你喜欢", "group": "推荐"},
        {"id": "daily", "name": "每日30首", "group": "推荐"},
    ]
    seen_names = {i["name"] for i in items}
    cred = load_cred()
    if not cred:
        return items
    try:
        async with client(cred) as c:
            await asyncio.sleep(COOLDOWN)
            r = await c.user.get_created_songlist(cred.musicid, credential=cred)
            playlists = getattr(r, "playlists", None) or []
            for pl in playlists[:30]:
                d = pl.model_dump() if hasattr(pl, "model_dump") else {}
                pid = d.get("id")
                title = (d.get("title") or "").strip()
                num = d.get("songnum")
                if not pid or not title or title in seen_names:
                    continue
                # 歌单名一律用 QQ 音乐自己的叫法，不加前缀、不加工；同名只留一个
                seen_names.add(title)
                items.append(
                    {"id": f"pl:{pid}", "name": title, "count": num, "group": "我的音乐"}
                )
    except Exception as e:  # noqa: BLE001
        log(f"[lists] 歌单拉取失败: {type(e).__name__}: {e}")
    return items


async def api_list(which: str, limit: int) -> list[dict]:
    cred = load_cred()
    if not cred:
        raise RuntimeError("未登录")
    euin = str(getattr(cred, "str_musicid", None) or cred.musicid)
    async with client(cred) as c:
        if which == "guess":
            res = await c.recommend.get_guess_recommend(credential=cred)
            items = _pick_list(res)
        elif which == "favs":
            page = await c.user.get_fav_song(euin, page=1, num=max(limit, 10), credential=cred)
            items = _pick_list(page)
        elif which == "daily":
            # “每日30首” = 雷达推荐，每页 10 首，翻 3 页凑 30
            picked: list = []
            for page_no in (1, 2, 3):
                await asyncio.sleep(COOLDOWN)
                res = await c.recommend.get_radar_recommend(page=page_no)
                songs = getattr(res, "songs", None) or []
                if not songs:
                    break
                picked.extend(songs)
                if len(picked) >= 30 or not getattr(res, "has_more", False):
                    break
            items = picked
        elif which.startswith("pl:"):
            try:
                pl_id = int(which[3:])
            except ValueError as e:
                raise RuntimeError(f"歌单 id 不合法: {which}") from e
            await asyncio.sleep(COOLDOWN)
            res = await c.songlist.get_detail(pl_id, num=min(max(limit, 10), 60), page=1)
            songs = getattr(res, "songs", None) or []
            items = songs
        else:
            raise RuntimeError(f"未知列表 {which}")
    if items is None:
        return []
    return [_song_dict(s) for s in items[:limit]]


async def api_like(song_id: int, song_type: int, on: bool) -> dict:
    """收藏/取消收藏到「我喜欢」。"""
    cred = load_cred()
    if not cred:
        raise RuntimeError("未登录")
    if song_id <= 0:
        raise RuntimeError("缺少歌曲 id（列表数据里没带 id）")
    async with client(cred) as c:
        await asyncio.sleep(COOLDOWN)
        info = [(song_id, song_type or 1)]
        if on:
            ok = await c.songlist.like_song(info, credential=cred)
        else:
            # 取消收藏：del_songs(dirid=201) 是实测有效的那条；unlike_song 作为兜底
            ok = False
            try:
                ok = await c.songlist.del_songs(LIKE_DIRID, info, credential=cred)
            except Exception as e:  # noqa: BLE001
                log(f"[like] del_songs 失败: {type(e).__name__}: {e}")
            if not ok:
                try:
                    ok = await c.songlist.unlike_song(info, credential=cred)
                except Exception as e:  # noqa: BLE001
                    log(f"[like] unlike_song 失败: {type(e).__name__}: {e}")
    return {"ok": bool(ok), "liked": on, "song_id": song_id}



async def api_search(q: str, limit: int) -> list[dict]:
    async with client(load_cred()) as c:
        await asyncio.sleep(COOLDOWN)
        res = await c.search.search_by_type(q, num=max(limit, 10))
        items = _pick_list(res) or []
    return [_song_dict(s) for s in items[:limit]]


async def api_play(mid: str, quality: str) -> dict:
    cred = load_cred()
    if not cred:
        raise RuntimeError("未登录")
    chain = QUALITY_CHAIN.get(quality) or QUALITY_CHAIN["auto"]
    async with client(cred) as c:
        cdn = random.choice(list((await c.song.get_cdn_dispatch()).sip))
        for qt in chain:
            await asyncio.sleep(COOLDOWN)
            data = await c.song.get_song_urls([SongFileInfo(mid=mid)], file_type=qt, credential=cred)
            for info in (getattr(data, "data", None) or []):
                purl = getattr(info, "purl", None)
                if purl:
                    return {"quality": qt.name, "url": cdn + purl}
    raise RuntimeError("没有可用播放地址（VIP 限制/版权/登录态失效）")


async def api_lyric(mid: str) -> dict:
    async with client(load_cred()) as c:
        await asyncio.sleep(COOLDOWN)
        res = await c.lyric.get_lyric(mid, trans=True)
        text = getattr(res, "lyric", None) or getattr(res, "text", None) or ""
        trans = getattr(res, "trans", None) or ""
    return {"text": text, "trans": trans}


# ---------------------------------------------------------------- 登录会话

def start_qr_login(kind: str) -> None:
    if _login_state.get("status") == "waiting":
        return

    def run() -> None:
        async def flow() -> None:
            async with client() as c:
                session = QRCodeLoginSession(c.login, QRLoginType[kind.upper()],
                                             interval=2.0, timeout_seconds=300.0)
                qr = await session.get_qrcode()
                QRDIR.mkdir(exist_ok=True)
                png = Path(qr.save(QRDIR))
                # qr.data 是 bytes（QR 内容），JSON 传不出去 → 解码成字符串给 TUI 画
                # qr.data 是 PNG 图片字节：解码出内容串给 TUI 自己画
                text = ""
                try:
                    text = qr_text_from_png(bytes(qr.data))
                except Exception as e:  # noqa: BLE001
                    log(f"[qr] 解码失败: {type(e).__name__}: {e}")
                _login_state.update(status="waiting", qr_text=text, qr_png=str(png))
                log(f"[qr] 等待扫码，二维码: {png}")
                try:
                    cred = await session.wait_qrcode_login()
                except Exception as e:  # noqa: BLE001
                    _login_state.update(status="expired", error=f"{type(e).__name__}: {e}")
                    log(f"[qr] 失败/超时: {e}")
                    return
                if cred:
                    save_cred(cred)
                    _login_state.update(status="done", musicid=getattr(cred, "musicid", None))
                    log(f"[qr] 登录成功 musicid={getattr(cred, 'musicid', None)}")
                else:
                    _login_state.update(status="expired")
        try:
            asyncio.run(flow())
        except Exception as e:  # noqa: BLE001
            _login_state.update(status="error", error=f"{type(e).__name__}: {e}")
            log(f"[qr] 异常: {e}")

    _login_state.update(status="starting", qr_text=None, qr_png=None, error=None)
    threading.Thread(target=run, daemon=True).start()


def login_status() -> dict:
    st = dict(_login_state)
    st.pop("qr_text", None)
    if st.get("status") not in ("idle", "starting", "waiting", "done", "expired", "error"):
        st["status"] = "idle"
    if load_cred() and st.get("status") in ("idle", "expired"):
        st["logged_in"] = True
    return st


# ---------------------------------------------------------------- HTTP

ROUTES = {
    "/state": lambda q: api_state(),
    "/lists": lambda q: api_lists(),
    "/search": lambda q: api_search(q["q"][0], int(q.get("limit", ["30"])[0])),
    "/play": lambda q: api_play(q["mid"][0], q.get("quality", ["auto"])[0]),
    "/lyric": lambda q: api_lyric(q["mid"][0]),
    "/like": lambda q: api_like(
        int(q.get("id", ["0"])[0]),
        int(q.get("type", ["1"])[0]),
        q.get("on", ["1"])[0] not in ("0", "false", "no"),
    ),
}


class Handler(BaseHTTPRequestHandler):
    server_version = "lazymusic/0.1"

    def log_message(self, fmt: str, *args) -> None:  # 默认会把每条请求写 stderr，太吵
        pass

    def _send(self, code: int, payload) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:  # noqa: N802
        u = urlparse(self.path)
        q = parse_qs(u.query)
        try:
            if u.path == "/login/qr":
                kind = q.get("type", ["mobile"])[0]
                start_qr_login(kind)
                deadline = time.time() + 20
                while not _login_state.get("qr_text") and time.time() < deadline:
                    time.sleep(0.2)
                self._send(200, {"status": _login_state.get("status"),
                                 "qr_text": _login_state.get("qr_text") or "",
                                 "qr_png": _login_state.get("qr_png")})
                return
            if u.path == "/login/status":
                self._send(200, login_status())
                return
            if u.path.startswith("/list/"):
                which = u.path[len("/list/"):]
                limit = int(q.get("limit", ["50"])[0])
                self._send(200, {"songs": asyncio.run(api_list(which, limit))})
                return
            fn = ROUTES.get(u.path)
            if not fn:
                self._send(404, {"error": f"未知路径 {u.path}"})
                return
            self._send(200, asyncio.run(fn(q)))
        except Exception as e:  # noqa: BLE001
            self._send(500, {"error": f"{type(e).__name__}: {e}"})


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=0)
    ap.add_argument("--host", default="127.0.0.1")
    a = ap.parse_args()

    srv = ThreadingHTTPServer((a.host, a.port), Handler)
    port = srv.server_address[1]
    # 双通道就绪信号：stdout（可能被管道/缓冲坑）+ 端口文件（TUI 也会看它）
    port_file = HOME / "backend.port"
    try:
        port_file.write_text(str(port), encoding="utf-8")
    except Exception as e:  # noqa: BLE001
        log(f"写端口文件失败: {e}")
    log(f"lazymusic backend 就绪，监听 {a.host}:{port}")
    print(f"LAZYMUSIC_BACKEND_READY port={port}", flush=True)
    if not CRED.exists():
        log("提示：尚未登录，先请求 /login/qr 扫码")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        log("退出")
    finally:
        _cleanup_port_file()
        sys.exit(0)


if __name__ == "__main__":
    main()
