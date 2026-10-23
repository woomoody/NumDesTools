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
  songs:daily = 首页 feed 的每日30首卡片歌单；songs:radar = 私人雷达（两者不同）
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

# 每一档都给出"降级顺序"：先按用户要的档位试，拿不到就往下退，绝不因为档位不可用就放不出声。
# 实际用的档位会回报给界面（播放条会显示 [MP3_128] 这类标记），不偷偷换。
QUALITY_CHAIN = {
    "auto": [SongFileType.FLAC, SongFileType.MP3_320, SongFileType.MP3_128],
    "sq": [SongFileType.FLAC, SongFileType.MP3_320, SongFileType.MP3_128],
    "hq": [SongFileType.MP3_320, SongFileType.MP3_128],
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


for _stream in (sys.stdout, sys.stderr):
    # Windows 管道默认走控制台代码页（GBK），Rust 侧按 UTF-8 读会乱码甚至读断
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass


def log(msg: str) -> None:
    # 日志写失败（管道被关等）不能连累业务线程，例如扫码登录线程
    try:
        print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)
    except Exception:  # noqa: BLE001
        pass


# ---------------------------------------------------------------- 领域逻辑

def _song_dict(s) -> dict:
    singers = getattr(s, "singer", None) or getattr(s, "singers", None)
    if isinstance(singers, list):
        who = " / ".join(str(getattr(x, "name", x)) for x in singers)
    else:
        who = str(getattr(singers, "name", "")) if singers else ""
    album = getattr(s, "album", None)
    # 封面：Song/Album 上 cover_url() 是方法，返回免登录的 300x300 jpg
    cover = ""
    for obj in (album, s):
        try:
            u = obj.cover_url() if obj is not None else ""
        except Exception:
            u = ""
        if u:
            cover = str(u)
            break
    return {
        "id": int(getattr(s, "id", 0) or 0),
        "mid": getattr(s, "mid", None) or getattr(s, "songmid", None) or "",
        "name": getattr(s, "name", None) or getattr(s, "title", None) or "?",
        "singer": who,
        "album": getattr(album, "name", "") if album else (getattr(s, "album_name", "") or ""),
        "duration": int(getattr(s, "interval", 0) or getattr(s, "duration", 0) or 0),
        "type": int(getattr(s, "type", 1) or 1),
        "cover": cover,
    }


def _pick_list(res) -> list | None:
    for attr in ("songs", "song", "data", "list", "items", "reco_songs"):
        v = getattr(res, attr, None)
        if v:
            return list(v)
    return None


def _nick_of(d: dict) -> str:
    """从返回里尽量抠出昵称（不同接口字段名不一样）"""
    cands = [d]
    for k in ("userinfo", "base_info", "creator"):
        if isinstance(d.get(k), dict):
            cands.append(d[k])
    for c in cands:
        for k in ("nick", "nickname", "nick_name", "name", "title"):
            v = c.get(k)
            if isinstance(v, str) and v.strip():
                return v.strip()
    return ""


async def api_state() -> dict:
    """登录态 + 账号信息（界面要常显：是谁登着、是不是会员）"""
    cred = load_cred()
    if not cred:
        return {"logged_in": False}
    out = {
        "logged_in": True,
        "musicid": getattr(cred, "musicid", None),
        "nick": "",
        "svip": 0,
        "vip": None,
    }
    try:
        async with client(cred) as c:
            info = await c.user.get_vip_info(credential=cred)
            d = info.model_dump() if hasattr(info, "model_dump") else {}
            out["vip"] = d or None
            out["svip"] = int(d.get("svip") or 0)
            out["nick"] = _nick_of(d)
            if not out["nick"]:
                # 会员接口里没有就翻主页
                try:
                    euin = str(getattr(cred, "encrypt_uin", None) or cred.musicid)
                    hp = await c.user.get_homepage(euin)
                    out["nick"] = _nick_of(hp.model_dump() if hasattr(hp, "model_dump") else {})
                except Exception:  # noqa: BLE001
                    pass
    except Exception as e:  # noqa: BLE001
        out["vip_error"] = f"{type(e).__name__}: {e}"
    return out


async def api_tree() -> list[dict]:
    """QQ 音乐库的根结构（分区与名称照搬 QQ，不自造）。

    kind=folder 的节点点进去还有一层；kind=songs 直接是歌。
    """
    return [
        {"id": "songs:guess", "name": "猜你喜欢", "kind": "songs", "group": "推荐"},
        {"id": "songs:daily", "name": "每日30首", "kind": "songs", "group": "推荐"},
        {"id": "songs:newsong", "name": "推荐新歌", "kind": "songs", "group": "推荐"},
        {"id": "songs:radar", "name": "私人雷达", "kind": "songs", "group": "推荐"},
        {"id": "songs:favs", "name": "我喜欢", "kind": "songs", "group": "我的音乐"},
        {"id": "folder:mylists", "name": "自建歌单", "kind": "folder", "group": "我的音乐"},
        {"id": "folder:favlists", "name": "收藏的歌单", "kind": "folder", "group": "我的音乐"},
        # 注：「收藏的专辑」接口在库里对不上真实返回（UserFavAlbumResponse 校验失败），
        # 与其放个点了报错的节点，不如不放。
        {"id": "folder:singers", "name": "关注的歌手", "kind": "folder", "group": "我的音乐"},
        {"id": "folder:top", "name": "排行榜", "kind": "folder", "group": "排行榜"},
        {"id": "folder:reclists", "name": "推荐歌单", "kind": "folder", "group": "歌单"},
    ]


_LIKE_DIRID = 201  # 「我喜欢」在自建歌单里会重复出现，单独作为固定项


# 猜你喜欢是"电台"：每次调用服务器给 5 首全新的（实测连调 4 次 20 首零重复）。
# 这里做成本地批次 + 已播集合，对上层"一次一首"，跟 QQ 的沉浸刷歌一致。
_GUESS: dict = {"batch": [], "seen": set()}


async def api_next_guess(seen: str = "", n: int = 5) -> dict:
    """猜你喜欢：一次给一批（默认 5 首），本会话内不重复。

    服务器每次调用给 5 首全新的（实测连调 4 次 20 首零重复），这里攒成批次发，
    上层"播完这批再取下一批"即可，跟 QQ 一样不会循环。
    """
    cred = load_cred()
    if not cred:
        raise RuntimeError("未登录")
    seen_set = set(_GUESS["seen"]) | {m for m in (seen or "").split(",") if m}
    out: list = []
    async with client(cred) as c:
        for _ in range(8):  # 最多补 8 批，够凑满
            picked = {getattr(s, "mid", "") for s in out}
            _GUESS["batch"] = [
                s
                for s in _GUESS["batch"]
                if getattr(s, "mid", "") and getattr(s, "mid", "") not in seen_set
                and getattr(s, "mid", "") not in picked
            ]
            while _GUESS["batch"] and len(out) < n:
                song = _GUESS["batch"].pop(0)
                _GUESS["seen"].add(getattr(song, "mid", ""))
                out.append(song)
            if len(out) >= n:
                break
            await asyncio.sleep(COOLDOWN)
            r = await c.recommend.get_guess_recommend(credential=cred)
            _GUESS["batch"] = list(getattr(r, "songs", None) or [])
    if not out:
        raise RuntimeError("猜你喜欢暂时取不到新歌")
    return {"songs": [_song_dict(s) for s in out], "left": len(_GUESS["batch"])}


_DAILY_CACHE: dict[str, object] = {}  # {"id": 歌单id, "day": 日期}


async def _daily_playlist_id(c) -> str:
    """「每日30首」在 QQ 里是一张每天更新的卡片，卡片 id 就是歌单 id。

    首页 feed 里 title=每日30首 的那张卡（trace 含 daily30）才是它；
    recommend.get_radar_recommend 是「私人雷达」，两码事。
    """
    import time as _t

    today = _t.strftime("%Y-%m-%d")
    if _DAILY_CACHE.get("day") == today and _DAILY_CACHE.get("id"):
        return str(_DAILY_CACHE["id"])
    feed = await c.recommend.get_home_feed(page=1)
    d = feed.model_dump() if hasattr(feed, "model_dump") else {}

    def walk(o):
        if isinstance(o, dict):
            title = (o.get("title") or "").strip()
            trace = str(o.get("trace") or "")
            if title == "每日30首" and o.get("id"):
                return str(o["id"])
            if "daily30" in trace and o.get("id"):
                return str(o["id"])
            for v in o.values():
                r = walk(v)
                if r:
                    return r
        elif isinstance(o, list):
            for v in o:
                r = walk(v)
                if r:
                    return r
        return None

    pid = walk(d)
    if not pid:
        raise RuntimeError("首页 feed 里没找到「每日30首」卡片")
    _DAILY_CACHE.update({"id": pid, "day": today})
    return pid


async def api_children(node: str) -> dict:
    """展开一级：folder:* → 子节点列表；其它 → 歌曲列表。"""
    if not node.startswith("folder:"):
        return {"kind": "songs", "items": await api_list(node, 50)}

    cred = load_cred()
    if not cred:
        raise RuntimeError("未登录")
    euin = str(getattr(cred, "str_musicid", None) or cred.musicid)
    enc_u = str(getattr(cred, "encrypt_uin", None) or euin)
    items: list[dict] = []
    async with client(cred) as c:
        await asyncio.sleep(COOLDOWN)
        if node == "folder:mylists":
            r = await c.user.get_created_songlist(cred.musicid, credential=cred)
            for pl in (getattr(r, "playlists", None) or [])[:60]:
                d = pl.model_dump() if hasattr(pl, "model_dump") else {}
                if d.get("dirid") == _LIKE_DIRID:  # 我喜欢 已有固定项
                    continue
                items.append({
                    "id": f"pl:{d.get('id')}", "name": (d.get("title") or "").strip(),
                    "kind": "songs", "count": d.get("songnum"),
                })
        elif node == "folder:favlists":
            # 收藏类接口要的是加密 uin（encrypt_uin），不是 musicid
            page = await c.user.get_fav_songlist(enc_u, page=1, num=60, credential=cred)
            # 库的返回字段叫 playlists（不是 songlists）；这个账号目前 total=0，所以是空列表
            for pl in (getattr(page, "playlists", None) or []):
                d = pl.model_dump() if hasattr(pl, "model_dump") else {}
                items.append({
                    "id": f"pl:{d.get('id') or d.get('dissid')}",
                    "name": (d.get("title") or d.get("name") or d.get("dissname") or "").strip(),
                    "kind": "songs",
                    "count": d.get("songnum") or d.get("song_num"),
                })
        elif node == "folder:singers":
            page = await c.user.get_follow_singers(enc_u, page=1, num=60, credential=cred)
            for sg in (getattr(page, "users", None) or []):
                d = sg.model_dump() if hasattr(sg, "model_dump") else {}
                mid = d.get("mid")
                items.append({
                    "id": f"singer:{mid}",
                    "name": (d.get("name") or "").strip(),
                    "kind": "songs",
                })
        elif node == "folder:top":
            cat = await c.top.get_category()
            d = cat.model_dump() if hasattr(cat, "model_dump") else {}
            for group in d.get("group") or []:
                for it in group.get("toplist") or []:
                    items.append({
                        "id": f"top:{it.get('id')}",
                        "name": (it.get("name") or "").strip(),
                        "kind": "songs",
                    })
        elif node == "folder:reclists":
            r = await c.recommend.get_recommend_songlist(page=1, num=30)
            for pl in (getattr(r, "songlists", None) or []):
                d = pl.model_dump() if hasattr(pl, "model_dump") else {}
                items.append({
                    "id": f"pl:{d.get('id')}",
                    "name": (d.get("title") or "").strip(),
                    "kind": "songs", "count": d.get("songnum"),
                })
    # 过滤空名/空 id，名字保持 QQ 原样
    items = [i for i in items if i.get("name") and i.get("id") and not i["id"].endswith("None")]
    return {"kind": "folder", "items": items}


async def api_list(which: str, limit: int) -> list[dict]:
    cred = load_cred()
    if not cred:
        raise RuntimeError("未登录")
    euin = str(getattr(cred, "str_musicid", None) or cred.musicid)
    async with client(cred) as c:
        if which in ("songs:guess", "guess"):
            res = await c.recommend.get_guess_recommend(credential=cred)
            items = _pick_list(res)
        elif which == "songs:newsong":
            res = await c.recommend.get_recommend_newsong(type=5)
            items = _pick_list(res)
        elif which == "songs:daily":
            pid = await _daily_playlist_id(c)
            res = await c.songlist.get_detail(int(pid), num=30, page=1)
            items = list(getattr(res, "songs", None) or [])
        elif which == "songs:radar":
            songs: list = []
            for pg in (1, 2, 3):
                r = await c.recommend.get_radar_recommend(page=pg)
                songs.extend(_pick_list(r))
            items = songs
        elif which.startswith("album:"):
            res = await c.album.get_song(which.split(":", 1)[1], num=max(limit, 30), page=1)
            items = _pick_list(res)
        elif which.startswith("singer:"):
            res = await c.singer.get_songs_list(which.split(":", 1)[1], num=max(limit, 30), page=1)
            items = list(getattr(res, "song_list", None) or [])  # 歌手页字段叫 song_list
        elif which.startswith("top:"):
            res = await c.top.get_detail(int(which.split(":", 1)[1]), num=max(limit, 30), page=1)
            items = _pick_list(res)
        elif which in ("songs:favs", "favs"):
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
            # 实测：取消红心只有 unlike_song + type=13 真生效（type=1 会返回 True 但什么都不做；
            # del_songs(dirid=201) 同样返回 True 却不生效）。
            ok = False
            for label, fn in (
                ("unlike_song(13)", lambda: c.songlist.unlike_song([(song_id, 13)], credential=cred)),
                ("del_songs(201,13)", lambda: c.songlist.del_songs(LIKE_DIRID, [(song_id, 13)], credential=cred)),
                ("unlike_song(原类型)", lambda: c.songlist.unlike_song(info, credential=cred)),
            ):
                try:
                    if await fn():
                        ok = True
                        log(f"[like] 取消红心用 {label} 已发出")
                        break
                except Exception as e:  # noqa: BLE001
                    log(f"[like] {label} 失败: {type(e).__name__}: {e}")
    # 注意：True 只代表"请求被接受"，服务端有约 2 秒延迟；界面会过几秒再核对一次红心状态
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
    want = (quality or "auto").strip()
    chain = QUALITY_CHAIN.get(want) or QUALITY_CHAIN["auto"]
    # 用户要的档位对应的档名（用来判断有没有降档：要 STD 拿到 MP3_128 不算降）
    want_tier = {"sq": "FLAC", "hq": "MP3_320", "std": "MP3_128"}.get(want)
    async with client(cred) as c:
        cdn = random.choice(list((await c.song.get_cdn_dispatch()).sip))
        for qt in chain:
            await asyncio.sleep(COOLDOWN)
            data = await c.song.get_song_urls([SongFileInfo(mid=mid)], file_type=qt, credential=cred)
            for info in (getattr(data, "data", None) or []):
                purl = getattr(info, "purl", None)
                if purl:
                    note = None
                    if want_tier and qt.name != want_tier:
                        note = f"该曲没有 {want.upper()} 档，已用 {qt.name} 播放"
                    return {"quality": qt.name, "url": cdn + purl, "note": note}
    raise RuntimeError("没有可用播放地址（该曲可能受会员/版权限制）")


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
    "/tree": lambda q: api_tree(),
    "/children": lambda q: api_children(q["node"][0]),
    "/next/guess": lambda q: api_next_guess(
        q.get("seen", [""])[0], int(q.get("n", ["5"])[0])
    ),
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


def _pid_alive(pid: int) -> bool:
    """Windows 上判断进程是否还在（不引入 psutil）。取不到句柄 = 已退出。"""
    import ctypes

    k32 = ctypes.windll.kernel32
    h = k32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return False
    try:
        code = ctypes.c_ulong()
        if not k32.GetExitCodeProcess(h, ctypes.byref(code)):
            return True
        return code.value == 259  # STILL_ACTIVE
    finally:
        k32.CloseHandle(h)


def _exit_with_parent(pid: int) -> None:
    """TUI 被直接关窗/强杀时 Rust 的 Drop 不会跑，后端靠这个自尽，免得变成孤儿。"""

    def watch() -> None:
        while _pid_alive(pid):
            time.sleep(2)
        log(f"父进程 {pid} 已退出，后端自行退出")
        _cleanup_port_file()
        os._exit(0)

    threading.Thread(target=watch, daemon=True, name="parent-watch").start()


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=0)
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--parent-pid", type=int, default=0, help="该进程退出后后端自行退出")
    a = ap.parse_args()
    if a.parent_pid:
        _exit_with_parent(a.parent_pid)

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
