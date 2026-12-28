import asyncio
import datetime
import gc
import json
import os
import random
import re
import string
import sys
import time
import traceback
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Set

import openpyxl
from fastapi import FastAPI, Request, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse, JSONResponse, PlainTextResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles

import db

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
COAPPEAR_FILE = BASE_DIR / "共演表.xlsx"
CHARACTER_FILE = BASE_DIR / "キャラ表2.xlsx"

GHOST_SUBSTITUTE_SECONDS = 60       # 1分間切断でゴーストAI代打ちへ移行
AUTO_LEAVE_AFTER_GHOST_SECONDS = 180  # 代打ち移行後、さらに3分間切断で部屋を退出
GLOBAL_CHAT_TTL_SECONDS = 86400
ALLOWED_CHAT_REACTIONS = {"👍", "❤️", "😂", "👏", "😮", "🔥"}
SHOP_REACTION_PACKS = {
    "react_pack_cheer": {
        "name": "お祝い＆応援リアクション",
        "cost": 30,
        "emojis": ["🎉", "✨", "💯", "🙏"],
    },
    "react_pack_emotion": {
        "name": "感情＆ネタリアクション",
        "cost": 30,
        "emojis": ["😭", "🥺", "🤣", "🤯"],
    },
}
ALL_SHOP_REACTION_EMOJIS = {
    em for p in SHOP_REACTION_PACKS.values() for em in p["emojis"]
}
DECK_SLOT_COST = 30
ANIME_AD_COST = 30
ANIME_AD_DURATION_SEC = 3 * 3600
MAX_ACTIVE_ANIME_ADS = 8
DAILY_PVP_POINTS = 30
DAILY_AI_POINTS = 15
X_STATUS_URL_RE = re.compile(r"^https?://(?:x\.com|twitter\.com)/([A-Za-z0-9_]{1,30})/status/(\d+)(?:[/?#].*)?$", re.IGNORECASE)
YOUTUBE_URL_RE = re.compile(
    r"^https?://(?:(?:www\.|m\.)?youtube\.com/(?:watch\?(?:[^#]*&)?v=|shorts/|live/|embed/)|youtu\.be/)([A-Za-z0-9_-]{11})(?:[/?#&].*)?$",
    re.IGNORECASE,
)
GM_SECRET_KEY = os.environ.get("GM_SECRET_KEY", "").strip()
GM_ALLOWED_IDS = {
    x.strip() for x in os.environ.get("GM_ALLOWED_IDS", "").split(",") if x.strip()
}
SERVER_START_TIME = time.time()

VAPID_PUBLIC_KEY = os.environ.get("VAPID_PUBLIC_KEY", "").strip()
VAPID_PRIVATE_KEY = os.environ.get("VAPID_PRIVATE_KEY", "").strip()
VAPID_CLAIMS_SUB = os.environ.get("VAPID_CLAIMS_SUB", "mailto:admin@example.com").strip()
VAPID_KEYS_FILE = BASE_DIR / "vapid_keys.json"
WEBPUSH_ENABLED = False

try:
    from pywebpush import webpush, WebPushException
    WEBPUSH_ENABLED = True
except ImportError:
    webpush = None
    WebPushException = Exception
    print("警告: pywebpush が見つからないため、サイトを閉じた状態のWeb Push通知は無効です。")


def _ensure_vapid_keys():
    global VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY
    if VAPID_PUBLIC_KEY and VAPID_PRIVATE_KEY:
        return
    if VAPID_KEYS_FILE.exists():
        try:
            kd = json.loads(VAPID_KEYS_FILE.read_text(encoding="utf-8"))
            VAPID_PUBLIC_KEY = kd.get("publicKey", "").strip()
            VAPID_PRIVATE_KEY = kd.get("privateKey", "").strip()
            if VAPID_PUBLIC_KEY and VAPID_PRIVATE_KEY:
                return
        except Exception:
            pass
    if not WEBPUSH_ENABLED:
        return
    try:
        import base64
        from py_vapid import Vapid
        from cryptography.hazmat.primitives import serialization

        v = Vapid()
        v.generate_keys()
        pub_raw = v.public_key.public_bytes(
            serialization.Encoding.X962,
            serialization.PublicFormat.UncompressedPoint,
        )
        priv_raw = v.private_key.private_numbers().private_value.to_bytes(32, "big")
        VAPID_PUBLIC_KEY = base64.urlsafe_b64encode(pub_raw).rstrip(b"=").decode("ascii")
        VAPID_PRIVATE_KEY = base64.urlsafe_b64encode(priv_raw).rstrip(b"=").decode("ascii")
        VAPID_KEYS_FILE.write_text(
            json.dumps({"publicKey": VAPID_PUBLIC_KEY, "privateKey": VAPID_PRIVATE_KEY}, indent=2),
            encoding="utf-8",
        )
        print("VAPID鍵を自動生成し vapid_keys.json に保存しました。")
    except Exception as e:
        print(f"VAPID鍵の自動生成に失敗しました: {e}")


_ensure_vapid_keys()

maintenance_mode: bool = False
double_points_mode: bool = False
global_turn_time_limit: int = 0
point_multiplier: float = 1.0
point_event_expires_at: str = ""
TOURNAMENT_ENTRY_COST = 3000
TOURNAMENT_DEADLINE_ISO = "2027-09-15T23:59"


def _is_event_active(expires_at_str: str) -> bool:
    s = (expires_at_str or "").strip()
    if not s:
        return True
    s_norm = s.replace("T", " ")[:16]
    jst = datetime.timezone(datetime.timedelta(hours=9))
    try:
        dt = datetime.datetime.strptime(s_norm, "%Y-%m-%d %H:%M").replace(tzinfo=jst)
        return datetime.datetime.now(jst) <= dt
    except Exception:
        return True


def get_effective_point_multiplier() -> float:
    if float(point_multiplier or 1.0) > 1.0 and not _is_event_active(point_event_expires_at):
        return 1.0
    return float(point_multiplier or 1.0)
point_event_label: str = ""
ads_paused: bool = False
ads_auto_paused: bool = False
whisper_audit_logs: List[dict] = []
last_friend_login_notify_ts: Dict[str, float] = {}

print("Excelファイルを省メモリモードで読み込んでいます...")

character_map: Dict[str, Dict[str, List[str]]] = {}
actor_animes_map: Dict[str, List[str]] = {}
all_actors: List[str] = []
all_animes_set: Set[str] = set()

wb_char = openpyxl.load_workbook(CHARACTER_FILE, read_only=True, data_only=True)
ws_char = wb_char.active
char_rows = ws_char.iter_rows(values_only=True)

header_row = next(char_rows, None)
anime_titles_for_char = [
    str(c).strip() if c is not None else "" for c in (header_row[1:] if header_row else [])
]
for t in anime_titles_for_char:
    if t and t not in ("nan", "NaN", "None"):
        all_animes_set.add(t)

next(char_rows, None)

for row in char_rows:
    if not row or row[0] is None:
        continue
    actor = sys.intern(str(row[0]).strip())
    if not actor or actor in ("nan", "NaN", "None"):
        continue
    all_actors.append(actor)
    actor_animes_map.setdefault(actor, [])

    for c_idx, cell in enumerate(row[1:]):
        if cell is None or c_idx >= len(anime_titles_for_char):
            continue
        anime_title = sys.intern(anime_titles_for_char[c_idx])
        if not anime_title:
            continue
        cell_str = str(cell).strip()
        if not cell_str or cell_str in ("nan", "NaN"):
            continue
        roles = [r.strip() for r in cell_str.split("`") if r.strip()]
        if roles:
            character_map.setdefault(anime_title, {}).setdefault(actor, []).extend(roles)
            actor_animes_map[actor].append(anime_title)

wb_char.close()
del wb_char, ws_char, char_rows, header_row, anime_titles_for_char

common_animes_db: Dict[tuple, List[str]] = {}
unique_occurrences_set: Set[tuple] = set()
coactor_count_map: Dict[tuple, int] = {}
anime_max_coactor_map: Dict[str, int] = {}
_temp_coactors: Dict[tuple, Set[str]] = {}

wb_co = openpyxl.load_workbook(COAPPEAR_FILE, read_only=True, data_only=True)
ws_co = wb_co.active
co_rows = ws_co.iter_rows(values_only=True)

co_header = next(co_rows, None)
col_list = [str(c).strip() if c is not None else "" for c in (co_header[1:] if co_header else [])]

for row in co_rows:
    if not row or row[0] is None:
        continue
    a1 = sys.intern(str(row[0]).strip())
    if not a1:
        continue
    for j, cell in enumerate(row[1:]):
        if cell is None or j >= len(col_list):
            continue
        a2 = sys.intern(col_list[j])
        if not a2 or a1 == a2:
            continue
        cell_str = str(cell).strip()
        if cell_str in ("-", "", "nan", "NaN"):
            continue
        animes = [sys.intern(x.strip()) for x in cell_str.split("`") if x.strip()]
        if not animes:
            continue

        for a in animes:
            all_animes_set.add(a)

        s_key = (a1, a2) if a1 < a2 else (a2, a1)
        if s_key not in common_animes_db:
            common_animes_db[s_key] = sorted(list(set(animes)))
        else:
            common_animes_db[s_key] = sorted(list(set(common_animes_db[s_key] + animes)))

        for anime in animes:
            unique_occurrences_set.add((s_key[0], s_key[1], anime))

wb_co.close()
del wb_co, ws_co, co_rows, co_header, col_list

all_animes: List[str] = sorted(list(all_animes_set))
del all_animes_set

unique_occurrences_full = list(unique_occurrences_set)
del unique_occurrences_set

for a1, a2, anime in unique_occurrences_full:
    _temp_coactors.setdefault((anime, a1), set()).add(a2)
    _temp_coactors.setdefault((anime, a2), set()).add(a1)

for (anime, actor), coactors in _temp_coactors.items():
    cnt = len(coactors)
    coactor_count_map[(anime, actor)] = cnt
    if cnt > anime_max_coactor_map.get(anime, 0):
        anime_max_coactor_map[anime] = cnt

del _temp_coactors

for anime in anime_max_coactor_map:
    if anime_max_coactor_map[anime] <= 0:
        anime_max_coactor_map[anime] = 1

actor_coappear_base: Dict[str, List[tuple]] = {}
actor_total_coactors: Dict[str, Set[str]] = {}
for a1, a2, anime in unique_occurrences_full:
    c1 = coactor_count_map.get((anime, a1), 0)
    c2 = coactor_count_map.get((anime, a2), 0)
    mc = anime_max_coactor_map.get(anime, 1)
    b1 = 0.5 + 0.5 * ((c1 / mc) ** 2)
    b2 = 0.5 + 0.5 * ((c2 / mc) ** 2)
    p_base = (b1 + b2) / 2.0
    actor_coappear_base.setdefault(a1, []).append((a2, anime, p_base))
    actor_total_coactors.setdefault(a1, set()).add(a2)
    actor_total_coactors.setdefault(a2, set()).add(a1)

actor_coactors_list_map: Dict[str, List[str]] = {
    a: list(co_set) for a, co_set in actor_total_coactors.items()
}
META_JSON_BYTES: bytes = json.dumps(
    {
        "totalActors": len(all_actors),
        "actors": all_actors,
        "actorAnimes": actor_animes_map,
        "allAnimes": all_animes,
        "actorCoactors": actor_coactors_list_map,
    },
    ensure_ascii=False,
    separators=(",", ":"),
).encode("utf-8")
del actor_coactors_list_map

del unique_occurrences_full
del coactor_count_map
del anime_max_coactor_map
gc.collect()

print(f"読み込み完了！ (全声優数: {len(all_actors)}名 / 全アニメ数: {len(all_animes)}作)")


def check_gm_credentials(client_id: str, secret_key: str) -> bool:
    if not GM_SECRET_KEY or secret_key != GM_SECRET_KEY:
        return False
    if GM_ALLOWED_IDS and client_id not in GM_ALLOWED_IDS:
        return False
    return True


def get_first_character(anime: str, actor: str) -> str:
    roles = character_map.get(anime, {}).get(actor, [])
    return roles[0] if roles else ""


def get_db_common_animes(v1: str, v2: str) -> List[str]:
    if v1 == v2:
        return []
    s_key = (v1, v2) if v1 < v2 else (v2, v1)
    return common_animes_db.get(s_key, [])


async def online_presence_sweeper_loop():
    while True:
        await asyncio.sleep(10)
        try:
            now_ts = time.time()
            stale_cids = []
            for cid, u in list(connected_users.items()):
                ws = u.get("ws")
                if ws is None:
                    continue
                last_ts = float(u.get("last_ping_ts", now_ts))
                if now_ts - last_ts > 22.0:
                    stale_cids.append((cid, ws))
            if stale_cids:
                for cid, ws in stale_cids:
                    u = connected_users.get(cid)
                    if not u or u.get("ws") is not ws:
                        continue
                    try:
                        await ws.close()
                    except Exception:
                        pass
                    rid = u.get("room_id")
                    if rid and rid in rooms:
                        u["ws"] = None
                    else:
                        connected_users.pop(cid, None)
                await broadcast_online_users()
        except Exception:
            pass


async def background_maintenance_loop():
    external_url = os.environ.get("RENDER_EXTERNAL_URL", "").rstrip("/")
    health_url = f"{external_url}/health" if external_url else ""
    while True:
        await asyncio.sleep(600)
        try:
            await db.prune_old_chats()
            await ensure_daily_pickup_actors(db.today_jst_date())
        except Exception:
            pass

        try:
            cur_ads = await db.get_anime_ads()
            await sync_anime_ads_pause_state(cur_ads)
        except Exception:
            pass

        if health_url:
            try:
                await asyncio.to_thread(urllib.request.urlopen, health_url, timeout=10)
            except Exception:
                pass


@app.on_event("startup")
async def on_startup():
    await db.init_db()
    await ensure_daily_pickup_actors(db.today_jst_date())
    if WEBPUSH_ENABLED and not (os.environ.get("VAPID_PUBLIC_KEY", "").strip() and os.environ.get("VAPID_PRIVATE_KEY", "").strip()):
        try:
            stored_vk = await db.get_system_kv("vapid_keys")
            if stored_vk:
                kd = json.loads(stored_vk)
                if kd.get("publicKey") and kd.get("privateKey"):
                    globals()["VAPID_PUBLIC_KEY"] = kd["publicKey"].strip()
                    globals()["VAPID_PRIVATE_KEY"] = kd["privateKey"].strip()
            elif VAPID_PUBLIC_KEY and VAPID_PRIVATE_KEY:
                await db.set_system_kv(
                    "vapid_keys",
                    json.dumps({"publicKey": VAPID_PUBLIC_KEY, "privateKey": VAPID_PRIVATE_KEY}),
                )
        except Exception as e:
            print(f"VAPID鍵のDB同期エラー: {e}")
    try:
        cfg = await db.get_system_config()
        globals()["point_multiplier"] = float(cfg.get("point_multiplier", 1.0) or 1.0)
        globals()["point_event_label"] = str(cfg.get("point_event_label", "") or "")
        globals()["point_event_expires_at"] = str(cfg.get("point_event_expires_at", "") or "")
        globals()["ads_paused"] = bool(cfg.get("ads_paused", False))
        globals()["maintenance_mode"] = bool(cfg.get("maintenance_mode", False))
        globals()["double_points_mode"] = bool(cfg.get("double_points_mode", False))
        globals()["global_turn_time_limit"] = max(0, min(120, int(cfg.get("turn_time_limit", 0) or 0)))
        init_ads = await db.get_anime_ads()
        globals()["ads_auto_paused"] = (len(init_ads) >= MAX_ACTIVE_ANIME_ADS)
    except Exception as e:
        print(f"system_config読み込みエラー: {e}")
    asyncio.create_task(background_maintenance_loop())
    asyncio.create_task(online_presence_sweeper_loop())


@app.on_event("shutdown")
async def on_shutdown():
    await db.close_db()


@app.get("/health")
@app.head("/health")
async def health_check():
    return PlainTextResponse("OK")


connected_users: Dict[str, dict] = {}
disconnect_timers: Dict[str, asyncio.Task] = {}
_daily_pickup_cache: Dict[str, List[str]] = {}


def cancel_disconnect_timer(client_id: str):
    task = disconnect_timers.pop(client_id, None)
    if task and not task.done():
        task.cancel()


def now_jst_str() -> str:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    return datetime.datetime.now(jst).strftime("%H:%M")


def now_jst_full_str() -> str:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    return datetime.datetime.now(jst).strftime("%Y-%m-%d %H:%M:%S")


def record_whisper_audit(
    channel_name: str,
    sender_id: str,
    sender_name: str,
    to_id: str,
    to_name: str,
    text: str,
    image_count: int = 0,
):
    whisper_audit_logs.append({
        "auditId": f"aud_{''.join(random.choices(string.ascii_lowercase + string.digits, k=7))}",
        "channel": channel_name,
        "senderId": sender_id,
        "senderName": sender_name,
        "toId": to_id,
        "toName": to_name,
        "text": text,
        "imageCount": image_count,
        "time": now_jst_full_str(),
    })
    if len(whisper_audit_logs) > 150:
        whisper_audit_logs.pop(0)


async def add_global_chat(
    client_id: str,
    name: str,
    avatar: str,
    text: str,
    images: Optional[List[str]] = None,
    is_system: bool = False,
    to_client_id: str = "",
    to_name: str = "",
):
    now_ts = time.time()
    t_str = now_jst_str()
    if to_client_id:
        msg_id = f"dchat_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"
        await db.add_direct_chat_msg(
            msg_id, client_id, name, avatar, to_client_id, to_name, text, images or [], t_str, now_ts, channel="ロビー"
        )
        record_whisper_audit(
            "ロビーチャット", client_id, name, to_client_id, to_name, text, len(images or [])
        )
    else:
        msg_id = f"gchat_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"
        await db.add_lobby_chat_msg(
            msg_id, client_id, name, avatar, text, images or [], is_system, t_str, now_ts
        )


def filter_chat_for_client(messages: List[dict], client_id: str) -> List[dict]:
    is_gm = bool(connected_users.get(client_id, {}).get("is_gm", False))
    public_msgs = []
    direct_by_pair: Dict[str, List[dict]] = {}
    for m in messages:
        if m.get("isDeleted") and not is_gm:
            continue
        to_cid = m.get("toClientId", "")
        if not to_cid:
            public_msgs.append(m)
        elif to_cid == client_id or m.get("clientId") == client_id or is_gm:
            a, b = sorted([str(m.get("clientId", "")), str(to_cid)])
            pk = f"{a}::{b}"
            direct_by_pair.setdefault(pk, []).append(m)
    kept_public = public_msgs[-80:]
    kept_direct = []
    for arr in direct_by_pair.values():
        kept_direct.extend(arr[-30:])
    merged = kept_public + kept_direct
    merged.sort(key=lambda x: (float(x.get("ts", 0) or 0), str(x.get("msgId", ""))))
    return merged


async def broadcast_global_chat():
    for cid, u in list(connected_users.items()):
        ws = u.get("ws")
        if ws:
            try:
                is_gm = bool(u.get("is_gm", False))
                visible = await db.get_chat_for_user(cid, is_gm=is_gm)
                await ws.send_text(
                    json.dumps(
                        {"type": "GLOBAL_CHAT_UPDATE", "chatMessages": visible},
                        ensure_ascii=False,
                    )
                )
            except Exception:
                pass


def _eligible_daily_pool() -> List[str]:
    if not all_actors:
        return []
    pool_10plus = [a for a in all_actors if len(actor_total_coactors.get(a, set())) >= 10]
    return pool_10plus if len(pool_10plus) >= 5 else list(all_actors)


async def ensure_daily_pickup_actors(jst_date_str: str) -> List[str]:
    if jst_date_str in _daily_pickup_cache and _daily_pickup_cache[jst_date_str]:
        return _daily_pickup_cache[jst_date_str]
    pool = _eligible_daily_pool()
    if len(pool) <= 5:
        _daily_pickup_cache[jst_date_str] = list(pool)
        return list(pool)

    st = await db.get_daily_pickup_state()
    if st.get("date") == jst_date_str and len(st.get("pickups", [])) == 5:
        _daily_pickup_cache[jst_date_str] = list(st["pickups"])
        return list(st["pickups"])

    pool_set = set(pool)
    rem = [a for a in (st.get("remaining") or []) if a in pool_set]
    rng = random.Random(f"va_daily_{jst_date_str}_{len(rem)}")
    picked: List[str] = []
    if len(rem) >= 5:
        picked = rng.sample(rem, 5)
        picked_set = set(picked)
        rem = [a for a in rem if a not in picked_set]
    else:
        picked = list(rem)
        picked_set = set(picked)
        fresh = [a for a in pool if a not in picked_set]
        need = 5 - len(picked)
        extra = rng.sample(fresh, min(need, len(fresh)))
        picked.extend(extra)
        picked_set.update(extra)
        rem = [a for a in pool if a not in picked_set]

    await db.save_daily_pickup_state({"date": jst_date_str, "pickups": picked, "remaining": rem})
    _daily_pickup_cache.clear()
    _daily_pickup_cache[jst_date_str] = picked
    return picked


def get_daily_pickup_actors(jst_date_str: str) -> List[str]:
    if jst_date_str in _daily_pickup_cache and _daily_pickup_cache[jst_date_str]:
        return _daily_pickup_cache[jst_date_str]
    pool = _eligible_daily_pool()
    if len(pool) <= 5:
        return list(pool)
    rng = random.Random(f"va_daily_{jst_date_str}")
    return rng.sample(pool, 5)


def build_daily_mission_payload(user_rec: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    today_s = db.today_jst_date()
    pickups = get_daily_pickup_actors(today_s)
    st = (user_rec or {}).get("stats", {}) or {}
    dm = st.get("daily_mission", {}) or {}
    same_day = (dm.get("date") == today_s)
    mult = get_effective_point_multiplier()
    pvp_reward = max(1, int(round(DAILY_PVP_POINTS * mult)))
    ai_reward = max(1, int(round(DAILY_AI_POINTS * mult)))
    return {
        "date": today_s,
        "pickupActors": pickups,
        "aiCleared": bool(dm.get("ai_cleared", False)) if same_day else False,
        "pvpCleared": bool(dm.get("pvp_cleared", False)) if same_day else False,
        "pointsEarned": int(dm.get("points_earned", 0) or 0) if same_day else 0,
        "clearedActors": list(dm.get("cleared_actors", []) or []) if same_day else [],
        "pvpReward": pvp_reward,
        "aiReward": ai_reward,
        "pointMultiplier": mult,
        "pointEventLabel": point_event_label,
    }


async def sync_anime_ads_pause_state(ads: List[Dict[str, Any]]):
    global ads_auto_paused
    next_auto = len(ads) >= MAX_ACTIVE_ANIME_ADS
    if next_auto != ads_auto_paused:
        ads_auto_paused = next_auto
        await broadcast_system_status()


async def broadcast_anime_ads():
    ads = await db.get_anime_ads()
    await sync_anime_ads_pause_state(ads)
    payload = json.dumps({"type": "ANIME_ADS_UPDATE", "ads": ads}, ensure_ascii=False)
    tasks = [_safe_ws_send(u.get("ws"), payload) for u in list(connected_users.values()) if u.get("ws")]
    if tasks:
        await asyncio.gather(*tasks, return_exceptions=True)


async def broadcast_system_status():
    payload = json.dumps(
        {
            "type": "SYSTEM_STATUS_UPDATE",
            "maintenanceMode": maintenance_mode,
            "doublePointsMode": double_points_mode,
            "turnTimeLimit": global_turn_time_limit,
            "pointMultiplier": get_effective_point_multiplier(),
            "pointEventLabel": point_event_label if get_effective_point_multiplier() > 1.0 else "",
            "pointEventExpiresAt": point_event_expires_at,
            "rawPointMultiplier": point_multiplier,
            "adsPaused": bool(ads_paused or ads_auto_paused),
            "adsManualPaused": bool(ads_paused),
            "adsAutoPaused": bool(ads_auto_paused),
        },
        ensure_ascii=False,
    )
    for u in list(connected_users.values()):
        ws = u.get("ws")
        if ws:
            try:
                await ws.send_text(payload)
            except Exception:
                pass


def get_user_status(u: dict) -> str:
    rid = u.get("room_id")
    if not rid or rid not in rooms:
        return "ホーム画面"
    room = rooms[rid]
    if room.phase == "LOBBY":
        return f"「{room.room_name}」（待機中）"
    elif room.phase == "PLAYING":
        is_spectating = not any(p["id"] == u["id"] and not p.get("leftRoom") for p in room.players)
        if is_spectating:
            return f"「{room.room_name}」（観戦・次戦待機）"
        return f"「{room.room_name}」（対戦中）"
    else:
        return f"「{room.room_name}」（結果画面）"


async def check_can_user_access_room(
    client_id: str, room: "GameRoom", is_gm: bool = False, user_friends: Optional[Set[str]] = None
) -> tuple[bool, str]:
    if is_gm or client_id == room.host_id:
        return True, ""

    if room.is_tournament and room.allowed_tourney_ids:
        if client_id not in room.allowed_tourney_ids:
            return False, "この公式大会ルームは選抜された参加者のみ入室できます。"

    if user_friends is None:
        u_rec = await db.get_or_create_user(client_id)
        user_friends = set(u_rec.get("friends", []))

    if room.friends_only:
        host_rec = await db.get_or_create_user(room.host_id)
        host_friends = set(host_rec.get("friends", []))
        room.host_friends_cache = host_friends
        if room.host_id not in user_friends or client_id not in host_friends:
            return False, "このルームはホストのフレンド限定です。"

    for ai in room.ai_configs:
        gid = str(ai.get("ghostTargetId") or "").strip()
        if not gid or gid == client_id or gid == room.host_id:
            continue
        if room.event_info and room.event_info.get("target_client_id") == gid:
            continue
        if gid not in user_friends:
            return False, "フレンド限定の再現AIが含まれているため入室できません。"

    return True, ""


def get_room_list_data(viewer_id: str = "", is_gm: bool = False, viewer_friends: Optional[Set[str]] = None) -> List[dict]:
    res = []
    for rid, room in rooms.items():
        if viewer_id and not is_gm and viewer_id != room.host_id:
            if room.is_tournament and room.allowed_tourney_ids and viewer_id not in room.allowed_tourney_ids:
                continue
            f_set = viewer_friends if viewer_friends is not None else set()
            if room.friends_only:
                host_live_friends = set(connected_users[room.host_id].get("friends", [])) if room.host_id in connected_users else room.host_friends_cache
                if room.host_id not in f_set or (viewer_id not in room.host_friends_cache and viewer_id not in host_live_friends):
                    continue
            blocked_by_ghost = False
            for ai in room.ai_configs:
                gid = str(ai.get("ghostTargetId") or "").strip()
                if not gid or gid == viewer_id or gid == room.host_id:
                    continue
                if room.event_info and room.event_info.get("target_client_id") == gid:
                    continue
                if gid not in f_set:
                    blocked_by_ghost = True
                    break
            if blocked_by_ghost:
                continue

        host_name = next((h["name"] for h in room.lobby_humans if h["id"] == room.host_id), "ホスト")
        selected_count = len(room.settings.get("selectedActors") or [])
        custom_count = len(room.custom_actors)
        ghost_target_ids = [
            str(ai.get("ghostTargetId")).strip()
            for ai in room.ai_configs
            if str(ai.get("ghostTargetId") or "").strip()
        ]
        res.append({
            "roomId": rid,
            "roomName": room.room_name,
            "hostId": room.host_id,
            "hostName": host_name,
            "phase": room.phase,
            "humanCount": len(room.lobby_humans),
            "aiCount": len(room.ai_configs),
            "endlessMode": bool(room.settings.get("endlessMode", False)),
            "declareMode": bool(room.settings.get("declareMode", False)),
            "friendsOnly": bool(room.friends_only),
            "ghostTargetIds": ghost_target_ids,
            "isTournament": bool(room.is_tournament),
            "allowedTourneyIds": list(room.allowed_tourney_ids),
            "actorCount": selected_count,
            "customActorCount": custom_count,
            "matchCount": room.match_count,
            "eventTitle": room.event_info.get("title", "") if room.event_info else "",
        })
    return res


async def _safe_ws_send(ws, text: str):
    try:
        await asyncio.wait_for(ws.send_text(text), timeout=3.0)
    except Exception:
        pass


async def broadcast_room_list():
    tasks = []
    for cid, u in list(connected_users.items()):
        ws = u.get("ws")
        if ws:
            is_gm = bool(u.get("is_gm", False))
            f_set = set(u.get("friends", []))
            visible_rooms = get_room_list_data(viewer_id=cid, is_gm=is_gm, viewer_friends=f_set)
            payload = json.dumps({"type": "ROOM_LIST", "rooms": visible_rooms}, ensure_ascii=False)
            tasks.append(_safe_ws_send(ws, payload))
    if tasks:
        await asyncio.gather(*tasks, return_exceptions=True)


async def _send_online_payload(cid: str, ws: WebSocket, payload: str) -> Optional[str]:
    try:
        await ws.send_text(payload)
        return None
    except Exception:
        return cid


async def broadcast_online_users(_retry: bool = False):
    active_items = [
        (u["id"], u["ws"])
        for u in list(connected_users.values())
        if u.get("ws") is not None
    ]
    user_list = [
        {
            "id": u["id"],
            "name": u["name"],
            "avatar": u.get("avatar", ""),
            "equippedTitle": u.get("equipped_title", ""),
            "equippedColor": u.get("equipped_color", "gold"),
            "bio": u.get("bio", ""),
            "status": get_user_status(u),
        }
        for u in list(connected_users.values())
        if u.get("ws") is not None
    ]
    payload = json.dumps({"type": "ONLINE_USERS", "users": user_list}, ensure_ascii=False)
    if not active_items:
        return
    results = await asyncio.gather(
        *[_send_online_payload(cid, ws, payload) for cid, ws in active_items],
        return_exceptions=True,
    )
    removed_any = False
    for (cid, ws), res in zip(active_items, results):
        if res == cid or isinstance(res, Exception):
            u = connected_users.get(cid)
            if u and u.get("ws") is ws:
                rid = u.get("room_id")
                if rid and rid in rooms:
                    u["ws"] = None
                else:
                    connected_users.pop(cid, None)
                removed_any = True
    if removed_any and not _retry:
        await broadcast_online_users(_retry=True)


async def broadcast_ghost_events():
    events = await db.get_active_ghost_events()
    payload = json.dumps({"type": "GHOST_EVENTS_UPDATE", "events": events}, ensure_ascii=False)
    for u in list(connected_users.values()):
        ws = u.get("ws")
        if ws:
            try:
                await ws.send_text(payload)
            except Exception:
                pass


async def broadcast_featured_decks():
    decks = await db.get_featured_decks()
    payload = json.dumps({"type": "FEATURED_DECKS_UPDATE", "decks": decks}, ensure_ascii=False)
    for u in list(connected_users.values()):
        ws = u.get("ws")
        if ws:
            try:
                await ws.send_text(payload)
            except Exception:
                pass


def _send_single_web_push(sub: dict, push_payload_str: str) -> Optional[str]:
    try:
        webpush(
            subscription_info=sub,
            data=push_payload_str,
            vapid_private_key=VAPID_PRIVATE_KEY,
            vapid_claims={"sub": VAPID_CLAIMS_SUB},
            ttl=86400,
        )
        return None
    except WebPushException as ex:
        resp = getattr(ex, "response", None)
        status = getattr(resp, "status_code", None)
        print(f"[WebPush] 送信失敗 status={status}: {ex}")
        if status in (400, 401, 403, 404, 410):
            return "EXPIRED"
        return f"ERR:{ex}"
    except Exception as ex:
        print(f"[WebPush] 例外: {ex}")
        return f"ERR:{ex}"


async def send_web_push_to_users(
    target_ids: List[str],
    title: str,
    body: str,
    tag: str = "va-notify",
    url: str = "/",
    force_show: bool = False,
) -> dict:
    if not WEBPUSH_ENABLED:
        return {"enabled": False, "hasKeys": False, "subCount": 0, "sent": 0, "errors": ["pywebpush がサーバーに未インストールです"]}
    if not VAPID_PUBLIC_KEY or not VAPID_PRIVATE_KEY:
        return {"enabled": True, "hasKeys": False, "subCount": 0, "sent": 0, "errors": ["VAPID鍵が設定されていません"]}
    subs = await db.get_push_subscriptions_for_users(target_ids)
    if not subs:
        return {"enabled": True, "hasKeys": True, "subCount": 0, "sent": 0, "errors": ["この端末のPush購読がDBに登録されていません"]}
    push_payload_str = json.dumps(
        {"title": title, "body": body, "tag": tag, "url": url, "forceShow": force_show},
        ensure_ascii=False,
    )
    sent_cnt = 0
    errors = []
    for item in subs:
        sub = item.get("subscription")
        endpoint = item.get("endpoint", "")
        if not sub or not endpoint:
            continue
        res = await asyncio.to_thread(_send_single_web_push, sub, push_payload_str)
        if res is None:
            sent_cnt += 1
        elif res == "EXPIRED":
            await db.delete_push_subscription_by_endpoint(endpoint)
            errors.append("EXPIRED(再登録が必要です)")
        else:
            errors.append(res)
    return {"enabled": True, "hasKeys": True, "subCount": len(subs), "sent": sent_cnt, "errors": errors}


async def notify_friends_user_login(login_client_id: str, name: str, avatar: str, friend_ids: List[str]):
    """ログイン時にフレンド＆GM権限持ちへ即座にプッシュ通知（個別タグで上書き・貯め込み防止）を送る"""
    now_str = db.now_jst_full()
    ts_tag = int(time.time())
    payload = json.dumps(
        {
            "type": "FRIEND_LOGIN_NOTIFY",
            "clientId": login_client_id,
            "name": name,
            "avatar": avatar,
            "time": now_str,
        },
        ensure_ascii=False,
    )
    target_fids = [fid for fid in dict.fromkeys(friend_ids or []) if fid and fid != login_client_id]
    for fid in target_fids:
        u = connected_users.get(fid)
        ws = u.get("ws") if u else None
        if ws:
            try:
                await ws.send_text(payload)
            except Exception:
                pass
    async def _push_with_log(ids, title, body, tag):
        try:
            r = await send_web_push_to_users(ids, title=title, body=body, tag=tag, url="/", force_show=True)
            print(f"[LoginPush] title={title} targets={ids} result={r}", flush=True)
        except Exception as ex:
            print(f"[LoginPush] ERROR title={title} targets={ids}: {ex}", flush=True)

    if target_fids:
        asyncio.create_task(_push_with_log(
            target_fids,
            "フレンドログイン",
            f"{name} さんがログインしました",
            f"friend-login-{login_client_id}-{ts_tag}",
        ))

    # Notify ALL GM accounts on ANY player login
    gm_ids_set = set(GM_ALLOWED_IDS or [])
    try:
        gm_ids_set.update(await db.get_registered_gm_ids())
    except Exception:
        pass
    for cid, u in list(connected_users.items()):
        if u.get("is_gm"):
            gm_ids_set.add(cid)
    target_gms = [gid for gid in gm_ids_set if gid and gid != login_client_id and gid not in target_fids]
    print(
        f"[LoginPush] login={login_client_id} target_fids={target_fids} "
        f"gm_ids_set={sorted(gm_ids_set)} target_gms={target_gms}",
        flush=True,
    )
    if target_gms:
        gm_payload = json.dumps(
            {
                "type": "FRIEND_LOGIN_NOTIFY",
                "clientId": login_client_id,
                "name": name,
                "avatar": avatar,
                "time": now_str,
                "isGmAlert": True,
            },
            ensure_ascii=False,
        )
        for gid in target_gms:
            u = connected_users.get(gid)
            ws = u.get("ws") if u else None
            if ws:
                try:
                    await ws.send_text(gm_payload)
                except Exception:
                    pass
        asyncio.create_task(_push_with_log(
            target_gms,
            "プレイヤーログイン",
            f"{name} さんがログインしました（{now_str}）",
            f"gm-login-{login_client_id}-{ts_tag}",
        ))


async def build_friends_detail_list(user_rec: Dict[str, Any]) -> Dict[str, Any]:
    f_ids = user_rec.get("friends", [])
    in_ids = user_rec.get("friend_requests_in", [])
    out_ids = user_rec.get("friend_requests_out", [])

    async def _enrich(cid_list: List[str]) -> List[dict]:
        out = []
        for fid in cid_list:
            online_u = connected_users.get(fid)
            f_rec = await db.get_or_create_user(fid)
            is_online = bool(online_u and online_u.get("ws") is not None)
            last_login = f_rec.get("last_login_at") or f_rec.get("first_login_at") or ""
            avatar_val = (online_u.get("avatar") if online_u and online_u.get("avatar") else None) or f_rec.get("avatar", "")
            out.append({
                "clientId": fid,
                "name": (online_u.get("name") if online_u else None) or f_rec.get("name", ""),
                "avatar": avatar_val,
                "equippedTitle": f_rec.get("equipped_title", ""),
                "equippedColor": f_rec.get("equipped_color", "gold"),
                "isOnline": is_online,
                "status": get_user_status(online_u) if is_online else "オフライン",
                "lastLoginAt": last_login,
            })
        out.sort(key=lambda x: (not x["isOnline"], x["lastLoginAt"]), reverse=False)
        return out

    return {
        "friends": await _enrich(f_ids),
        "incoming": await _enrich(in_ids),
        "outgoing": await _enrich(out_ids),
    }


def build_public_profile_payload(user_rec: Dict[str, Any], viewer_id: str = "", viewer_is_gm: bool = False) -> dict:
    cid = user_rec["client_id"]
    is_self = (cid == viewer_id)
    can_view_private = is_self or viewer_is_gm
    online_u = connected_users.get(cid, {})
    st = user_rec.get("stats", {})
    priv = user_rec.get("privacy", {"show_stats": True, "show_animes": True, "show_actors": True})

    matches = st.get("matches", 0)
    wins = st.get("wins", 0)
    rank_sum = st.get("rank_sum", 0)
    win_rate = round((wins / matches) * 100.0, 1) if matches > 0 else 0.0
    avg_rank = round(rank_sum / matches, 2) if matches > 0 else 0.0

    anime_counts: Dict[str, int] = st.get("anime_counts", {})
    top_animes = sorted(anime_counts.items(), key=lambda x: x[1], reverse=True)[:5]

    actor_counts: Dict[str, int] = st.get("actor_counts", {})
    top_actors = sorted(actor_counts.items(), key=lambda x: x[1], reverse=True)[:5]

    ghost_info = db.compute_ghost_level_info(st)

    raw_show_stats = bool(priv.get("show_stats", True))
    raw_show_animes = bool(priv.get("show_animes", True))
    raw_show_actors = bool(priv.get("show_actors", True))

    show_stats = can_view_private or raw_show_stats
    show_animes = can_view_private or raw_show_animes
    show_actors = can_view_private or raw_show_actors

    resolved_avatar = (online_u.get("avatar") if online_u else "") or user_rec.get("avatar", "")

    return {
        "clientId": cid,
        "name": (online_u.get("name") if online_u else "") or user_rec.get("name", ""),
        "avatar": resolved_avatar,
        "headerImage": str(st.get("header_image", "") or ""),
        "bio": user_rec.get("bio", ""),
        "equippedTitle": user_rec.get("equipped_title", ""),
        "equippedColor": user_rec.get("equipped_color", "gold"),
        "equippedTitles": user_rec.get("equipped_titles", []),
        "titles": user_rec.get("titles", []) if can_view_private else [],
        "allAnimeCounts": dict(anime_counts) if viewer_is_gm else None,
        "titleCatalog": db.build_title_progress_catalog(user_rec) if is_self else None,
        "privacy": priv,
        "notifyEnabled": bool(priv.get("notify_enabled", False)) if is_self else False,
        "favoriteDecks": user_rec.get("favorite_decks", []) if is_self else [],
        "maxFavoriteDecks": db.get_max_favorite_decks(user_rec) if is_self else db.MAX_FAVORITE_DECKS,
        "extraDeckSlots": int(st.get("extra_deck_slots", 0) or 0) if is_self else 0,
        "points": int(st.get("points", 0) or 0) if can_view_private else 0,
        "tournamentEntry": bool(st.get("tournament_entry", False)) if is_self else False,
        "unlockedReactions": list(st.get("unlocked_reactions", []) or []) if is_self else [],
        "dailyMission": build_daily_mission_payload(user_rec) if is_self else None,
        "transferCode": user_rec.get("transfer_code", "") if is_self else "",
        "loginCount": user_rec.get("login_count", 0),
        "loginDays": user_rec.get("login_days", 0),
        "firstLoginAt": user_rec.get("first_login_at", "-"),
        "lastLoginAt": user_rec.get("last_login_at", "-"),
        "isMuted": bool(user_rec.get("is_muted", False)),
        "isBanned": bool(user_rec.get("is_banned", False)),
        "ghostLevel": ghost_info,
        "stats": {
            "visible": show_stats,
            "rawVisible": raw_show_stats,
            "animesVisible": show_animes,
            "actorsVisible": show_actors,
            "matches": matches if show_stats else None,
            "wins": wins if show_stats else None,
            "winRate": win_rate if show_stats else None,
            "avgRank": avg_rank if show_stats else None,
            "spectateCount": st.get("spectate_count", 0) if show_stats else None,
            "totalTurns": st.get("total_turns", 0) if show_stats else None,
            "maxEndlessTurns": st.get("max_endless_turns", 0) if show_stats else None,
            "likesGiven": st.get("likes_given", 0) if show_stats else None,
            "likesReceived": st.get("likes_received", 0) if show_stats else None,
            "topAnimes": [{"name": k, "count": v} for k, v in top_animes] if show_animes else [],
            "topActors": [{"name": k, "count": v} for k, v in top_actors] if show_actors else [],
        },
    }


def get_server_metrics() -> dict:
    uptime_sec = int(time.time() - SERVER_START_TIME)
    hours = uptime_sec // 3600
    mins = (uptime_sec % 3600) // 60
    mem_mb = 0.0
    try:
        import resource
        rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        mem_mb = round(rss / 1024.0, 1) if sys.platform != "darwin" else round(rss / (1024.0 * 1024.0), 1)
    except Exception:
        pass

    return {
        "dbMode": "PostgreSQL (Neon)" if db.USE_POSTGRES else "ローカルJSON",
        "onlineCount": sum(1 for u in connected_users.values() if u.get("ws") is not None),
        "roomCount": len(rooms),
        "uptime": f"{hours}時間{mins}分",
        "memoryMb": mem_mb,
        "maintenanceMode": maintenance_mode,
        "doublePointsMode": double_points_mode,
        "turnTimeLimit": global_turn_time_limit,
        "pointMultiplier": get_effective_point_multiplier(),
        "pointEventLabel": point_event_label if get_effective_point_multiplier() > 1.0 else "",
        "pointEventExpiresAt": point_event_expires_at,
        "rawPointMultiplier": point_multiplier,
        "adsPaused": bool(ads_paused or ads_auto_paused),
        "adsManualPaused": bool(ads_paused),
        "adsAutoPaused": bool(ads_auto_paused),
    }


class GameRoom:
    def __init__(self, room_id: str, host_id: str, room_name: str, settings: dict, host_friends: Optional[Set[str]] = None):
        self.room_id = room_id
        self.host_id = host_id
        self.room_name = room_name
        self.settings = settings
        self.friends_only: bool = bool(settings.get("friendsOnly", False))
        self.host_friends_cache: Set[str] = set(host_friends or set())
        self.is_tournament: bool = bool(settings.get("isTournament", False))
        raw_allowed = settings.get("allowedTourneyIds") or []
        self.allowed_tourney_ids: Set[str] = {str(x).strip() for x in raw_allowed if str(x).strip()}
        if self.is_tournament and self.allowed_tourney_ids:
            self.allowed_tourney_ids.add(host_id)

        self.referee_ids: Set[str] = set()
        if self.is_tournament:
            self.referee_ids.add(host_id)

        self.phase = "LOBBY"
        self.connections: Dict[str, WebSocket] = {}
        self.lobby_humans: List[dict] = []
        self.ai_configs: List[dict] = (settings.get("aiList") or [])[:10]
        self.event_info: Optional[dict] = settings.get("eventInfo")
        self.match_count = 0
        self.game_started_once: bool = False
        self.chat_messages: List[dict] = []
        self.voice_peers: Dict[str, dict] = {}
        self.stealth_gm_connections: Dict[str, WebSocket] = {}
        self.stealth_voice_ids: Set[str] = set()
        self.bgm_state: dict = {
            "mode": "default",
            "youtubeId": "",
            "url": "",
            "title": "",
            "startedAt": 0.0,
            "ended": False,
        }
        self.ai_task_running: bool = False
        self.turn_timer_task: Optional[asyncio.Task] = None
        self.turn_deadline_ts: float = 0.0

        self.custom_actors: List[str] = []
        self._sync_custom_actors_from_settings(settings)

        self.players: List[dict] = []
        self.eliminated_order: List[str] = []
        self.voice_actors: List[str] = []
        self.voice_actors_set: Set[str] = set()
        self.deck: List[str] = []
        self.deck_initialized: bool = False
        self.deck_refill_count = 0
        self.max_refill = 10
        self.field: List[str] = []
        self.last_changed_field_idx: Optional[int] = None
        self.turn = 1
        self.current_pid = 0
        self.acted_in_round = False
        self.used_anime: Set[str] = set()
        self.logs: List[dict] = []
        self.match_like_counts: Dict[str, int] = {}
        self.ai_known_sets: Dict[int, Dict[tuple, List[str]]] = {}
        self.ai_co_counts: Dict[int, Dict[str, int]] = {}
        self.ai_ghost_profiles: Dict[int, dict] = {}
        self.turn_history: List[dict] = []
        self.match_telemetry: Dict[str, dict] = {}
        self.spectator_ids_in_match: Set[str] = set()
        self.ghost_substituted_ids: Set[str] = set()

    def _sync_custom_actors_from_settings(self, settings: dict):
        raw_custom = settings.get("customActors") or []
        seen_c: Set[str] = set()
        self.custom_actors = []
        for c in raw_custom:
            name_c = str(c).strip()[:60]
            if name_c and name_c not in seen_c:
                seen_c.add(name_c)
                self.custom_actors.append(name_c)

    def _build_ghost_ai_data_for_pid(self, pid: int, ghost_rec: dict):
        g_stats = ghost_rec.get("stats", {})
        anime_counts: Dict[str, int] = g_stats.get("anime_counts", {})
        actor_counts: Dict[str, int] = g_stats.get("actor_counts", {})
        opp = g_stats.get("keep_one_opportunities", 0)
        cnt = g_stats.get("keep_one_count", 0)
        keep_one_rate = (cnt / opp) if opp > 0 else 0.5
        g_info = db.compute_ghost_level_info(g_stats)
        g_lv = g_info["level"]

        self.ai_ghost_profiles[pid] = {
            "anime_counts": anime_counts,
            "actor_counts": actor_counts,
            "keep_one_rate": keep_one_rate,
            "level": g_lv,
        }

        allowed_animes: Set[str] = {a for a, c in anime_counts.items() if int(c) >= 5}
        known_map_set: Dict[tuple, Set[str]] = {}
        va_set = self.voice_actors_set
        rand = random.random

        if allowed_animes:
            for a1 in self.voice_actors:
                entries = actor_coappear_base.get(a1)
                if not entries:
                    continue
                for a2, anime, p_base in entries:
                    if a2 not in va_set or anime not in allowed_animes:
                        continue
                    used_cnt = int(anime_counts.get(anime, 0))
                    recall_prob = min(
                        100.0,
                        55.0 + (g_lv * 2.5) + (used_cnt * 4.0) + (p_base * 10.0),
                    )
                    if rand() * 100.0 < recall_prob:
                        known_map_set.setdefault((a1, a2), set()).add(anime)

        self.ai_known_sets[pid] = {k: sorted(list(v)) for k, v in known_map_set.items()}
        co_counter: Dict[str, int] = {va: 0 for va in self.voice_actors}
        for x1, x2 in known_map_set.keys():
            co_counter[x1] += 1
            co_counter[x2] += 1
        self.ai_co_counts[pid] = co_counter

    async def activate_ghost_substitute(self, client_id: str) -> bool:
        if self.phase != "PLAYING":
            return False
        target_pid = next(
            (i for i, p in enumerate(self.players) if p["id"] == client_id and not p.get("leftRoom") and not p["finished"]),
            -1,
        )
        if target_pid < 0:
            return False
        p = self.players[target_pid]
        if p.get("isGhostSub"):
            return True

        user_rec = await db.get_or_create_user(client_id)
        self._build_ghost_ai_data_for_pid(target_pid, user_rec)
        self.ghost_substituted_ids.add(client_id)

        orig_name = p.get("origName") or p["name"]
        p["origName"] = orig_name
        p["name"] = f"👻 {orig_name}(代打ちAI)"
        p["isAI"] = True
        p["isGhostSub"] = True
        p["ghostTargetId"] = client_id
        p["aiPct"] = 90.0

        self.add_log(f"👻 {orig_name} が1分間応答なしのため、ゴーストAIが代打ちを引き継ぎました（さらに3分間応答がない場合自動退室します）")
        self.add_chat("system", "システム", "", f"{orig_name} さんの代打ちとしてゴーストAIが参戦しました（あと3分で自動退室）", is_system=True)
        await self.broadcast()
        if self.current_pid == target_pid:
            asyncio.create_task(run_ai_turns_if_needed(self))
        return True

    def restore_human_from_ghost_substitute(self, client_id: str, new_name: str = ""):
        for pid, p in enumerate(self.players):
            if p["id"] == client_id and p.get("isGhostSub"):
                orig_name = new_name or p.get("origName") or p["name"]
                p["name"] = orig_name
                p["isAI"] = False
                p["isGhostSub"] = False
                p["ghostTargetId"] = ""
                self.ai_known_sets.pop(pid, None)
                self.ai_ghost_profiles.pop(pid, None)
                self.add_log(f"{orig_name} が復帰し、ゴーストAI代打ちから操作を引き継ぎました。")
                break

    def update_settings(self, new_settings: dict) -> bool:
        old_snap = {
            "endlessMode": bool(self.settings.get("endlessMode", False)),
            "declareMode": bool(self.settings.get("declareMode", False)),
            "friendsOnly": bool(self.friends_only),
            "startHandSize": int(self.settings.get("startHandSize", 5)),
            "extraCard": int(self.settings.get("extraCard", 3)),
            "selectedActors": list(self.settings.get("selectedActors") or []),
            "customActors": list(self.custom_actors),
            "aiList": [
                {"name": a.get("name"), "pct": float(a.get("pct", 80)), "ghostTargetId": a.get("ghostTargetId", "")}
                for a in self.ai_configs
            ],
        }

        merged = dict(self.settings)
        if "endlessMode" in new_settings:
            merged["endlessMode"] = bool(new_settings["endlessMode"])
        if "declareMode" in new_settings:
            merged["declareMode"] = bool(new_settings["declareMode"])
        if "friendsOnly" in new_settings:
            self.friends_only = bool(new_settings["friendsOnly"])
            merged["friendsOnly"] = self.friends_only
        if "startHandSize" in new_settings:
            max_sh = 5 if merged.get("endlessMode") else 20
            merged["startHandSize"] = max(1, min(int(new_settings.get("startHandSize", 5)), max_sh))
        if merged.get("endlessMode"):
            merged["startHandSize"] = max(1, min(int(merged.get("startHandSize", 5)), 5))
        if "extraCard" in new_settings:
            merged["extraCard"] = max(1, min(int(new_settings.get("extraCard", 3)), 15))
        if "selectedActors" in new_settings and isinstance(new_settings["selectedActors"], list):
            merged["selectedActors"] = new_settings["selectedActors"]
        if "customActors" in new_settings and isinstance(new_settings["customActors"], list):
            merged["customActors"] = new_settings["customActors"]
        if "aiList" in new_settings and isinstance(new_settings["aiList"], list):
            merged["aiList"] = new_settings["aiList"][:10]
            self.ai_configs = merged["aiList"]

        self.settings = merged
        self._sync_custom_actors_from_settings(merged)

        new_snap = {
            "endlessMode": bool(self.settings.get("endlessMode", False)),
            "declareMode": bool(self.settings.get("declareMode", False)),
            "friendsOnly": bool(self.friends_only),
            "startHandSize": int(self.settings.get("startHandSize", 5)),
            "extraCard": int(self.settings.get("extraCard", 3)),
            "selectedActors": list(self.settings.get("selectedActors") or []),
            "customActors": list(self.custom_actors),
            "aiList": [
                {"name": a.get("name"), "pct": float(a.get("pct", 80)), "ghostTargetId": a.get("ghostTargetId", "")}
                for a in self.ai_configs
            ],
        }
        return old_snap != new_snap

    def add_chat(
        self,
        client_id: str,
        name: str,
        avatar: str,
        text: str,
        images: Optional[List[str]] = None,
        is_system: bool = False,
        to_client_id: str = "",
        to_name: str = "",
    ):
        msg_id = f"rchat_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"
        self.chat_messages.append({
            "msgId": msg_id,
            "clientId": client_id,
            "name": name,
            "avatar": avatar,
            "text": text,
            "images": (images or [])[:2],
            "isSystem": is_system,
            "toClientId": to_client_id,
            "toName": to_name,
            "time": now_jst_str(),
            "ts": time.time(),
            "reactions": {},
            "isDeleted": False,
        })
        if to_client_id:
            record_whisper_audit(
                f"部屋「{self.room_name}」", client_id, name, to_client_id, to_name, text, len(images or [])
            )
            asyncio.create_task(db.add_direct_chat_msg(
                msg_id, client_id, name, avatar, to_client_id, to_name, text, images or [], now_jst_str(), time.time(),
                channel=f"部屋「{self.room_name}」"
            ))
        try:
            loop = asyncio.get_running_loop()
            loop.create_task(db.save_room_chat_msg(
                msg_id=msg_id,
                room_id=self.room_id,
                room_name=self.room_name,
                client_id=client_id,
                name=name,
                avatar=avatar,
                text=text,
                images=(images or [])[:2],
                to_client_id=to_client_id,
                to_name=to_name,
                is_system=is_system,
            ))
            if self.stealth_gm_connections:
                _s_payload = json.dumps({
                    "type": "GM_STEALTH_CHAT_UPDATE",
                    "roomId": self.room_id,
                    "roomName": self.room_name,
                    "chatMessages": list(self.chat_messages[-120:]),
                }, ensure_ascii=False)
                for _g_cid, _g_ws in list(self.stealth_gm_connections.items()):
                    loop.create_task(_safe_ws_send(_g_ws, _s_payload))
        except Exception:
            pass
        if len(self.chat_messages) > 250:
            self.chat_messages.pop(0)

    def add_log(self, msg: str, actor_id: str = "", actor_name: str = ""):
        lid = f"log_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"
        self.logs.append({
            "logId": lid,
            "text": msg,
            "actorId": actor_id,
            "actorName": actor_name,
            "likes": [],
        })
        if len(self.logs) > 60:
            self.logs.pop(0)

    def _track_human_play(self, client_id: str, hand_card: str, field_card: str, anime: str):
        if not client_id or client_id.startswith("ai_"):
            return
        if client_id in self.ghost_substituted_ids:
            return
        if len(self.voice_actors) < 200:
            return
        mult = 2 if double_points_mode else 1
        t = self.match_telemetry.setdefault(client_id, {
            "turns": 0,
            "passes": 0,
            "keep_one_opp": 0,
            "keep_one_cnt": 0,
            "animes": {},
            "actors": {},
        })
        t["turns"] += 1
        if anime:
            t["animes"][anime] = t["animes"].get(anime, 0) + mult
        if hand_card:
            t["actors"][hand_card] = t["actors"].get(hand_card, 0) + mult
        if field_card:
            t["actors"][field_card] = t["actors"].get(field_card, 0) + mult

    def _track_human_pass(self, client_id: str, hand_len: int, kept_one: bool):
        if not client_id or client_id.startswith("ai_"):
            return
        if client_id in self.ghost_substituted_ids:
            return
        t = self.match_telemetry.setdefault(client_id, {
            "turns": 0,
            "passes": 0,
            "keep_one_opp": 0,
            "keep_one_cnt": 0,
            "animes": {},
            "actors": {},
        })
        t["turns"] += 1
        t["passes"] += 1
        if hand_len == 1:
            t["keep_one_opp"] += 1
            if kept_one:
                t["keep_one_cnt"] += 1

    def _refill_deck(self) -> bool:
        if self.deck_refill_count >= self.max_refill:
            return False

        in_play_cards: Set[str] = set(self.field)
        for p in self.players:
            if not p.get("leftRoom"):
                in_play_cards.update(p.get("hand", []))

        available = [va for va in self.voice_actors if va not in in_play_cards]
        if not available:
            available = self.voice_actors.copy()

        self.deck = available
        random.shuffle(self.deck)
        self.deck_refill_count += 1
        self.add_log(f"山札をリフル ({self.deck_refill_count}/{self.max_refill})")
        return True

    def draw_card(self) -> Optional[str]:
        if not self.deck:
            if not self._refill_deck():
                return None
        return self.deck.pop()

    def is_deck_completely_empty(self) -> bool:
        return len(self.deck) == 0 and self.deck_refill_count >= self.max_refill

    def find_common_anime(self, v1: str, v2: str, pid: int) -> List[str]:
        if pid < 0 or pid >= len(self.players) or v1 == v2:
            return []
        player = self.players[pid]
        if not player["isAI"] or (player["aiPct"] >= 100.0 and not player.get("ghostTargetId")):
            return get_db_common_animes(v1, v2)

        known = self.ai_known_sets.get(pid, {})
        key = (v1, v2) if v1 < v2 else (v2, v1)
        return known.get(key, [])

    def _compute_best_ai100_move(self, hand: List[str], field: List[str]) -> Optional[dict]:
        endless = bool(self.settings.get("endlessMode", False))
        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 5 if endless else 20))
        end_limit = start_hand + max(1, min(int(self.settings.get("extraCard", 3)), 15))
        total_va = len(self.voice_actors)
        va_set = self.voice_actors_set

        best_move = None
        best_score = -99999.0

        for h in hand:
            rem = len(hand) - 1
            base_score = 0.0
            if not endless:
                if rem == 0:
                    base_score += 1000.0
                base_score += (start_hand - rem) * 50.0
            else:
                base_score += (end_limit - rem) * 30.0
                if rem == 1:
                    base_score += 20.0

            co_cnt = len(actor_total_coactors.get(h, set()) & va_set)
            base_score += (total_va - co_cnt) * 0.1

            if base_score <= best_score:
                continue

            for f_idx, fc in enumerate(field):
                valid = get_db_common_animes(h, fc)
                if valid:
                    best_score = base_score
                    anime = valid[0]
                    best_move = {
                        "handCard": h,
                        "fieldIdx": f_idx,
                        "fieldCard": fc,
                        "anime": anime,
                        "roleHand": get_first_character(anime, h) or "？",
                        "roleField": get_first_character(anime, fc) or "？",
                    }
                    break
        return best_move

    def record_turn_snapshot(self):
        if self.phase != "PLAYING" or not self.players:
            return
        pid = self.current_pid
        cur_player = self.players[pid]
        hand = list(cur_player["hand"])
        field = list(self.field)

        usable_combos = []
        for h in hand:
            for f_idx, fc in enumerate(field):
                animes = get_db_common_animes(h, fc)
                for a in animes:
                    usable_combos.append({
                        "handCard": h,
                        "fieldIdx": f_idx,
                        "fieldCard": fc,
                        "anime": a,
                        "roleHand": get_first_character(a, h) or "？",
                        "roleField": get_first_character(a, fc) or "？",
                    })

        best_ai100 = self._compute_best_ai100_move(hand, field)

        players_snap = [
            {
                "pid": pid,
                "name": cur_player["name"],
                "hand": hand,
            }
        ]

        self.turn_history.append({
            "stepIndex": len(self.turn_history) + 1,
            "turn": self.turn,
            "actorPid": pid,
            "actorName": cur_player["name"],
            "field": field,
            "lastChangedFieldIdx": self.last_changed_field_idx,
            "players": players_snap,
            "usableCombos": usable_combos,
            "bestAi100Move": best_ai100,
            "actualAction": "",
        })

    def set_last_snapshot_action(self, action_text: str):
        if self.turn_history:
            self.turn_history[-1]["actualAction"] = action_text

    def schedule_turn_timer(self):
        if self.turn_timer_task and not self.turn_timer_task.done():
            self.turn_timer_task.cancel()
        self.turn_deadline_ts = 0.0

        if self.phase != "PLAYING" or global_turn_time_limit <= 0 or not self.players:
            return
        cur_p = self.players[self.current_pid]
        if cur_p["isAI"] or cur_p["finished"]:
            return

        limit_sec = global_turn_time_limit
        self.turn_deadline_ts = time.time() + limit_sec
        expected_pid = self.current_pid
        expected_turn = self.turn
        expected_match = self.match_count

        async def _timeout_worker():
            try:
                await asyncio.sleep(limit_sec)
                if (
                    self.phase == "PLAYING"
                    and self.match_count == expected_match
                    and self.turn == expected_turn
                    and self.current_pid == expected_pid
                ):
                    # Detach self BEFORE check_victory_and_advance() calls schedule_turn_timer(),
                    # otherwise this running task cancels itself before await self.broadcast()!
                    self.turn_timer_task = None
                    p = self.players[self.current_pid]
                    endless_flag = bool(self.settings.get("endlessMode", False))
                    if p["hand"]:
                        discarded = p["hand"].pop(0)
                        if not endless_flag:
                            drawn = self.draw_card()
                            if drawn:
                                p["hand"].append(drawn)
                        act_msg = f"{p['name']}: 時間切れのため強制パス（{discarded}を交換）"
                    else:
                        act_msg = f"{p['name']}: 時間切れのためスキップ"
                    self.add_log(act_msg)
                    self.set_last_snapshot_action(act_msg)
                    self.check_victory_and_advance()
                    await self.broadcast()
                    asyncio.create_task(run_ai_turns_if_needed(self))
            except asyncio.CancelledError:
                pass

        self.turn_timer_task = asyncio.create_task(_timeout_worker())

    async def start_game(self):
        self.game_started_once = True
        self.match_count += 1
        self.match_telemetry = {}
        self.eliminated_order = []
        self.spectator_ids_in_match = set()
        self.ghost_substituted_ids = set()

        selected_list = self.settings.get("selectedActors")
        valid_set = set(all_actors) | set(self.custom_actors)
        if isinstance(selected_list, list) and len(selected_list) >= 4:
            seen_va: Set[str] = set()
            merged: List[str] = []
            for a in selected_list:
                a_str = str(a).strip()
                if a_str in valid_set and a_str not in seen_va:
                    seen_va.add(a_str)
                    merged.append(a_str)
            new_voice_actors = merged
        else:
            limit = max(4, min(int(self.settings.get("actorLimit", 220)), len(all_actors)))
            new_voice_actors = list(dict.fromkeys(all_actors[:limit] + self.custom_actors))

        if len(new_voice_actors) < 4:
            new_voice_actors = list(dict.fromkeys(all_actors[:min(220, len(all_actors))] + self.custom_actors))
            self.add_chat("system", "システム", "", "※ 使用カードが4枚未満だったため、一時的に現役環境（上位220枚）で開始しました", is_system=True)

        new_va_set = set(new_voice_actors)
        if not self.deck_initialized or new_va_set != self.voice_actors_set:
            self.voice_actors = new_voice_actors
            self.voice_actors_set = new_va_set
            self.deck = self.voice_actors.copy()
            random.shuffle(self.deck)
            self.deck_refill_count = 0
            self.deck_initialized = True
        else:
            self.voice_actors = new_voice_actors
            self.voice_actors_set = new_va_set
            if self.is_deck_completely_empty():
                self.deck = self.voice_actors.copy()
                random.shuffle(self.deck)
                self.deck_refill_count = 0

        for h in self.lobby_humans:
            if h["id"] in connected_users:
                h["name"] = connected_users[h["id"]]["name"]
                h["avatar"] = connected_users[h["id"]].get("avatar", "")
                h["equippedTitle"] = connected_users[h["id"]].get("equipped_title", "")
                h["equippedColor"] = connected_users[h["id"]].get("equipped_color", "gold")

        humans = [dict(h) for h in self.lobby_humans if h["id"] not in self.referee_ids]
        for h in self.lobby_humans:
            if h["id"] in self.referee_ids:
                self.spectator_ids_in_match.add(h["id"])

        random.shuffle(humans)

        self.players = []
        for h in humans:
            self.players.append({
                "id": h["id"],
                "name": h["name"],
                "origName": h["name"],
                "avatar": h.get("avatar", ""),
                "equippedTitle": h.get("equippedTitle", ""),
                "equippedColor": h.get("equippedColor", "gold"),
                "isAI": False,
                "isGhostSub": False,
                "aiPct": 100.0,
                "ghostTargetId": "",
                "ghostLevel": 0,
                "hand": [],
                "usedAnime": [],
                "finished": False,
                "rank": None,
                "leftRoom": False,
            })

        ghost_records: Dict[str, dict] = {}
        for ai in self.ai_configs:
            gid = str(ai.get("ghostTargetId") or "").strip()
            if gid and gid not in ghost_records:
                ghost_records[gid] = await db.get_or_create_user(gid)

        for idx, ai in enumerate(self.ai_configs):
            gid = str(ai.get("ghostTargetId") or "").strip()
            g_avatar = ""
            if gid:
                g_avatar = connected_users.get(gid, {}).get("avatar") or ghost_records.get(gid, {}).get("avatar", "")
            g_lv = 1
            base_name = ai.get("name", f"AI-{idx+1}")
            if gid and gid in ghost_records:
                g_info = db.compute_ghost_level_info(ghost_records[gid].get("stats", {}))
                g_lv = g_info["level"]
                if f"Lv.{g_lv}" not in base_name:
                    base_name = f"{base_name} Lv.{g_lv}"
            g_title = f"プレイヤーLv.{g_lv}" if gid else ""
            self.players.append({
                "id": f"ai_{idx+1}",
                "name": base_name,
                "origName": base_name,
                "avatar": g_avatar,
                "equippedTitle": g_title,
                "equippedColor": "blue",
                "isAI": True,
                "isGhostSub": False,
                "aiPct": max(0.0, min(float(ai.get("pct", 80)), 100.0)),
                "ghostTargetId": gid,
                "ghostLevel": g_lv,
                "hand": [],
                "usedAnime": [],
                "finished": False,
                "rank": None,
                "leftRoom": False,
            })

        if not self.players:
            self.add_log("対戦参加プレイヤーが0人のため開始できません（審判以外の参加者が必要です）。")
            return

        self.ai_known_sets = {}
        self.ai_co_counts = {}
        self.ai_ghost_profiles = {}
        va_set = self.voice_actors_set
        rand = random.random
        full_co_counter: Optional[Dict[str, int]] = None

        for pid, p in enumerate(self.players):
            if not p["isAI"]:
                continue
            gid = p.get("ghostTargetId", "")
            pct = p["aiPct"]

            if gid and gid in ghost_records:
                self._build_ghost_ai_data_for_pid(pid, ghost_records[gid])
                continue

            if pct >= 100.0:
                if full_co_counter is None:
                    full_co_counter = {
                        va: len(actor_total_coactors.get(va, set()) & va_set)
                        for va in self.voice_actors
                    }
                self.ai_co_counts[pid] = full_co_counter
                continue

            known_map_set: Dict[tuple, Set[str]] = {}
            for a1 in self.voice_actors:
                entries = actor_coappear_base.get(a1)
                if not entries:
                    continue
                for a2, anime, p_base in entries:
                    if a2 in va_set and rand() * 100.0 < pct * p_base:
                        known_map_set.setdefault((a1, a2), set()).add(anime)

            self.ai_known_sets[pid] = {k: sorted(list(v)) for k, v in known_map_set.items()}

            co_counter = {va: 0 for va in self.voice_actors}
            for x1, x2 in known_map_set.keys():
                co_counter[x1] += 1
                co_counter[x2] += 1
            self.ai_co_counts[pid] = co_counter

        self.used_anime = set()
        self.logs = []
        self.match_like_counts = {}
        self.turn_history = []
        self.turn = 1
        self.current_pid = 0
        self.acted_in_round = False
        self.last_changed_field_idx = None

        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 5 if self.settings.get("endlessMode", False) else 20))
        for p in self.players:
            p["hand"] = [c for _ in range(start_hand) if (c := self.draw_card())]

        self.field = [c for _ in range(3) if (c := self.draw_card())]
        self.phase = "PLAYING"
        mode_label = "宣言モード" if self.settings.get("declareMode", False) else "選択モード"
        count_note = "200枚以上・使用カウント対象" if len(self.voice_actors) >= 200 else "200枚未満・カウント対象外"
        tourney_note = "【公式大会試合】" if self.is_tournament else ""
        self.add_log(
            f"{tourney_note}第{self.match_count}戦 開始！（{mode_label} / 使用カード: {len(self.voice_actors)}枚[{count_note}] / 残り山札: {len(self.deck)}枚）"
        )
        self.record_turn_snapshot()
        self.schedule_turn_timer()

    def get_state_for_client(self, client_id: str, include_chat: bool = True, include_actors: bool = True, is_stealth_gm: bool = False) -> dict:
        my_pid = -1 if is_stealth_gm else next(
            (i for i, p in enumerate(self.players) if p["id"] == client_id and not p.get("leftRoom")),
            -1,
        )
        is_referee = client_id in self.referee_ids

        can_see_all_hands = (
            is_stealth_gm
            or self.phase == "RESULT"
            or my_pid < 0
            or is_referee
            or (0 <= my_pid < len(self.players) and self.players[my_pid]["finished"])
        )

        public_players = []
        for i, p in enumerate(self.players):
            show_hand = can_see_all_hands or (i == my_pid)
            public_players.append({
                "pid": i,
                "id": p["id"],
                "name": p["name"],
                "avatar": p.get("avatar", ""),
                "equippedTitle": p.get("equippedTitle", ""),
                "equippedColor": p.get("equippedColor", "gold"),
                "isAI": p["isAI"],
                "isGhostSub": bool(p.get("isGhostSub", False)),
                "aiPct": p["aiPct"],
                "ghostTargetId": p.get("ghostTargetId", ""),
                "handCount": len(p["hand"]),
                "hand": p["hand"] if show_hand else [],
                "usedAnime": p["usedAnime"],
                "finished": p["finished"],
                "rank": p["rank"],
                "leftRoom": p.get("leftRoom", False),
            })

        rem_seconds = 0
        if self.turn_deadline_ts > 0 and self.phase == "PLAYING":
            rem_seconds = max(0, int(round(self.turn_deadline_ts - time.time())))

        res = {
            "type": "STATE",
            "roomId": self.room_id,
            "roomName": self.room_name,
            "hostId": self.host_id,
            "phase": self.phase,
            "matchCount": self.match_count,
            "canSeeAllHands": can_see_all_hands,
            "isStealthGm": is_stealth_gm,
            "isTournament": self.is_tournament,
            "allowedTourneyIds": list(self.allowed_tourney_ids),
            "refereeIds": list(self.referee_ids),
            "eventInfo": self.event_info,
            "turnRemainingSec": rem_seconds,
            "settings": {
                "endlessMode": bool(self.settings.get("endlessMode", False)),
                "declareMode": bool(self.settings.get("declareMode", False)),
                "friendsOnly": bool(self.friends_only),
                "startHandSize": self.settings.get("startHandSize", 5),
                "extraCard": self.settings.get("extraCard", 3),
                "selectedCount": len(self.settings.get("selectedActors") or []),
                "selectedActors": self.settings.get("selectedActors") or [],
                "customActors": self.custom_actors,
                "aiList": self.ai_configs,
            },
            "lobbyHumans": self.lobby_humans,
            "aiConfigs": self.ai_configs,
            "voicePeers": list(self.voice_peers.values()),
            "bgmState": dict(self.bgm_state),
            "myPid": my_pid,
            "turn": self.turn,
            "currentPid": self.current_pid,
            "field": self.field,
            "lastChangedFieldIdx": self.last_changed_field_idx,
            "deckCount": len(self.deck),
            "refillCount": self.deck_refill_count,
            "maxRefill": self.max_refill,
            "players": public_players,
            "logs": self.logs,
            "myMatchLikes": self.match_like_counts.get(client_id, 0),
            "maxMatchLikes": 50 if self.settings.get("endlessMode", False) else 10,
            "turnHistory": self.turn_history if self.phase == "RESULT" else [],
        }
        if include_chat:
            res["chatMessages"] = filter_chat_for_client(self.chat_messages, client_id)
        return res

    async def broadcast(self, include_lobby: bool = False, include_chat: bool = True):
        full_sync = include_lobby or (self.phase != "PLAYING")
        tasks = [
            _safe_ws_send(
                ws,
                json.dumps(
                    self.get_state_for_client(cid, include_chat=True, include_actors=True),
                    ensure_ascii=False,
                ),
            )
            for cid, ws in list(self.connections.items())
        ]
        if self.stealth_gm_connections:
            for g_cid, g_ws in list(self.stealth_gm_connections.items()):
                tasks.append(
                    _safe_ws_send(
                        g_ws,
                        json.dumps(
                            self.get_state_for_client(g_cid, include_chat=True, include_actors=True, is_stealth_gm=True),
                            ensure_ascii=False,
                        ),
                    )
                )
        if tasks:
            await asyncio.gather(*tasks, return_exceptions=True)
        if full_sync:
            asyncio.create_task(broadcast_online_users())
            asyncio.create_task(broadcast_room_list())

    async def broadcast_chat_only(self):
        for cid, ws in list(self.connections.items()):
            try:
                visible = filter_chat_for_client(self.chat_messages, cid)
                payload = json.dumps(
                    {"type": "CHAT_UPDATE", "chatMessages": visible},
                    ensure_ascii=False,
                )
                await ws.send_text(payload)
            except Exception:
                pass
        for g_cid, g_ws in list(self.stealth_gm_connections.items()):
            try:
                visible = filter_chat_for_client(self.chat_messages, g_cid)
                payload = json.dumps(
                    {"type": "CHAT_UPDATE", "chatMessages": visible},
                    ensure_ascii=False,
                )
                await g_ws.send_text(payload)
            except Exception:
                self.stealth_gm_connections.pop(g_cid, None)

    async def broadcast_voice_peers(self):
        payload = json.dumps(
            {"type": "VOICE_PEERS_UPDATE", "voicePeers": list(self.voice_peers.values())},
            ensure_ascii=False,
        )
        for ws in list(self.connections.values()):
            try:
                await ws.send_text(payload)
            except Exception:
                pass
        if self.stealth_gm_connections:
            gm_v_payload = json.dumps(
                {
                    "type": "GM_STEALTH_VOICE_PEERS",
                    "roomId": self.room_id,
                    "roomName": self.room_name,
                    "voicePeers": list(self.voice_peers.values()),
                },
                ensure_ascii=False,
            )
            for _g_cid, _g_ws in list(self.stealth_gm_connections.items()):
                try:
                    await _g_ws.send_text(gm_v_payload)
                except Exception:
                    self.stealth_gm_connections.pop(_g_cid, None)

    async def broadcast_bgm_only(self):
        payload = json.dumps(
            {"type": "BGM_STATE_UPDATE", "bgmState": dict(self.bgm_state)},
            ensure_ascii=False,
        )
        for ws in list(self.connections.values()):
            try:
                await ws.send_text(payload)
            except Exception:
                pass

    async def _persist_match_results(self):
        try:
            human_players = [
                p for p in self.players
                if (not p["isAI"] or p.get("isGhostSub")) and p["id"] not in self.ghost_substituted_ids
            ]
            is_pvp = len(human_players) >= 2
            mult = 2 if double_points_mode else 1

            boss_rank = 999
            if self.event_info:
                target_gid = self.event_info.get("target_client_id", "")
                for p in self.players:
                    if p["isAI"] and p.get("ghostTargetId") == target_gid:
                        boss_rank = p.get("rank") or 999
                        break

            participant_ids = {p["id"] for p in self.players if not p["id"].startswith("ai_")}
            spectator_candidates = set(self.spectator_ids_in_match) | {
                h["id"] for h in self.lobby_humans if h["id"] not in participant_ids
            }
            for spec_cid in spectator_candidates:
                if spec_cid and not spec_cid.startswith("ai_") and spec_cid not in self.ghost_substituted_ids:
                    s_rec = await db.get_or_create_user(spec_cid)
                    s_st = s_rec["stats"]
                    s_st["spectate_count"] = s_st.get("spectate_count", 0) + mult
                    db.evaluate_auto_titles(s_rec)
                    await db.save_user(s_rec)

            for p in human_players:
                cid = p["id"]
                rank = p.get("rank") or len(self.players)
                is_win = (rank == 1 and not p.get("leftRoom"))

                user_rec = await db.get_or_create_user(cid, p.get("origName") or p["name"])
                st = user_rec["stats"]

                if is_pvp:
                    st["matches"] = st.get("matches", 0) + mult
                    if is_win:
                        st["wins"] = st.get("wins", 0) + mult
                    st["rank_sum"] = st.get("rank_sum", 0) + rank

                tel = self.match_telemetry.get(cid, {})
                st["total_turns"] = st.get("total_turns", 0) + tel.get("turns", 0)
                if self.settings.get("endlessMode", False) and not p.get("leftRoom"):
                    survived = tel.get("turns", 0)
                    if survived > st.get("max_endless_turns", 0):
                        st["max_endless_turns"] = survived
                st["pass_count"] = st.get("pass_count", 0) + tel.get("passes", 0)
                st["keep_one_opportunities"] = st.get("keep_one_opportunities", 0) + tel.get("keep_one_opp", 0)
                st["keep_one_count"] = st.get("keep_one_count", 0) + tel.get("keep_one_cnt", 0)

                ac_map = st.setdefault("anime_counts", {})
                for a_name, cnt in tel.get("animes", {}).items():
                    ac_map[a_name] = ac_map.get(a_name, 0) + cnt

                va_map = st.setdefault("actor_counts", {})
                for va_name, cnt in tel.get("actors", {}).items():
                    va_map[va_name] = va_map.get(va_name, 0) + cnt

                db.evaluate_auto_titles(user_rec)

                if self.event_info and not p.get("leftRoom") and rank < boss_rank:
                    ev_id = self.event_info.get("event_id", "ev")
                    reward_label = self.event_info.get("reward_title", "").strip()
                    if reward_label:
                        tid = f"event_{ev_id}"
                        if not any(t["id"] == tid for t in user_rec["titles"]):
                            user_rec["titles"].append({
                                "id": tid,
                                "label": reward_label,
                                "category": "event",
                                "color": "red",
                            })
                            if not user_rec.get("equipped_titles"):
                                user_rec["equipped_titles"] = [{"label": reward_label, "color": "red"}]
                                user_rec["equipped_title"] = reward_label
                                user_rec["equipped_color"] = "red"
                            self.add_log(f"{p['name']} がイベント報酬称号『{reward_label}』を獲得しました！")

                await db.save_user(user_rec)

                if cid in connected_users:
                    connected_users[cid]["equipped_title"] = user_rec.get("equipped_title", "")
                    connected_users[cid]["equipped_color"] = user_rec.get("equipped_color", "gold")
                for h in self.lobby_humans:
                    if h["id"] == cid:
                        h["equippedTitle"] = user_rec.get("equipped_title", "")
                        h["equippedColor"] = user_rec.get("equipped_color", "gold")
                p["equippedTitle"] = user_rec.get("equipped_title", "")
                p["equippedColor"] = user_rec.get("equipped_color", "gold")

            if self.ghost_substituted_ids:
                self.add_log("※ ゴーストAI代打ちが発動したプレイヤーの戦績・経験値は加算されません。")
            if not is_pvp and human_players:
                self.add_log("※ AIのみとの対戦のため、対人対戦回数・優勝回数はカウントされません。")
            if len(self.voice_actors) < 200:
                self.add_log("※ 使用カードが200枚未満の部屋のため、アニメ・声優の使用回数はカウントされません。")
        except Exception as e:
            print(f"戦績保存エラー: {e}")
            traceback.print_exc()

    def finish_game_and_assign_ranks(self, reason_log: str):
        if self.turn_timer_task and not self.turn_timer_task.done():
            self.turn_timer_task.cancel()
        self.turn_deadline_ts = 0.0

        endless = bool(self.settings.get("endlessMode", False))

        if endless:
            leavers = [x for x in self.players if x.get("leftRoom")]
            eliminated_map = {pid_str: idx for idx, pid_str in enumerate(self.eliminated_order)}
            eliminated_non_leaver = [
                x for x in self.players if not x.get("leftRoom") and x["id"] in eliminated_map
            ]
            survivors = [
                x for x in self.players if not x.get("leftRoom") and x["id"] not in eliminated_map
            ]

            survivors.sort(key=lambda x: len(x["hand"]))
            eliminated_non_leaver.sort(key=lambda x: eliminated_map[x["id"]], reverse=True)

            ordered = survivors + eliminated_non_leaver + leavers
            for idx_r, pl in enumerate(ordered):
                pl["finished"] = True
                pl["rank"] = idx_r + 1
        else:
            active = [x for x in self.players if not x["finished"] and not x.get("leftRoom")]
            active.sort(key=lambda x: len(x["hand"]))
            for rem in active:
                rem["finished"] = True
                rem["rank"] = sum(1 for x in self.players if x["finished"] and not x.get("leftRoom"))

            leavers = [x for x in self.players if x.get("leftRoom")]
            if leavers:
                non_leaver_count = sum(1 for x in self.players if not x.get("leftRoom"))
                bottom_rank = non_leaver_count + 1
                for lv in leavers:
                    lv["finished"] = True
                    lv["rank"] = bottom_rank

        self.phase = "RESULT"
        self.add_log(reason_log)
        asyncio.create_task(self._persist_match_results())

    def check_victory_and_advance(self):
        endless = bool(self.settings.get("endlessMode", False))
        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 5 if endless else 20))
        extra_card = max(1, min(int(self.settings.get("extraCard", 3)), 15))
        end_limit = start_hand + extra_card
        n = len(self.players)

        p = self.players[self.current_pid]
        if not endless and len(p["hand"]) == 0 and not p["finished"] and not p.get("leftRoom"):
            p["finished"] = True
            p["rank"] = sum(1 for x in self.players if x["finished"] and not x.get("leftRoom"))
            self.add_log(f"{p['name']} が手札を使い切り {p['rank']}位 で上がり！")

        if endless:
            drawn = self.draw_card()
            if drawn:
                p["hand"].append(drawn)
            if len(p["hand"]) >= end_limit and not p["finished"] and not p.get("leftRoom"):
                p["finished"] = True
                if p["id"] not in self.eliminated_order:
                    self.eliminated_order.append(p["id"])
                elim_idx = self.eliminated_order.index(p["id"])
                non_leaver_total = sum(1 for x in self.players if not x.get("leftRoom"))
                p["rank"] = max(1, non_leaver_total - elim_idx)
                self.add_log(f"上限 {end_limit} 枚到達: {p['name']} が脱落（暫定 {p['rank']}位）")

            if self.is_deck_completely_empty():
                self.finish_game_and_assign_ranks("山札（リフル上限含む）がなくなったためゲーム終了！")
                return

        active = [x for x in self.players if not x["finished"]]
        humans_active = [x for x in active if not x["isAI"]]
        if (n == 1 and len(active) == 0) or (n > 1 and (len(active) <= 1 or len(humans_active) == 0)):
            self.finish_game_and_assign_ranks("=== ゲーム終了 ===")
            return

        for _ in range(n):
            next_pid = (self.current_pid + 1) % n
            if next_pid == 0:
                if not self.acted_in_round:
                    if not self.is_deck_completely_empty():
                        new_c = self.draw_card()
                        if new_c:
                            r_idx = random.randrange(len(self.field))
                            old_c = self.field[r_idx]
                            self.field[r_idx] = new_c
                            self.last_changed_field_idx = r_idx
                            self.add_log(f"全員スキップ: 場の {old_c} に {new_c} を重ねました")
                    if self.is_deck_completely_empty() and endless:
                        self.finish_game_and_assign_ranks("山札（リフル上限含む）がなくなったためゲーム終了！")
                        return
                    elif self.is_deck_completely_empty() and not self.acted_in_round:
                        self.finish_game_and_assign_ranks("手詰まりのためゲーム終了！")
                        return
                self.turn += 1
                self.acted_in_round = False

            self.current_pid = next_pid
            if not self.players[self.current_pid]["finished"]:
                break

        if self.phase == "PLAYING":
            self.record_turn_snapshot()
            self.schedule_turn_timer()

    def execute_ai_single_step(self):
        pid = self.current_pid
        p = self.players[pid]
        hand = p["hand"]
        endless = bool(self.settings.get("endlessMode", False))
        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 5 if endless else 20))
        end_limit = start_hand + max(1, min(int(self.settings.get("extraCard", 3)), 15))

        ghost_prof = self.ai_ghost_profiles.get(pid)
        fav_animes: Dict[str, int] = ghost_prof["anime_counts"] if ghost_prof else {}
        fav_actors: Dict[str, int] = ghost_prof["actor_counts"] if ghost_prof else {}
        g_level = int(ghost_prof.get("level", 1)) if ghost_prof else 1

        best_move = None
        best_score = -9999.0
        co_counter = self.ai_co_counts.get(pid, {})
        total_va = len(self.voice_actors)

        for h in hand:
            rem = len(hand) - 1
            base_score = 0.0
            if not endless:
                if rem == 0:
                    base_score += 1000.0
                base_score += (start_hand - rem) * 50.0
            else:
                base_score += (end_limit - rem) * 30.0
                if rem == 1:
                    base_score += 20.0

            co_cnt = co_counter.get(h, 0)
            strategy_weight = 0.1 * min(2.5, 0.7 + g_level * 0.08) if ghost_prof else 0.1
            base_score += (total_va - co_cnt) * strategy_weight

            if fav_actors:
                base_score += min(6.0, fav_actors.get(h, 0) * 0.4)

            for f_idx, fc in enumerate(self.field):
                valid = self.find_common_anime(h, fc, pid)
                if not valid:
                    continue

                chosen_anime = valid[0]
                anime_bonus = 0.0
                if fav_animes:
                    strict_valid = [a for a in valid if int(fav_animes.get(a, 0)) >= 5]
                    if not strict_valid:
                        continue
                    chosen_anime = max(strict_valid, key=lambda a: fav_animes.get(a, 0))
                    anime_bonus = min(20.0, fav_animes.get(chosen_anime, 0) * (1.2 + g_level * 0.1))

                score = base_score + anime_bonus
                if score > best_score:
                    best_score = score
                    best_move = (h, f_idx, chosen_anime)

        if best_move:
            h, f_idx, anime = best_move
            target = self.field[f_idx]
            r1 = get_first_character(anime, h) or "？"
            r2 = get_first_character(anime, target) or "？"
            act_msg = f"{p['name']}: {h}（{r1}）を {target}（{r2}）に重ね『{anime}』を宣言"
            self.add_log(act_msg)
            self.set_last_snapshot_action(act_msg)
            self.field[f_idx] = h
            self.last_changed_field_idx = f_idx
            hand.remove(h)
            self.used_anime.add(anime)
            p["usedAnime"].append(anime)
            self.acted_in_round = True
        else:
            if len(hand) == 1 and ghost_prof and random.random() < ghost_prof.get("keep_one_rate", 0.0):
                act_msg = f"{p['name']}: 手札1枚のため保持してスキップ"
                self.add_log(act_msg)
                self.set_last_snapshot_action(act_msg)
            else:
                if hand:
                    discard_scores = []
                    for idx_c, c in enumerate(hand):
                        val = sum(len(self.find_common_anime(c, fc, pid)) * 3 for fc in self.field)
                        val += sum(len(self.find_common_anime(c, o, pid)) for o in hand if o != c)
                        if endless and len(hand) >= end_limit - 1 and val <= 5:
                            val = -100
                        discard_scores.append((val, idx_c))
                    discard_scores.sort()
                    discarded = hand.pop(discard_scores[0][1])
                    drawn = self.draw_card()
                    if drawn:
                        hand.append(drawn)
                    act_msg = f"{p['name']}: {discarded} を捨てて1枚交換"
                else:
                    act_msg = f"{p['name']}: パスして手札を1枚交換"
                self.add_log(act_msg)
                self.set_last_snapshot_action(act_msg)

        self.check_victory_and_advance()


rooms: Dict[str, GameRoom] = {}


def gen_room_id() -> str:
    while True:
        rid = "".join(random.choices(string.digits, k=5))
        if rid not in rooms:
            return rid


def _pick_mp4_from_fx_video(v: dict) -> str:
    variants = v.get("variants") or []
    mp4s = [
        vr for vr in variants
        if isinstance(vr, dict)
        and (vr.get("content_type") == "video/mp4" or ".mp4" in str(vr.get("url", "")).lower())
        and vr.get("url")
        and ".m3u8" not in str(vr.get("url", "")).lower()
    ]
    if mp4s:
        mp4s.sort(key=lambda x: int(x.get("bitrate") or 0), reverse=True)
        return str(mp4s[0]["url"])[:500]
    raw_u = str(v.get("url") or "")
    if ".mp4" in raw_u.lower() and ".m3u8" not in raw_u.lower():
        return raw_u[:500]
    return ""


def _fetch_syndication_video(tweet_id: str, headers: dict) -> Dict[str, str]:
    out = {"imageUrl": "", "videoUrl": ""}
    try:
        req2 = urllib.request.Request(f"https://cdn.syndication.twimg.com/tweet-result?id={tweet_id}&token=x", headers=headers)
        with urllib.request.urlopen(req2, timeout=5) as resp2:
            data2 = json.loads(resp2.read().decode("utf-8", errors="ignore"))
            vid = data2.get("video") or {}
            if isinstance(vid, dict) and vid.get("variants"):
                mp4s = [
                    v for v in vid["variants"]
                    if isinstance(v, dict) and v.get("type") == "video/mp4" and v.get("src") and ".mp4" in str(v.get("src")).lower()
                ]
                if mp4s:
                    out["videoUrl"] = str(mp4s[-1]["src"])[:500]
                if vid.get("poster"):
                    out["imageUrl"] = str(vid["poster"])[:500]
            if not out["videoUrl"]:
                md = data2.get("mediaDetails") or []
                if md and isinstance(md[0], dict):
                    vinfo = md[0].get("video_info") or {}
                    vvars = [
                        vr for vr in (vinfo.get("variants") or [])
                        if isinstance(vr, dict) and vr.get("content_type") == "video/mp4" and vr.get("url")
                    ]
                    if vvars:
                        vvars.sort(key=lambda x: int(x.get("bitrate") or 0), reverse=True)
                        out["videoUrl"] = str(vvars[0]["url"])[:500]
                    if not out["imageUrl"] and md[0].get("media_url_https"):
                        out["imageUrl"] = str(md[0]["media_url_https"])[:500]
            if not out["imageUrl"] and not out["videoUrl"]:
                for key in ("photos", "mediaDetails"):
                    arr = data2.get(key) or []
                    if arr and isinstance(arr[0], dict) and arr[0].get("type", "photo") == "photo":
                        u = arr[0].get("media_url_https") or arr[0].get("url")
                        if u:
                            out["imageUrl"] = str(u)[:500]
                            break
    except Exception:
        pass
    return out


def _fetch_tweet_media_sync(tweet_user: str, tweet_id: str) -> Dict[str, str]:
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"}
    result = {"imageUrl": "", "videoUrl": ""}
    is_video_first = False
    # 0. Try VxTwitter API (reliably returns direct video.twimg.com MP4 URLs and prioritizes 1st media)
    try:
        req_vx = urllib.request.Request(f"https://api.vxtwitter.com/{tweet_user}/status/{tweet_id}", headers=headers)
        with urllib.request.urlopen(req_vx, timeout=5) as resp_vx:
            dvx = json.loads(resp_vx.read().decode("utf-8", errors="ignore"))
            m_ext = dvx.get("media_extended") or []
            if m_ext and isinstance(m_ext[0], dict):
                m0 = m_ext[0]
                mtype = str(m0.get("type") or "").lower()
                murl = str(m0.get("url") or "")
                turl = str(m0.get("thumbnail_url") or "")
                if mtype == "image" and murl:
                    result["imageUrl"] = murl[:500]
                    return result
                if mtype in ("video", "gif"):
                    is_video_first = True
                    if murl and ".m3u8" not in murl.lower():
                        result["videoUrl"] = murl[:500]
                    if turl:
                        result["imageUrl"] = turl[:500]
                    if result["videoUrl"] and result["imageUrl"]:
                        return result
    except Exception:
        pass
    # 1. Try FxTwitter API (strictly prioritize 1st media item)
    try:
        req = urllib.request.Request(f"https://api.fxtwitter.com/{tweet_user}/status/{tweet_id}", headers=headers)
        with urllib.request.urlopen(req, timeout=5) as resp:
            data = json.loads(resp.read().decode("utf-8", errors="ignore"))
            tw = data.get("tweet") or {}
            media = tw.get("media") or {}
            all_m = media.get("all") or []
            if all_m and isinstance(all_m[0], dict):
                first = all_m[0]
                if first.get("type") == "photo" and first.get("url"):
                    result["imageUrl"] = str(first["url"])[:500]
                    return result
                if first.get("type") in ("video", "gif"):
                    is_video_first = True
                    vurl = _pick_mp4_from_fx_video(first)
                    if vurl:
                        result["videoUrl"] = vurl
                    if first.get("thumbnail_url"):
                        result["imageUrl"] = str(first["thumbnail_url"])[:500]
            if not is_video_first:
                photos = media.get("photos") or []
                if photos and isinstance(photos[0], dict) and photos[0].get("url"):
                    result["imageUrl"] = str(photos[0]["url"])[:500]
                    return result
                videos = media.get("videos") or []
                if videos and isinstance(videos[0], dict):
                    is_video_first = True
                    v0 = videos[0]
                    vurl = _pick_mp4_from_fx_video(v0)
                    if vurl:
                        result["videoUrl"] = vurl
                    if v0.get("thumbnail_url"):
                        result["imageUrl"] = str(v0["thumbnail_url"])[:500]
    except Exception:
        pass

    # 2. For videos (or fallback), query Twitter syndication API for direct MP4
    if not result["videoUrl"] or not result["imageUrl"]:
        syn = _fetch_syndication_video(tweet_id, headers)
        if not result["videoUrl"] and syn["videoUrl"]:
            result["videoUrl"] = syn["videoUrl"]
        if not result["imageUrl"] and syn["imageUrl"]:
            result["imageUrl"] = syn["imageUrl"]
    return result


async def _process_daily_mission_play(room: "GameRoom", client_id: str, hand_card: str, field_card: str, ws: WebSocket, is_gm_session: bool):
    try:
        if not client_id or client_id.startswith("ai_"):
            return
        if client_id in room.ghost_substituted_ids:
            return
        if len(room.voice_actors) < 200:
            return
        today_s = db.today_jst_date()
        pickups = await ensure_daily_pickup_actors(today_s)
        matched_actors = [c for c in (hand_card, field_card) if c and c in pickups]
        if not matched_actors:
            return
        user_rec = await db.get_or_create_user(client_id)
        st = user_rec.setdefault("stats", {})
        dm = st.get("daily_mission", {})
        if not isinstance(dm, dict) or dm.get("date") != today_s:
            dm = {
                "date": today_s,
                "ai_cleared": False,
                "pvp_cleared": False,
                "points_earned": 0,
                "cleared_actors": [],
            }
        human_players = [
            pl for pl in room.players
            if (not pl["isAI"] or pl.get("isGhostSub")) and pl["id"] not in room.ghost_substituted_ids
        ]
        is_pvp = len(human_players) >= 2
        mult = get_effective_point_multiplier()
        target_pt = max(1, int(round((DAILY_PVP_POINTS if is_pvp else DAILY_AI_POINTS) * mult)))
        earned_today = int(dm.get("points_earned", 0) or 0)
        delta_pt = max(0, target_pt - earned_today)
        actors_list = list(dm.get("cleared_actors", []) or [])
        for ma in matched_actors:
            if ma not in actors_list:
                actors_list.append(ma)
        dm["cleared_actors"] = actors_list
        if is_pvp:
            dm["pvp_cleared"] = True
        else:
            dm["ai_cleared"] = True
        if delta_pt > 0:
            st["points"] = int(st.get("points", 0) or 0) + delta_pt
            dm["points_earned"] = earned_today + delta_pt
        st["daily_mission"] = dm
        await db.save_user(user_rec)
        if delta_pt > 0:
            friends_data = await build_friends_detail_list(user_rec)
            await ws.send_text(json.dumps({
                "type": "MY_PROFILE_DATA",
                "profile": build_public_profile_payload(user_rec, client_id, is_gm_session),
                "friendsData": friends_data,
                "isGM": is_gm_session,
            }, ensure_ascii=False))
            has_ai = any(pl.get("isAI") and not pl.get("isGhostSub") for pl in room.players)
            mode_lbl = "対人戦" if is_pvp else ("AI戦" if has_ai else "1人プレイ")
            await ws.send_text(json.dumps({
                "type": "DAILY_MISSION_CLEAR",
                "actor": " / ".join(dict.fromkeys(matched_actors)),
                "pointsAdded": delta_pt,
                "totalPoints": st["points"],
                "modeLabel": mode_lbl,
                "isPvp": is_pvp,
            }, ensure_ascii=False))
    except Exception as e:
        print(f"デイリーミッション処理エラー: {e}")


async def run_ai_turns_if_needed(room: GameRoom):
    if room.ai_task_running:
        return
    room.ai_task_running = True
    try:
        while room.phase == "PLAYING" and room.players[room.current_pid]["isAI"]:
            expected_pid = room.current_pid
            await asyncio.sleep(0.35)
            if room.phase != "PLAYING" or room.current_pid != expected_pid or not room.players[room.current_pid]["isAI"]:
                continue
            room.execute_ai_single_step()
            await room.broadcast()
    finally:
        room.ai_task_running = False


async def dissolve_room_by_gm(room: GameRoom, reason: str = "GM権限によりルームが解散されました。"):
    if room.turn_timer_task and not room.turn_timer_task.done():
        room.turn_timer_task.cancel()
    for cid, ws in list(room.connections.items()):
        if cid in connected_users:
            connected_users[cid]["room_id"] = None
        try:
            await ws.send_text('{"type":"LEFT_ROOM_OK"}')
            await ws.send_text(json.dumps({"type": "TOAST_ALERT", "title": "ルーム解散", "body": reason}, ensure_ascii=False))
        except Exception:
            pass
    room.custom_actors.clear()
    rooms.pop(room.room_id, None)
    await broadcast_online_users()
    await broadcast_room_list()


async def remove_user_from_room(client_id: str, room: GameRoom, kicked_by_gm: bool = False):
    cancel_disconnect_timer(client_id)

    u_info = connected_users.get(client_id, {})
    leaver_name = u_info.get("name") or next(
        (h["name"] for h in room.lobby_humans if h["id"] == client_id),
        "プレイヤー",
    )

    if client_id in room.connections:
        del room.connections[client_id]
    if client_id in room.voice_peers:
        del room.voice_peers[client_id]
        await room.broadcast_voice_peers()
    room.lobby_humans = [h for h in room.lobby_humans if h["id"] != client_id]
    room.referee_ids.discard(client_id)

    was_current_turn = (
        room.phase == "PLAYING"
        and len(room.players) > 0
        and room.players[room.current_pid]["id"] == client_id
    )

    for p in room.players:
        if p["id"] == client_id and not p.get("leftRoom"):
            p["leftRoom"] = True
            p["finished"] = True
            p["isAI"] = False
            p["isGhostSub"] = False
            room.add_log(f"{p.get('origName') or p['name']} がルームを退出しました（最下位扱い）。")

    leavers = [x for x in room.players if x.get("leftRoom")]
    if leavers:
        non_leaver_count = sum(1 for x in room.players if not x.get("leftRoom"))
        for lv in leavers:
            lv["rank"] = non_leaver_count + 1

    if kicked_by_gm:
        room.add_chat("system", "システム", "", f"GM権限により {leaver_name} さんが退室させられました", is_system=True)
    else:
        room.add_chat("system", "システム", "", f"{leaver_name} さんが退室しました", is_system=True)

    if room.host_id == client_id and room.lobby_humans:
        room.host_id = room.lobby_humans[0]["id"]
        new_host_name = room.lobby_humans[0]["name"]
        try:
            new_host_rec = await db.get_or_create_user(room.host_id)
            room.host_friends_cache = set(new_host_rec.get("friends", []))
        except Exception:
            room.host_friends_cache = set()
        room.add_chat("system", "システム", "", f"{new_host_name} さんが新しいホストになりました", is_system=True)

    if client_id in connected_users:
        if connected_users[client_id].get("room_id") == room.room_id:
            connected_users[client_id]["room_id"] = None
        if connected_users[client_id].get("ws") is None:
            del connected_users[client_id]

    if not room.lobby_humans and not room.connections:
        if room.turn_timer_task and not room.turn_timer_task.done():
            room.turn_timer_task.cancel()
        room.custom_actors.clear()
        rooms.pop(room.room_id, None)
        await broadcast_online_users()
        await broadcast_room_list()
    else:
        if room.phase == "PLAYING":
            active = [x for x in room.players if not x["finished"]]
            humans_active = [x for x in active if not x["isAI"]]
            n = len(room.players)
            if (n == 1 and len(active) == 0) or (n > 1 and (len(active) <= 1 or len(humans_active) == 0)):
                room.finish_game_and_assign_ranks("=== プレイヤー退出によりゲーム終了 ===")
            elif was_current_turn:
                room.set_last_snapshot_action(f"{leaver_name}: ルーム退出")
                room.check_victory_and_advance()
                asyncio.create_task(run_ai_turns_if_needed(room))

        await room.broadcast()


async def schedule_auto_leave_after_ghost_sub(client_id: str, room_id: str):
    """ゴーストAI代打ち移行後、さらに3分間切断が続いたら部屋を自動退出させる"""
    try:
        await asyncio.sleep(AUTO_LEAVE_AFTER_GHOST_SECONDS)
        disconnect_timers.pop(client_id, None)

        room = rooms.get(room_id)
        if not room:
            u = connected_users.get(client_id)
            if u and u.get("ws") is None:
                del connected_users[client_id]
            return

        if client_id not in room.connections:
            await remove_user_from_room(client_id, room)
    except asyncio.CancelledError:
        pass


async def schedule_ghost_sub_on_disconnect(client_id: str, room_id: str):
    """1分間切断された場合、対戦中ならゴーストAI代打ちへ移行し、さらに3分間切断で退出させるタイマーをセット"""
    try:
        await asyncio.sleep(GHOST_SUBSTITUTE_SECONDS)
        disconnect_timers.pop(client_id, None)

        room = rooms.get(room_id)
        if not room:
            u = connected_users.get(client_id)
            if u and u.get("ws") is None:
                del connected_users[client_id]
            return

        if client_id not in room.connections:
            if room.phase == "PLAYING":
                switched = await room.activate_ghost_substitute(client_id)
                if switched:
                    disconnect_timers[client_id] = asyncio.create_task(
                        schedule_auto_leave_after_ghost_sub(client_id, room_id)
                    )
                else:
                    await remove_user_from_room(client_id, room)
            else:
                await remove_user_from_room(client_id, room)
    except asyncio.CancelledError:
        pass


@app.get("/")
async def index():
    static_index = STATIC_DIR / "index.html"
    if static_index.exists() and static_index.stat().st_size > 0:
        return FileResponse(static_index)
    root_index = BASE_DIR / "index.html"
    if root_index.exists() and root_index.stat().st_size > 0:
        return FileResponse(root_index)
    return PlainTextResponse("index.html が見つかりません（static/index.html を確認してください）。", status_code=404)


@app.get("/sw.js")
async def get_sw():
    p = STATIC_DIR / "sw.js"
    if not p.exists():
        p = BASE_DIR / "sw.js"
    if p.exists():
        return FileResponse(p, media_type="application/javascript")
    return PlainTextResponse("", status_code=404)


@app.get("/manifest.json")
async def get_manifest():
    p = STATIC_DIR / "manifest.json"
    if not p.exists():
        p = BASE_DIR / "manifest.json"
    if p.exists():
        return FileResponse(p, media_type="application/manifest+json")
    return PlainTextResponse("{}", status_code=404)


@app.get("/api/push/vapid-public-key")
async def get_vapid_public_key():
    return {
        "enabled": bool(WEBPUSH_ENABLED and VAPID_PUBLIC_KEY and VAPID_PRIVATE_KEY),
        "publicKey": VAPID_PUBLIC_KEY if (WEBPUSH_ENABLED and VAPID_PUBLIC_KEY and VAPID_PRIVATE_KEY) else "",
    }


APP_ICON_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 192 192">'
    '<rect width="192" height="192" rx="36" fill="#0f172a"/>'
    '<rect x="20" y="20" width="152" height="152" rx="28" fill="#1d4ed8"/>'
    '<text x="96" y="136" text-anchor="middle" font-size="112" font-weight="900" fill="#ffffff" '
    'font-family="Hiragino Kaku Gothic ProN, Yu Gothic, Meiryo, sans-serif">声</text>'
    '</svg>'
)

HEADER_BANNER_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1200 140" preserveAspectRatio="xMidYMid slice">'
    '<defs>'
    '<linearGradient id="hbBg" x1="0%" y1="0%" x2="100%" y2="100%">'
    '<stop offset="0%" stop-color="#0f172a"/>'
    '<stop offset="55%" stop-color="#1e3a8a"/>'
    '<stop offset="100%" stop-color="#312e81"/>'
    '</linearGradient>'
    '<linearGradient id="hbCard" x1="0%" y1="0%" x2="100%" y2="100%">'
    '<stop offset="0%" stop-color="#60a5fa" stop-opacity="0.22"/>'
    '<stop offset="100%" stop-color="#c084fc" stop-opacity="0.08"/>'
    '</linearGradient>'
    '</defs>'
    '<rect width="1200" height="140" fill="url(#hbBg)"/>'
    '<g transform="translate(880,-10) rotate(12)"><rect width="90" height="130" rx="10" fill="url(#hbCard)" stroke="#93c5fd" stroke-opacity="0.3" stroke-width="2"/></g>'
    '<g transform="translate(960,15) rotate(-8)"><rect width="90" height="130" rx="10" fill="url(#hbCard)" stroke="#fde047" stroke-opacity="0.28" stroke-width="2"/></g>'
    '<g transform="translate(1050,-5) rotate(16)"><rect width="90" height="130" rx="10" fill="url(#hbCard)" stroke="#f472b6" stroke-opacity="0.25" stroke-width="2"/></g>'
    '<path d="M0 105 Q180 65 360 105 T720 105 T1080 105 T1200 95" fill="none" stroke="#60a5fa" stroke-opacity="0.2" stroke-width="3"/>'
    '<path d="M0 118 Q180 85 360 118 T720 118 T1080 118 T1200 108" fill="none" stroke="#a78bfa" stroke-opacity="0.16" stroke-width="2"/>'
    '</svg>'
)


@app.get("/icon.svg")
async def get_app_icon():
    return Response(content=APP_ICON_SVG, media_type="image/svg+xml")


@app.get("/header-banner.svg")
async def get_header_banner():
    return Response(content=HEADER_BANNER_SVG, media_type="image/svg+xml")


_KOE_GLYPH_16 = [
    "................",
    ".......##.......",
    ".##############.",
    ".......##.......",
    "...##########...",
    "................",
    "..############..",
    "..##...##...##..",
    "..##...##...##..",
    "..############..",
    "..##............",
    "..##............",
    "..##............",
    ".##.............",
    ".#..............",
    "................",
]


def _make_app_icon_png(size: int) -> bytes:
    import struct
    import zlib

    def _chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack("!I", len(data)) + tag + data + struct.pack("!I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    raw_rows = bytearray()
    cx = size / 2.0
    cy = size / 2.0
    r_outer = size * 0.44
    g_start = size * 0.22
    g_span = size * 0.56
    for y in range(size):
        raw_rows.append(0)
        for x in range(size):
            dx = x - cx
            dy = y - cy
            in_circle = (dx * dx + dy * dy) <= (r_outer * r_outer)
            is_koe = False
            if in_circle and g_start <= x < g_start + g_span and g_start <= y < g_start + g_span:
                gx = int((x - g_start) / g_span * 16)
                gy = int((y - g_start) / g_span * 16)
                if 0 <= gx < 16 and 0 <= gy < 16 and _KOE_GLYPH_16[gy][gx] == "#":
                    is_koe = True
            if is_koe:
                raw_rows.extend((255, 255, 255, 255))
            elif in_circle:
                raw_rows.extend((29, 78, 216, 255))
            else:
                raw_rows.extend((15, 23, 42, 255))
    ihdr = struct.pack("!IIBBBBB", size, size, 8, 6, 0, 0, 0)
    idat = zlib.compress(bytes(raw_rows), 6)
    return b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", idat) + _chunk(b"IEND", b"")


def _make_badge_png(size: int = 96) -> bytes:
    import struct
    import zlib

    def _chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack("!I", len(data)) + tag + data + struct.pack("!I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    raw_rows = bytearray()
    g_start = size * 0.14
    g_span = size * 0.72
    for y in range(size):
        raw_rows.append(0)
        for x in range(size):
            is_koe = False
            if g_start <= x < g_start + g_span and g_start <= y < g_start + g_span:
                gx = int((x - g_start) / g_span * 16)
                gy = int((y - g_start) / g_span * 16)
                if 0 <= gx < 16 and 0 <= gy < 16 and _KOE_GLYPH_16[gy][gx] == "#":
                    is_koe = True
            if is_koe:
                raw_rows.extend((255, 255, 255, 255))
            else:
                raw_rows.extend((0, 0, 0, 0))
    ihdr = struct.pack("!IIBBBBB", size, size, 8, 6, 0, 0, 0)
    idat = zlib.compress(bytes(raw_rows), 6)
    return b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", idat) + _chunk(b"IEND", b"")


ICON_192_PNG = _make_app_icon_png(192)
ICON_512_PNG = _make_app_icon_png(512)
BADGE_96_PNG = _make_badge_png(96)


@app.get("/badge-96.png")
async def get_badge_icon_96():
    return Response(content=BADGE_96_PNG, media_type="image/png")


@app.get("/icon-192.png")
async def get_app_icon_192():
    return Response(content=ICON_192_PNG, media_type="image/png")


@app.get("/icon-512.png")
async def get_app_icon_512():
    return Response(content=ICON_512_PNG, media_type="image/png")


@app.get("/api/ad-video/{ad_id}")
async def stream_ad_video(ad_id: str, request: Request):
    ads = await db.get_anime_ads()
    target = next((a for a in ads if a.get("adId") == ad_id), None)
    if not target:
        return PlainTextResponse("Not Found", status_code=404)
    v_url = str(target.get("videoUrl") or "").strip()
    if not v_url or ".m3u8" in v_url.lower():
        # Attempt re-extraction if missing or m3u8
        t_url = str(target.get("tweetUrl") or "")
        m = X_STATUS_URL_RE.match(t_url)
        if m:
            media_info = await asyncio.to_thread(_fetch_tweet_media_sync, m.group(1), m.group(2))
            if media_info.get("videoUrl") and ".m3u8" not in media_info["videoUrl"].lower():
                v_url = media_info["videoUrl"]
                target["videoUrl"] = v_url
                if media_info.get("imageUrl"):
                    target["imageUrl"] = media_info["imageUrl"]
                await db.save_anime_ads(ads)
    if not v_url or ".m3u8" in v_url.lower():
        return PlainTextResponse("No playable MP4 video", status_code=404)

    req_headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Referer": "https://x.com/",
    }
    range_hdr = request.headers.get("range")
    if range_hdr:
        req_headers["Range"] = range_hdr

    try:
        upstream_req = urllib.request.Request(v_url, headers=req_headers)
        upstream_resp = await asyncio.to_thread(urllib.request.urlopen, upstream_req, timeout=15)
    except urllib.error.HTTPError as he:
        return PlainTextResponse(f"Upstream error {he.code}", status_code=he.code)
    except Exception:
        return PlainTextResponse("Upstream fetch failed", status_code=502)

    status_code = getattr(upstream_resp, "status", 200)
    resp_headers = {
        "Accept-Ranges": "bytes",
        "Cache-Control": "public, max-age=1800",
    }
    for h_key in ("Content-Type", "Content-Length", "Content-Range"):
        val = upstream_resp.headers.get(h_key)
        if val:
            resp_headers[h_key] = val
    if "Content-Type" not in resp_headers:
        resp_headers["Content-Type"] = "video/mp4"

    def _iter_chunks():
        try:
            while True:
                chunk = upstream_resp.read(65536)
                if not chunk:
                    break
                yield chunk
        finally:
            try:
                upstream_resp.close()
            except Exception:
                pass

    return StreamingResponse(_iter_chunks(), status_code=status_code, headers=resp_headers)


@app.get("/api/meta")
async def get_meta():
    return Response(content=META_JSON_BYTES, media_type="application/json")


@app.post("/api/deck-share")
async def create_deck_share(req: Request):
    try:
        body = await req.json()
    except Exception:
        return JSONResponse({"error": "Invalid JSON"}, status_code=400)
    raw_actors = body.get("a") if isinstance(body, dict) else None
    raw_customs = body.get("c") if isinstance(body, dict) else []
    if not isinstance(raw_actors, list):
        return JSONResponse({"error": "a (actors list) is required"}, status_code=400)
    actors = [str(x).strip() for x in raw_actors if str(x).strip()]
    customs = [str(x).strip() for x in (raw_customs or []) if str(x).strip()] if isinstance(raw_customs, list) else []
    if len(actors) < 4:
        return JSONResponse({"error": "4枚以上のカードが必要です"}, status_code=400)
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    code = ""
    for _ in range(10):
        cand = "VADECK-" + "".join(random.choice(alphabet) for _ in range(6))
        existing = await db.get_system_kv(f"deck_share:{cand}")
        if not existing:
            code = cand
            break
    if not code:
        code = "VADECK-" + str(int(time.time()))[-6:]
    await db.set_system_kv(
        f"deck_share:{code}",
        json.dumps({"a": actors, "c": customs, "ts": int(time.time())}, ensure_ascii=False),
    )
    return JSONResponse({"code": code, "count": len(actors)})


@app.get("/api/deck-share/{code}")
async def get_deck_share(code: str):
    clean = str(code or "").strip().upper()
    if not clean.startswith("VADECK-"):
        clean = "VADECK-" + clean
    raw = await db.get_system_kv(f"deck_share:{clean}")
    if not raw:
        return JSONResponse({"error": "デッキ共有コードが見つかりませんでした"}, status_code=404)
    try:
        data = json.loads(raw)
        return JSONResponse({"a": data.get("a", []), "c": data.get("c", [])})
    except Exception:
        return JSONResponse({"error": "データの読み込みに失敗しました"}, status_code=500)


@app.websocket("/ws")
async def websocket_endpoint(ws: WebSocket):
    global maintenance_mode, double_points_mode, global_turn_time_limit, point_multiplier, point_event_label, point_event_expires_at, ads_paused, ads_auto_paused
    await ws.accept()
    client_id = ""
    is_gm_session = False
    current_room: Optional[GameRoom] = None

    try:
        while True:
            raw = await ws.receive_text()
            try:
                data = json.loads(raw)
            except json.JSONDecodeError:
                continue

            try:
                action = data.get("action")

                if action == "PING":
                    if client_id and client_id in connected_users:
                        connected_users[client_id]["last_ping_ts"] = time.time()
                    await ws.send_text('{"type":"PONG"}')
                    continue

                if action == "SET_NOTIFY_PREF":
                    if client_id:
                        enabled = bool(data.get("enabled", False))
                        u_rec = await db.get_or_create_user(client_id)
                        priv = dict(u_rec.get("privacy") or {})
                        priv["notify_enabled"] = enabled
                        u_rec["privacy"] = priv
                        await db.save_user(u_rec)
                    continue

                if action == "SAVE_PUSH_SUBSCRIPTION":
                    if client_id:
                        sub = data.get("subscription")
                        if isinstance(sub, dict) and sub.get("endpoint"):
                            await db.save_push_subscription(client_id, sub)
                    continue

                if action == "REMOVE_PUSH_SUBSCRIPTION":
                    if client_id:
                        ep = str(data.get("endpoint", "")).strip()
                        await db.remove_push_subscription(client_id, ep)
                    continue

                if action == "REGISTER_USER":
                    incoming_id = str(data.get("clientId", "")).strip()
                    if not incoming_id:
                        continue
                    client_id = incoming_id
                    cancel_disconnect_timer(client_id)

                    name = data.get("playerName", "").strip() or f"プレイヤー_{client_id[-4:]}"
                    avatar = data.get("avatar", "")[:35000]
                    is_first_login = bool(data.get("isFirstLogin", False))
                    gm_key_attempt = str(data.get("gmKey", "")).strip()

                    if check_gm_credentials(client_id, gm_key_attempt):
                        is_gm_session = True
                        try:
                            await db.register_gm_id(client_id)
                        except Exception as ex:
                            print(f"[LoginPush] register_gm_id ERROR cid={client_id}: {ex}", flush=True)

                    user_rec = await db.get_or_create_user(client_id, name, record_login=is_first_login)

                    if user_rec.get("is_banned") and not is_gm_session:
                        await ws.send_text(
                            json.dumps(
                                {
                                    "type": "BANNED_LOCKOUT",
                                    "message": "このアカウントは管理者によりアクセス制限（BAN）されています。",
                                },
                                ensure_ascii=False,
                            )
                        )
                        continue

                    if avatar and avatar != user_rec.get("avatar"):
                        user_rec["avatar"] = avatar
                        await db.save_user(user_rec)
                    elif not avatar and user_rec.get("avatar"):
                        avatar = user_rec["avatar"]

                    existing = connected_users.get(client_id)
                    room_id = existing.get("room_id") if existing else None
                    if room_id and room_id not in rooms:
                        room_id = None

                    my_friends_list = list(user_rec.get("friends", []))

                    connected_users[client_id] = {
                        "id": client_id,
                        "name": user_rec.get("name") or name,
                        "avatar": avatar,
                        "equipped_title": user_rec.get("equipped_title", ""),
                        "equipped_color": user_rec.get("equipped_color", "gold"),
                        "bio": user_rec.get("bio", ""),
                        "friends": my_friends_list,
                        "is_muted": bool(user_rec.get("is_muted", False)),
                        "is_banned": bool(user_rec.get("is_banned", False)),
                        "ws": ws,
                        "room_id": room_id,
                        "is_gm": is_gm_session,
                        "last_ping_ts": time.time(),
                    }
                    await broadcast_online_users()

                    try:
                        await ensure_daily_pickup_actors(db.today_jst_date())
                    except Exception as e:
                        print(f"daily pickup error: {e}")
                    friends_data = await build_friends_detail_list(user_rec)
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "MY_PROFILE_DATA",
                                "profile": build_public_profile_payload(user_rec, client_id, is_gm_session),
                                "friendsData": friends_data,
                                "isGM": is_gm_session,
                            },
                            ensure_ascii=False,
                        )
                    )

                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "SYSTEM_STATUS_UPDATE",
                                "maintenanceMode": maintenance_mode,
                                "doublePointsMode": double_points_mode,
                                "turnTimeLimit": global_turn_time_limit,
                                "pointMultiplier": get_effective_point_multiplier(),
                                "pointEventLabel": point_event_label if get_effective_point_multiplier() > 1.0 else "",
                                "pointEventExpiresAt": point_event_expires_at,
                                "rawPointMultiplier": point_multiplier,
                                "adsPaused": bool(ads_paused or ads_auto_paused),
                                "adsManualPaused": bool(ads_paused),
                                "adsAutoPaused": bool(ads_auto_paused),
                            },
                            ensure_ascii=False,
                        )
                    )
                    await ws.send_text(
                        json.dumps(
                            {"type": "GLOBAL_CHAT_UPDATE", "chatMessages": await db.get_chat_for_user(client_id, is_gm=is_gm_session)},
                            ensure_ascii=False,
                        )
                    )
                    visible_rooms = get_room_list_data(viewer_id=client_id, is_gm=is_gm_session, viewer_friends=set(my_friends_list))
                    await ws.send_text(
                        json.dumps({"type": "ROOM_LIST", "rooms": visible_rooms}, ensure_ascii=False)
                    )
                    active_events = await db.get_active_ghost_events()
                    await ws.send_text(
                        json.dumps({"type": "GHOST_EVENTS_UPDATE", "events": active_events}, ensure_ascii=False)
                    )
                    featured_decks = await db.get_featured_decks()
                    await ws.send_text(
                        json.dumps({"type": "FEATURED_DECKS_UPDATE", "decks": featured_decks}, ensure_ascii=False)
                    )
                    active_ads = await db.get_anime_ads()
                    await ws.send_text(
                        json.dumps({"type": "ANIME_ADS_UPDATE", "ads": active_ads}, ensure_ascii=False)
                    )

                    if room_id and room_id in rooms:
                        r = rooms[room_id]
                        r.connections[client_id] = ws
                        current_room = r
                        resolved_name = user_rec.get("name") or name
                        r.restore_human_from_ghost_substitute(client_id, resolved_name)
                        for h in r.lobby_humans:
                            if h["id"] == client_id:
                                h["name"] = resolved_name
                                h["avatar"] = avatar
                                h["equippedTitle"] = user_rec.get("equipped_title", "")
                                h["equippedColor"] = user_rec.get("equipped_color", "gold")
                        await r.broadcast()
                    await broadcast_online_users()
                    now_login_ts = time.time()
                    prev_notify_ts = last_friend_login_notify_ts.get(client_id, 0.0)
                    was_online = bool(existing and existing.get("ws") is not None)
                    cooldown_ok = (now_login_ts - prev_notify_ts >= 5.0)
                    print(
                        f"[LoginCheck] cid={client_id} name={user_rec.get('name') or name} "
                        f"is_gm={is_gm_session} first={is_first_login} was_online={was_online} "
                        f"cooldown_ok={cooldown_ok} friends={my_friends_list}",
                        flush=True,
                    )
                    if (is_first_login or not was_online) and cooldown_ok:
                        last_friend_login_notify_ts[client_id] = now_login_ts
                        await notify_friends_user_login(client_id, user_rec.get("name") or name, avatar, my_friends_list)
                    continue

                if action == "UPDATE_PROFILE":
                    if not client_id:
                        client_id = str(data.get("clientId", "")).strip()
                    name = data.get("playerName", "").strip() or f"プレイヤー_{client_id[-4:]}"
                    user_rec = await db.get_or_create_user(client_id, name)

                    user_rec["name"] = name
                    if "avatar" in data:
                        user_rec["avatar"] = str(data.get("avatar", "") or "")[:35000]
                    avatar = user_rec.get("avatar", "")
                    if "headerImage" in data:
                        user_rec.setdefault("stats", {})["header_image"] = str(data.get("headerImage", "") or "")[:65000]
                    if "bio" in data:
                        user_rec["bio"] = str(data.get("bio", "")).strip()[:120]
                    if "privacy" in data and isinstance(data["privacy"], dict):
                        user_rec["privacy"] = {
                            "show_stats": bool(data["privacy"].get("show_stats", True)),
                            "show_animes": bool(data["privacy"].get("show_animes", True)),
                            "show_actors": bool(data["privacy"].get("show_actors", True)),
                        }
                    if "equippedTitles" in data and isinstance(data["equippedTitles"], list):
                        user_rec["equipped_titles"] = data["equippedTitles"]
                        user_rec["equipped_title"] = ""
                    elif "equippedTitle" in data:
                        req_title = str(data.get("equippedTitle", "")).strip()
                        if req_title == "":
                            user_rec["equipped_titles"] = []
                            user_rec["equipped_title"] = ""
                        else:
                            user_rec["equipped_titles"] = [req_title]
                            user_rec["equipped_title"] = req_title

                    await db.save_user(user_rec)

                    if client_id in connected_users:
                        connected_users[client_id]["name"] = name
                        connected_users[client_id]["avatar"] = avatar
                        connected_users[client_id]["bio"] = user_rec["bio"]
                        connected_users[client_id]["equipped_title"] = user_rec["equipped_title"]
                        connected_users[client_id]["equipped_color"] = user_rec.get("equipped_color", "gold")

                    friends_data = await build_friends_detail_list(user_rec)
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "MY_PROFILE_DATA",
                                "profile": build_public_profile_payload(user_rec, client_id, is_gm_session),
                                "friendsData": friends_data,
                                "isGM": is_gm_session,
                            },
                            ensure_ascii=False,
                        )
                    )

                    if current_room:
                        for h in current_room.lobby_humans:
                            if h["id"] == client_id:
                                h["name"] = name
                                h["avatar"] = avatar
                                h["equippedTitle"] = user_rec["equipped_title"]
                                h["equippedColor"] = user_rec.get("equipped_color", "gold")
                        for p in current_room.players:
                            if p["id"] == client_id:
                                p["name"] = name
                                p["origName"] = name
                                p["avatar"] = avatar
                                p["equippedTitle"] = user_rec["equipped_title"]
                                p["equippedColor"] = user_rec.get("equipped_color", "gold")
                        await current_room.broadcast()
                    else:
                        await broadcast_online_users()
                        await broadcast_room_list()
                    continue

                if action == "SAVE_FAVORITE_DECK":
                    name_d = str(data.get("title", "")).strip()[:30]
                    code_d = str(data.get("deckCode", "")).strip()
                    if not name_d or not code_d:
                        continue
                    user_rec = await db.get_or_create_user(client_id)
                    favs = user_rec.get("favorite_decks", [])
                    did = f"fav_{''.join(random.choices(string.ascii_lowercase + string.digits, k=6))}"
                    favs.insert(0, {"deckId": did, "title": name_d, "deckCode": code_d})
                    user_rec["favorite_decks"] = favs[: db.get_max_favorite_decks(user_rec)]
                    await db.save_user(user_rec)
                    friends_data = await build_friends_detail_list(user_rec)
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "MY_PROFILE_DATA",
                                "profile": build_public_profile_payload(user_rec, client_id, is_gm_session),
                                "friendsData": friends_data,
                                "isGM": is_gm_session,
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "DELETE_FAVORITE_DECK":
                    did = str(data.get("deckId", "")).strip()
                    user_rec = await db.get_or_create_user(client_id)
                    user_rec["favorite_decks"] = [
                        d for d in user_rec.get("favorite_decks", []) if d.get("deckId") != did
                    ]
                    await db.save_user(user_rec)
                    friends_data = await build_friends_detail_list(user_rec)
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "MY_PROFILE_DATA",
                                "profile": build_public_profile_payload(user_rec, client_id, is_gm_session),
                                "friendsData": friends_data,
                                "isGM": is_gm_session,
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "FRIEND_ACTION":
                    target_id = str(data.get("targetClientId", "")).strip()
                    op = str(data.get("op", "")).strip()
                    ok, msg_txt = await db.handle_friend_action(client_id, target_id, op)
                    my_rec = await db.get_or_create_user(client_id)
                    if client_id in connected_users:
                        connected_users[client_id]["friends"] = list(my_rec.get("friends", []))
                    for r in rooms.values():
                        if r.host_id == client_id:
                            r.host_friends_cache = set(my_rec.get("friends", []))
                    my_fdata = await build_friends_detail_list(my_rec)
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "MY_PROFILE_DATA",
                                "profile": build_public_profile_payload(my_rec, client_id, is_gm_session),
                                "friendsData": my_fdata,
                                "isGM": is_gm_session,
                            },
                            ensure_ascii=False,
                        )
                    )
                    await ws.send_text(
                        json.dumps(
                            {"type": "TOAST_ALERT", "title": "フレンド", "body": msg_txt},
                            ensure_ascii=False,
                        )
                    )
                    await broadcast_room_list()
                    if target_id:
                        try:
                            ot_rec = await db.get_or_create_user(target_id)
                            ot_friends = list(ot_rec.get("friends", []))
                            if target_id in connected_users:
                                connected_users[target_id]["friends"] = ot_friends
                            for r in rooms.values():
                                if r.host_id == target_id:
                                    r.host_friends_cache = set(ot_friends)
                            if target_id in connected_users and connected_users[target_id].get("ws"):
                                ot_fdata = await build_friends_detail_list(ot_rec)
                                await connected_users[target_id]["ws"].send_text(
                                    json.dumps(
                                        {
                                            "type": "MY_PROFILE_DATA",
                                            "profile": build_public_profile_payload(ot_rec, target_id, connected_users[target_id].get("is_gm", False)),
                                            "friendsData": ot_fdata,
                                            "isGM": connected_users[target_id].get("is_gm", False),
                                        },
                                        ensure_ascii=False,
                                    )
                                )
                        except Exception:
                            pass
                    await broadcast_room_list()
                    continue

                if action == "GET_USER_PROFILE":
                    target_id = str(data.get("targetClientId", "")).strip()
                    if not target_id:
                        continue
                    target_rec = await db.get_or_create_user(target_id)
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "USER_PROFILE_MODAL",
                                "profile": build_public_profile_payload(target_rec, client_id, is_gm_session),
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "GET_CANDIDATE_USERS" and is_gm_session:
                    users_list = await db.list_all_users_summary()
                    await ws.send_text(
                        json.dumps(
                            {"type": "CANDIDATE_USERS_LIST", "users": users_list},
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "SET_TRANSFER_CODE":
                    new_code = str(data.get("code", "")).strip()
                    if check_gm_credentials(client_id, new_code):
                        is_gm_session = True
                        if client_id in connected_users:
                            connected_users[client_id]["is_gm"] = True
                            asyncio.create_task(db.register_gm_id(client_id))
                        await ws.send_text(json.dumps({"type": "GM_VERIFIED", "ok": True}, ensure_ascii=False))
                        await broadcast_global_chat()
                        await broadcast_room_list()
                        if current_room:
                            await current_room.broadcast()
                        continue

                    ok, msg_txt = await db.set_transfer_code(client_id, new_code)
                    user_rec = await db.get_or_create_user(client_id)
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "TRANSFER_RESULT",
                                "ok": ok,
                                "message": msg_txt,
                                "profile": build_public_profile_payload(user_rec, client_id, is_gm_session),
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "RECOVER_BY_TRANSFER_CODE":
                    target_id = str(data.get("targetId", "")).strip()
                    code = str(data.get("code", "")).strip()
                    found = await db.find_user_by_id_and_code(target_id, code)
                    if not found:
                        await ws.send_text(
                            json.dumps(
                                {
                                    "type": "TRANSFER_RESULT",
                                    "ok": False,
                                    "message": "入力されたIDと引き継ぎコードの組み合わせが見つかりません。",
                                },
                                ensure_ascii=False,
                            )
                        )
                    else:
                        await ws.send_text(
                            json.dumps(
                                {
                                    "type": "RECOVER_SUCCESS",
                                    "newClientId": found["client_id"],
                                    "name": found["name"],
                                    "profile": build_public_profile_payload(found, found["client_id"], is_gm_session),
                                },
                                ensure_ascii=False,
                            )
                        )
                    continue

                if action == "LIKE_LOG" and current_room:
                    if not client_id:
                        continue
                    lid = str(data.get("logId", "")).strip()
                    if not lid:
                        continue
                    target_log = next((item for item in current_room.logs if item.get("logId") == lid), None)
                    if not target_log:
                        continue
                    actor_id = str(target_log.get("actorId", "")).strip()
                    if not actor_id or actor_id.startswith("ai_") or actor_id == client_id:
                        continue
                    likes_list = target_log.setdefault("likes", [])
                    if client_id in likes_list:
                        continue
                    max_likes = 50 if current_room.settings.get("endlessMode", False) else 10
                    used_likes = current_room.match_like_counts.get(client_id, 0)
                    if used_likes >= max_likes:
                        await ws.send_text(
                            json.dumps(
                                {
                                    "type": "TOAST_ALERT",
                                    "title": "いいね上限",
                                    "body": f"この試合のいいね上限（{max_likes}回）に達しています。",
                                },
                                ensure_ascii=False,
                            )
                        )
                        continue

                    likes_list.append(client_id)
                    current_room.match_like_counts[client_id] = used_likes + 1

                    liker_rec = await db.get_or_create_user(client_id)
                    liker_name = liker_rec.get("name") or "プレイヤー"
                    liker_avatar = liker_rec.get("avatar", "")
                    liker_rec["stats"]["likes_given"] = liker_rec["stats"].get("likes_given", 0) + 1
                    db.evaluate_auto_titles(liker_rec)
                    await db.save_user(liker_rec)

                    target_rec = await db.get_or_create_user(actor_id)
                    target_rec["stats"]["likes_received"] = target_rec["stats"].get("likes_received", 0) + 1
                    db.evaluate_auto_titles(target_rec)
                    await db.save_user(target_rec)

                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "MY_PROFILE_DATA",
                                "profile": build_public_profile_payload(liker_rec, client_id, is_gm_session),
                                "friendsData": await build_friends_detail_list(liker_rec),
                                "isGM": is_gm_session,
                            },
                            ensure_ascii=False,
                        )
                    )

                    target_u = connected_users.get(actor_id)
                    if target_u and target_u.get("ws"):
                        try:
                            await target_u["ws"].send_text(
                                json.dumps(
                                    {
                                        "type": "LIKE_NOTIFY",
                                        "fromClientId": client_id,
                                        "fromName": liker_name,
                                        "avatar": liker_avatar,
                                        "logText": target_log.get("text", ""),
                                    },
                                    ensure_ascii=False,
                                )
                            )
                            await target_u["ws"].send_text(
                                json.dumps(
                                    {
                                        "type": "MY_PROFILE_DATA",
                                        "profile": build_public_profile_payload(
                                            target_rec, actor_id, bool(target_u.get("is_gm", False))
                                        ),
                                        "friendsData": await build_friends_detail_list(target_rec),
                                        "isGM": bool(target_u.get("is_gm", False)),
                                    },
                                    ensure_ascii=False,
                                )
                            )
                        except Exception:
                            pass

                    asyncio.create_task(
                        send_web_push_to_users(
                            [actor_id],
                            title="プレイにいいねされました",
                            body=f"{liker_name} さんがあなたのログにいいねしました",
                            tag=f"like-{lid}",
                            url="/",
                        )
                    )
                    await current_room.broadcast()
                    continue

                if action == "CHAT_REACTION":
                    if not client_id:
                        continue
                    mid = str(data.get("msgId", "")).strip()
                    emoji = str(data.get("emoji", "")).strip()
                    is_global = bool(data.get("isGlobal", False))
                    if not mid or not emoji:
                        continue
                    if emoji not in ALLOWED_CHAT_REACTIONS:
                        if emoji not in ALL_SHOP_REACTION_EMOJIS:
                            continue
                        u_rec_r = await db.get_or_create_user(client_id)
                        unlocked_r = set(u_rec_r.get("stats", {}).get("unlocked_reactions", []) or [])
                        if emoji not in unlocked_r:
                            if not is_global and current_room:
                                existing_m = next((m for m in current_room.chat_messages if m.get("msgId") == mid), None)
                                if not existing_m or emoji not in (existing_m.get("reactions") or {}):
                                    continue
                            elif is_global:
                                g_msgs = await db.get_chat_for_user(client_id, is_gm=is_gm_session)
                                existing_m = next((m for m in g_msgs if m.get("msgId") == mid), None)
                                if not existing_m or emoji not in (existing_m.get("reactions") or {}):
                                    continue
                    if is_global:
                        rx_uname = (connected_users.get(client_id, {}) or {}).get("name") or "プレイヤー"
                        ok_rx = await db.toggle_chat_msg_reaction(mid, client_id, rx_uname, emoji)
                        if ok_rx:
                            await broadcast_global_chat()
                    elif current_room:
                        target_msg = next((m for m in current_room.chat_messages if m.get("msgId") == mid), None)
                        if target_msg and not target_msg.get("isSystem"):
                            reacts = target_msg.setdefault("reactions", {})
                            users_arr = reacts.setdefault(emoji, [])
                            r_names = target_msg.setdefault("reactionNames", {})
                            rx_uname = (connected_users.get(client_id, {}) or {}).get("name") or "プレイヤー"
                            if client_id in users_arr:
                                users_arr.remove(client_id)
                                if not users_arr:
                                    reacts.pop(emoji, None)
                                still_used = any(client_id in arr for arr in reacts.values())
                                if not still_used:
                                    r_names.pop(client_id, None)
                            else:
                                users_arr.append(client_id)
                                r_names[client_id] = rx_uname
                            await current_room.broadcast_chat_only()
                    continue

                # ========== 通話機能（WebRTC シグナリング & 参加状態同期） ==========
                if action == "VOICE_STATE" and current_room:
                    joined = bool(data.get("joined", False))
                    muted = bool(data.get("muted", False))
                    u_info = connected_users.get(client_id, {})
                    v_name = u_info.get("name") or data.get("playerName") or "プレイヤー"
                    v_avatar = u_info.get("avatar") or ""
                    if is_gm_session and data.get("stealth"):
                        if joined:
                            current_room.stealth_voice_ids.add(client_id)
                        else:
                            current_room.stealth_voice_ids.discard(client_id)
                        continue
                    was_in_voice = client_id in current_room.voice_peers
                    if joined:
                        current_room.voice_peers[client_id] = {
                            "id": client_id,
                            "name": v_name,
                            "avatar": v_avatar,
                            "muted": muted,
                        }
                        if not was_in_voice:
                            asyncio.create_task(db.save_voice_call_log(current_room.room_id, current_room.room_name, client_id, v_name, "JOIN"))
                    else:
                        current_room.voice_peers.pop(client_id, None)
                        if was_in_voice:
                            asyncio.create_task(db.save_voice_call_log(current_room.room_id, current_room.room_name, client_id, v_name, "LEAVE"))
                    await current_room.broadcast_voice_peers()
                    continue

                if action == "VOICE_SIGNAL" and current_room:
                    target_id = str(data.get("targetClientId", "")).strip()
                    sig_data = data.get("signal")
                    is_stealth_sig = bool(data.get("stealth", False))
                    target_ws = current_room.connections.get(target_id)
                    if not target_ws and is_stealth_sig:
                        target_ws = current_room.stealth_gm_connections.get(target_id)
                    if target_id and sig_data and target_ws:
                        try:
                            await target_ws.send_text(
                                json.dumps(
                                    {
                                        "type": "VOICE_SIGNAL",
                                        "fromClientId": client_id,
                                        "signal": sig_data,
                                        "stealth": is_stealth_sig,
                                        "roomId": current_room.room_id,
                                    },
                                    ensure_ascii=False,
                                )
                            )
                        except Exception:
                            pass
                    continue

                # ========== GM専用コマンド群 ==========
                if action == "GM_GRANT_TITLE" and is_gm_session:
                    target_id = str(data.get("targetClientId", "")).strip()
                    label = str(data.get("label", "")).strip()[:24]
                    color = str(data.get("color", "gold")).strip()
                    if not target_id or not label:
                        continue
                    target_rec = await db.get_or_create_user(target_id)
                    tid = f"gm_{''.join(random.choices(string.ascii_lowercase + string.digits, k=6))}"
                    target_rec["titles"].append({
                        "id": tid,
                        "label": label,
                        "category": "gm",
                        "color": color,
                    })
                    if not target_rec.get("equipped_titles"):
                        target_rec["equipped_titles"] = [{"label": label, "color": color}]
                        target_rec["equipped_title"] = label
                        target_rec["equipped_color"] = color
                    await db.save_user(target_rec)

                    if target_id in connected_users:
                        connected_users[target_id]["equipped_title"] = target_rec["equipped_title"]
                        connected_users[target_id]["equipped_color"] = target_rec.get("equipped_color", "gold")
                        t_ws = connected_users[target_id].get("ws")
                        if t_ws:
                            try:
                                t_fdata = await build_friends_detail_list(target_rec)
                                await t_ws.send_text(
                                    json.dumps(
                                        {
                                            "type": "MY_PROFILE_DATA",
                                            "profile": build_public_profile_payload(target_rec, target_id, connected_users[target_id].get("is_gm", False)),
                                            "friendsData": t_fdata,
                                            "isGM": connected_users[target_id].get("is_gm", False),
                                        },
                                        ensure_ascii=False,
                                    )
                                )
                            except Exception:
                                pass
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "USER_PROFILE_MODAL",
                                "profile": build_public_profile_payload(target_rec, client_id, is_gm_session),
                            },
                            ensure_ascii=False,
                        )
                    )
                    await broadcast_online_users()
                    continue

                if action == "GM_REVOKE_TITLE" and is_gm_session:
                    target_id = str(data.get("targetClientId", "")).strip()
                    title_id = str(data.get("titleId", "")).strip()
                    if not target_id or not title_id:
                        continue
                    target_rec = await db.get_or_create_user(target_id)
                    removed_labels = {t.get("label", "") for t in target_rec.get("titles", []) if t.get("id") == title_id}
                    target_rec["titles"] = [t for t in target_rec.get("titles", []) if t.get("id") != title_id]
                    if removed_labels:
                        eq_list = [e for e in target_rec.get("equipped_titles", []) if e.get("label") not in removed_labels]
                        target_rec["equipped_titles"] = eq_list
                        if eq_list:
                            target_rec["equipped_title"] = eq_list[0].get("label", "")
                            target_rec["equipped_color"] = eq_list[0].get("color", "gold")
                        else:
                            target_rec["equipped_title"] = ""
                            target_rec["equipped_color"] = "gold"
                    await db.save_user(target_rec)

                    if target_id in connected_users:
                        connected_users[target_id]["equipped_title"] = target_rec["equipped_title"]
                        connected_users[target_id]["equipped_color"] = target_rec.get("equipped_color", "gold")
                        t_ws = connected_users[target_id].get("ws")
                        if t_ws:
                            try:
                                t_fdata = await build_friends_detail_list(target_rec)
                                await t_ws.send_text(
                                    json.dumps(
                                        {
                                            "type": "MY_PROFILE_DATA",
                                            "profile": build_public_profile_payload(target_rec, target_id, connected_users[target_id].get("is_gm", False)),
                                            "friendsData": t_fdata,
                                            "isGM": connected_users[target_id].get("is_gm", False),
                                        },
                                        ensure_ascii=False,
                                    )
                                )
                            except Exception:
                                pass
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "USER_PROFILE_MODAL",
                                "profile": build_public_profile_payload(target_rec, client_id, is_gm_session),
                            },
                            ensure_ascii=False,
                        )
                    )
                    await broadcast_online_users()
                    continue

                if action == "GM_ADJUST_ANIME_COUNT" and is_gm_session:
                    target_id = str(data.get("targetClientId", "")).strip()
                    anime_name = str(data.get("animeName", "")).strip()[:100]
                    if not target_id or not anime_name:
                        continue
                    target_rec = await db.get_or_create_user(target_id)
                    st = target_rec.setdefault("stats", {})
                    ac = st.setdefault("anime_counts", {})
                    cur_val = int(ac.get(anime_name, 0))
                    if data.get("setCount") is not None:
                        new_val = max(0, int(data.get("setCount", 0)))
                    else:
                        delta = int(data.get("delta", 0))
                        new_val = max(0, cur_val + delta)
                    if new_val <= 0:
                        ac.pop(anime_name, None)
                    else:
                        ac[anime_name] = new_val
                    db.evaluate_auto_titles(target_rec)
                    await db.save_user(target_rec)

                    if target_id in connected_users:
                        t_ws = connected_users[target_id].get("ws")
                        if t_ws:
                            try:
                                t_fdata = await build_friends_detail_list(target_rec)
                                await t_ws.send_text(
                                    json.dumps(
                                        {
                                            "type": "MY_PROFILE_DATA",
                                            "profile": build_public_profile_payload(target_rec, target_id, connected_users[target_id].get("is_gm", False)),
                                            "friendsData": t_fdata,
                                            "isGM": connected_users[target_id].get("is_gm", False),
                                        },
                                        ensure_ascii=False,
                                    )
                                )
                            except Exception:
                                pass
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "USER_PROFILE_MODAL",
                                "profile": build_public_profile_payload(target_rec, client_id, is_gm_session),
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "TEST_PUSH" and client_id:
                    res = await send_web_push_to_users(
                        [client_id],
                        title="テスト通知",
                        body="スマホのプッシュ通知は正常に動作しています！",
                        tag=f"test-push-{int(time.time())}",
                        url="/",
                        force_show=True,
                    )
                    await ws.send_text(json.dumps({"type": "TEST_PUSH_RESULT", **res}, ensure_ascii=False))
                    continue

                if action == "GM_ADJUST_POINTS" and is_gm_session:
                    target_id = str(data.get("targetClientId", "")).strip()
                    try:
                        delta_pt = int(data.get("delta", 0))
                    except Exception:
                        delta_pt = 0
                    reason_txt = str(data.get("reason", "")).strip()[:60]
                    if target_id and delta_pt != 0 and await db.user_exists(target_id):
                        target_rec = await db.get_or_create_user(target_id)
                        st = target_rec.setdefault("stats", {})
                        cur_pt = int(st.get("points", 0) or 0)
                        new_pt = max(0, cur_pt + delta_pt)
                        st["points"] = new_pt
                        await db.save_user(target_rec)
                        if target_id in connected_users:
                            t_ws = connected_users[target_id].get("ws")
                            if t_ws:
                                try:
                                    t_friends = await build_friends_detail_list(target_rec)
                                    await t_ws.send_text(json.dumps({
                                        "type": "MY_PROFILE_DATA",
                                        "profile": build_public_profile_payload(target_rec, target_id, connected_users[target_id].get("is_gm", False)),
                                        "friendsData": t_friends,
                                        "isGM": connected_users[target_id].get("is_gm", False),
                                    }, ensure_ascii=False))
                                    sign = f"+{delta_pt}" if delta_pt > 0 else f"{delta_pt}"
                                    note = f"（{reason_txt}）" if reason_txt else ""
                                    await t_ws.send_text(json.dumps({
                                        "type": "SHOP_RESULT",
                                        "ok": True,
                                        "message": f"GMによりポイントが調整されました: {sign}pt{note}（現在 {new_pt}pt）",
                                    }, ensure_ascii=False))
                                except Exception:
                                    pass
                        target_friends = await build_friends_detail_list(target_rec)
                        await ws.send_text(json.dumps({
                            "type": "PROFILE_DATA",
                            "profile": build_public_profile_payload(target_rec, client_id, is_gm_session),
                            "friendsData": target_friends,
                        }, ensure_ascii=False))
                        sign = f"+{delta_pt}" if delta_pt > 0 else f"{delta_pt}"
                        await ws.send_text(json.dumps({
                            "type": "GM_ACTION_RESULT",
                            "ok": True,
                            "message": f"{target_rec.get('name', target_id)} のポイントを {sign}pt 調整しました（現在 {new_pt}pt）。",
                        }, ensure_ascii=False))
                    continue

                if action == "GM_DELETE_ANIME_AD" and is_gm_session:
                    ad_id = str(data.get("adId", "")).strip()
                    if ad_id:
                        ads = await db.get_anime_ads()
                        deleted_ads = [a for a in ads if a.get("adId") == ad_id]
                        new_ads = [a for a in ads if a.get("adId") != ad_id]
                        if deleted_ads:
                            for da in deleted_ads:
                                await db.record_anime_ad_history(da, status="gm_deleted", ended_at=db.now_jst_full())
                            await db.save_anime_ads(new_ads)
                            await broadcast_anime_ads()
                    continue

                if action == "LIKE_ANIME_AD":
                    if not client_id:
                        continue
                    ad_id = str(data.get("adId", "")).strip()
                    if not ad_id:
                        continue
                    ads = await db.get_anime_ads()
                    changed = False
                    u_name_l = (connected_users.get(client_id, {}) or {}).get("name") or "プレイヤー"
                    for a in ads:
                        if a.get("adId") == ad_id:
                            likes_l = a.setdefault("likes", [])
                            lnames_l = a.setdefault("likeNames", {})
                            if client_id in likes_l:
                                likes_l.remove(client_id)
                                lnames_l.pop(client_id, None)
                            else:
                                likes_l.append(client_id)
                                lnames_l[client_id] = u_name_l
                            changed = True
                            break
                    if changed:
                        await db.save_anime_ads(ads)
                        for a in ads:
                            if a.get("adId") == ad_id:
                                await db.record_anime_ad_history(a, status="active")
                                break
                        await broadcast_anime_ads()
                    continue

                if action == "CANCEL_ANIME_AD":
                    if not client_id:
                        continue
                    ad_id = str(data.get("adId", "")).strip()
                    if not ad_id:
                        continue
                    ads = await db.get_anime_ads()
                    cancelled = [a for a in ads if (a.get("adId") == ad_id and a.get("clientId") == client_id)]
                    new_ads = [a for a in ads if not (a.get("adId") == ad_id and a.get("clientId") == client_id)]
                    if cancelled:
                        for ca in cancelled:
                            await db.record_anime_ad_history(ca, status="cancelled", ended_at=db.now_jst_full())
                        await db.save_anime_ads(new_ads)
                        await broadcast_anime_ads()
                        await ws.send_text(json.dumps({
                            "type": "SHOP_RESULT",
                            "ok": True,
                            "message": "布教広告を取り消しました（※消費ポイントは返却されません）。",
                        }, ensure_ascii=False))
                    continue

                if action == "BUY_SHOP_ITEM":
                    if not client_id:
                        continue
                    item_id = str(data.get("itemId", "")).strip()
                    user_rec = await db.get_or_create_user(client_id)
                    st = user_rec.setdefault("stats", {})
                    cur_pt = int(st.get("points", 0) or 0)
                    msg_out = ""
                    ok = False
                    if item_id == "deck_slot":
                        extra = int(st.get("extra_deck_slots", 0) or 0)
                        if extra >= db.MAX_EXTRA_DECK_SLOTS:
                            msg_out = f"お気に入りデッキ枠は上限（{db.MAX_FAVORITE_DECKS + db.MAX_EXTRA_DECK_SLOTS}枠）に達しています。"
                        elif cur_pt < DECK_SLOT_COST:
                            msg_out = f"ポイントが不足しています（必要: {DECK_SLOT_COST}pt / 所持: {cur_pt}pt）。"
                        else:
                            st["points"] = cur_pt - DECK_SLOT_COST
                            st["extra_deck_slots"] = extra + 1
                            await db.save_user(user_rec)
                            ok = True
                            msg_out = f"お気に入りデッキ枠を +1 拡張しました！（最大 {db.get_max_favorite_decks(user_rec)}枠）"
                    elif item_id in SHOP_REACTION_PACKS:
                        pack = SHOP_REACTION_PACKS[item_id]
                        unlocked = list(st.get("unlocked_reactions", []) or [])
                        if all(em in unlocked for em in pack["emojis"]):
                            msg_out = f"「{pack['name']}」はすでに購入済みです。"
                        elif cur_pt < pack["cost"]:
                            msg_out = f"ポイントが不足しています（必要: {pack['cost']}pt / 所持: {cur_pt}pt）。"
                        else:
                            st["points"] = cur_pt - pack["cost"]
                            for em in pack["emojis"]:
                                if em not in unlocked:
                                    unlocked.append(em)
                            st["unlocked_reactions"] = unlocked
                            await db.save_user(user_rec)
                            ok = True
                            msg_out = f"「{pack['name']}」（{' '.join(pack['emojis'])}）を解放しました！"
                    elif item_id == "tournament_entry":
                        existing_entries = await db.get_tournament_entries()
                        already_entered = bool(st.get("tournament_entry", False)) or any(e.get("client_id") == client_id for e in existing_entries)
                        if already_entered:
                            msg_out = "すでに公式大会予選にエントリー済みです。"
                        elif not _is_event_active(TOURNAMENT_DEADLINE_ISO):
                            msg_out = "エントリー受付期間（9月15日まで）は終了しました。"
                        elif cur_pt < TOURNAMENT_ENTRY_COST:
                            msg_out = f"ポイントが不足しています（必要: {TOURNAMENT_ENTRY_COST}pt / 所持: {cur_pt}pt）。"
                        else:
                            st["points"] = cur_pt - TOURNAMENT_ENTRY_COST
                            st["tournament_entry"] = True
                            await db.save_user(user_rec)
                            jst = datetime.timezone(datetime.timedelta(hours=9))
                            now_str = datetime.datetime.now(jst).strftime("%Y-%m-%d %H:%M")
                            await db.add_tournament_entry(
                                client_id,
                                str(user_rec.get("name", "") or "プレイヤー"),
                                str(user_rec.get("avatar", "") or ""),
                                now_str,
                            )
                            ok = True
                            msg_out = "サークルの声優カード公式大会予選にエントリーしました！"
                    else:
                        msg_out = "無効なショップアイテムです。"

                    if ok:
                        friends_data = await build_friends_detail_list(user_rec)
                        await ws.send_text(json.dumps({
                            "type": "MY_PROFILE_DATA",
                            "profile": build_public_profile_payload(user_rec, client_id, is_gm_session),
                            "friendsData": friends_data,
                            "isGM": is_gm_session,
                        }, ensure_ascii=False))
                    await ws.send_text(json.dumps({"type": "SHOP_RESULT", "ok": ok, "message": msg_out}, ensure_ascii=False))
                    continue

                if action == "POST_ANIME_AD":
                    if not client_id:
                        continue
                    if ads_paused or ads_auto_paused:
                        msg_p = "現在、広告枠が上限（8件）に達しているため新規受付を自動停止しています。枠が空くと自動で再開します。" if ads_auto_paused and not ads_paused else "現在、サーバー容量・負荷対策のため新規の布教広告受付を一時停止しています。"
                        await ws.send_text(json.dumps({
                            "type": "SHOP_RESULT",
                            "ok": False,
                            "message": msg_p,
                        }, ensure_ascii=False))
                        continue
                    anime_name = str(data.get("animeName", "")).strip()[:40]
                    comment = str(data.get("comment", "")).strip()[:80]
                    tweet_url = str(data.get("tweetUrl", "")).strip()[:240]
                    m = X_STATUS_URL_RE.match(tweet_url)
                    ym = YOUTUBE_URL_RE.match(tweet_url)
                    if not anime_name:
                        await ws.send_text(json.dumps({"type": "SHOP_RESULT", "ok": False, "message": "タイトル / 作品名を入力してください。"}, ensure_ascii=False))
                        continue
                    if not m and not ym:
                        await ws.send_text(json.dumps({"type": "SHOP_RESULT", "ok": False, "message": "有効なX（https://x.com/.../status/...）またはYouTube（https://youtu.be/... 等）のURLを入力してください。"}, ensure_ascii=False))
                        continue
                    if m:
                        tweet_user, tweet_id = m.group(1), m.group(2)
                        youtube_id = ""
                        clean_url = f"https://x.com/{tweet_user}/status/{tweet_id}"
                    else:
                        tweet_user, tweet_id = "", ""
                        youtube_id = ym.group(1)
                        clean_url = f"https://www.youtube.com/watch?v={youtube_id}"

                    ads = await db.get_anime_ads()
                    if any(a.get("clientId") == client_id for a in ads):
                        await ws.send_text(json.dumps({"type": "SHOP_RESULT", "ok": False, "message": "同時に掲載できる広告は1人1件までです。"}, ensure_ascii=False))
                        continue
                    if len(ads) >= MAX_ACTIVE_ANIME_ADS:
                        await ws.send_text(json.dumps({"type": "SHOP_RESULT", "ok": False, "message": f"現在広告枠（最大{MAX_ACTIVE_ANIME_ADS}件）が満員です。時間をおいてお試しください。"}, ensure_ascii=False))
                        continue

                    user_rec = await db.get_or_create_user(client_id)
                    st = user_rec.setdefault("stats", {})
                    cur_pt = int(st.get("points", 0) or 0)
                    if cur_pt < ANIME_AD_COST:
                        await ws.send_text(json.dumps({"type": "SHOP_RESULT", "ok": False, "message": f"ポイントが不足しています（必要: {ANIME_AD_COST}pt / 所持: {cur_pt}pt）。"}, ensure_ascii=False))
                        continue

                    st["points"] = cur_pt - ANIME_AD_COST
                    await db.save_user(user_rec)

                    media_info = {"imageUrl": "", "videoUrl": ""}
                    if tweet_user and tweet_id:
                        media_info = await asyncio.to_thread(_fetch_tweet_media_sync, tweet_user, tweet_id)
                    now_ts = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
                    ad_rec = {
                        "adId": f"ad_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}",
                        "clientId": client_id,
                        "authorName": user_rec.get("name", "プレイヤー"),
                        "animeName": anime_name,
                        "comment": comment,
                        "tweetUrl": clean_url,
                        "tweetId": tweet_id,
                        "youtubeId": youtube_id,
                        "imageUrl": media_info.get("imageUrl", ""),
                        "videoUrl": media_info.get("videoUrl", ""),
                        "createdAt": db.now_jst_full(),
                        "expiresTs": now_ts + ANIME_AD_DURATION_SEC,
                        "likes": [],
                        "likeNames": {},
                    }
                    ads.insert(0, ad_rec)
                    await db.save_anime_ads(ads)
                    await db.record_anime_ad_history(ad_rec, status="active")
                    await broadcast_anime_ads()

                    friends_data = await build_friends_detail_list(user_rec)
                    await ws.send_text(json.dumps({
                        "type": "MY_PROFILE_DATA",
                        "profile": build_public_profile_payload(user_rec, client_id, is_gm_session),
                        "friendsData": friends_data,
                        "isGM": is_gm_session,
                    }, ensure_ascii=False))
                    await ws.send_text(json.dumps({
                        "type": "SHOP_RESULT",
                        "ok": True,
                        "adPosted": True,
                        "message": f"「{anime_name}」の布教広告を3時間掲載しました！（-{ANIME_AD_COST}pt）",
                    }, ensure_ascii=False))
                    continue

                if action == "GM_STEALTH_JOIN_ROOM" and is_gm_session:
                    rid = str(data.get("roomId", "")).strip()
                    room = rooms.get(rid)
                    if room:
                        room.stealth_gm_connections[client_id] = ws
                        await ws.send_text(
                            json.dumps(
                                {
                                    "type": "GM_STEALTH_ROOM_STATE",
                                    "roomId": room.room_id,
                                    "roomName": room.room_name,
                                    "phase": room.phase,
                                    "chatMessages": list(room.chat_messages),
                                    "voicePeers": list(room.voice_peers.values()),
                                    "players": [
                                        {"id": h["id"], "name": h["name"]}
                                        for h in room.lobby_humans
                                    ],
                                },
                                ensure_ascii=False,
                            )
                        )
                    else:
                        await ws.send_text(json.dumps({"type": "GM_STEALTH_ROOM_CLOSED", "roomId": rid}, ensure_ascii=False))
                    continue

                if action == "GM_STEALTH_WATCH_ROOM" and is_gm_session:
                    rid = str(data.get("roomId", "")).strip()
                    room = rooms.get(rid)
                    if not room:
                        await ws.send_text(json.dumps({"type": "ERROR", "message": "選択したルームはすでに解散されました。"}, ensure_ascii=False))
                        continue
                    for _rm in rooms.values():
                        if _rm.room_id != rid:
                            _rm.stealth_gm_connections.pop(client_id, None)
                            _rm.stealth_voice_ids.discard(client_id)
                    room.stealth_gm_connections[client_id] = ws
                    await ws.send_text(
                        json.dumps(
                            room.get_state_for_client(client_id, include_chat=True, include_actors=True, is_stealth_gm=True),
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "GM_STEALTH_LEAVE_ROOM" and is_gm_session:
                    rid = str(data.get("roomId", "")).strip()
                    if rid and rid in rooms:
                        rooms[rid].stealth_gm_connections.pop(client_id, None)
                        rooms[rid].stealth_voice_ids.discard(client_id)
                    else:
                        for _rm in rooms.values():
                            _rm.stealth_gm_connections.pop(client_id, None)
                            _rm.stealth_voice_ids.discard(client_id)
                    if bool(data.get("returnHome", False)):
                        await ws.send_text('{"type":"LEFT_ROOM_OK"}')
                    continue

                if action == "GM_STEALTH_VOICE_SIGNAL" and is_gm_session:
                    rid = str(data.get("roomId", "")).strip()
                    target_id = str(data.get("targetClientId", "")).strip()
                    sig_data = data.get("signal")
                    room = rooms.get(rid)
                    if room and target_id and sig_data and target_id in room.connections:
                        try:
                            await room.connections[target_id].send_text(
                                json.dumps(
                                    {
                                        "type": "VOICE_SIGNAL",
                                        "fromClientId": client_id,
                                        "signal": sig_data,
                                        "stealth": True,
                                        "roomId": room.room_id,
                                    },
                                    ensure_ascii=False,
                                )
                            )
                        except Exception:
                            pass
                    continue

                if action == "GM_GET_ADMIN_DATA" and is_gm_session:
                    users_list = await db.list_all_users_summary()
                    events_list = await db.get_active_ghost_events()
                    gm_msgs = await db.get_gm_messages()
                    unreg_logs = await db.get_unregistered_logs()
                    f_decks = await db.get_featured_decks()
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "GM_ADMIN_DATA",
                                "users": users_list,
                                "events": events_list,
                                "gmMessages": gm_msgs,
                                "whisperLogs": list(reversed(whisper_audit_logs)),
                                "unregisteredLogs": unreg_logs,
                                "featuredDecks": f_decks,
                                "animeAds": await db.get_anime_ads(),
                                "animeAdHistory": await db.get_anime_ad_history(),
                                "tempActorLogs": await db.get_temp_actor_logs(),
                                "tournamentEntries": await db.get_tournament_entries(),
                                "chatArchive7d": await db.get_gm_chat_archive_7d(),
                                "rooms": get_room_list_data(viewer_id=client_id, is_gm=True),
                                "metrics": get_server_metrics(),
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "GM_ANNOUNCEMENT" and is_gm_session:
                    ann_text = str(data.get("text", "")).strip()[:300]
                    if ann_text:
                        await add_global_chat("gm", "GM運営通知", "", f"【運営お知らせ】{ann_text}", is_system=False)
                        await broadcast_global_chat()
                        for r in list(rooms.values()):
                            r.add_chat("gm", "GM運営通知", "", f"【運営お知らせ】{ann_text}", is_system=False)
                            await r.broadcast_chat_only()
                        payload = json.dumps(
                            {
                                "type": "TOAST_ALERT",
                                "title": "GM運営アナウンス",
                                "body": ann_text,
                            },
                            ensure_ascii=False,
                        )
                        for u in list(connected_users.values()):
                            if u.get("ws"):
                                try:
                                    await u["ws"].send_text(payload)
                                except Exception:
                                    pass
                    continue

                if action == "GM_DELETE_GLOBAL_CHAT" and is_gm_session:
                    target_mid = str(data.get("msgId", "")).strip()
                    if target_mid:
                        await db.cancel_chat_msg(target_mid, client_id, is_gm=True)
                        await broadcast_global_chat()
                    continue

                if action == "CANCEL_CHAT_MSG":
                    if not client_id:
                        continue
                    target_mid = str(data.get("msgId", "")).strip()
                    is_global_flag = bool(data.get("isGlobal", False))
                    if not target_mid:
                        continue
                    if is_global_flag:
                        ok_del = await db.cancel_chat_msg(target_mid, client_id, is_gm=is_gm_session)
                        if ok_del:
                            await broadcast_global_chat()
                    elif current_room:
                        target_m = next((m for m in current_room.chat_messages if m.get("msgId") == target_mid), None)
                        if target_m and (is_gm_session or target_m.get("clientId") == client_id):
                            target_m["isDeleted"] = True
                            target_m["deletedBy"] = client_id
                            if target_m.get("toClientId"):
                                await db.cancel_chat_msg(target_mid, client_id, is_gm=is_gm_session)
                            await current_room.broadcast_chat_only()
                    continue

                if action == "GET_GLOBAL_RANKINGS":
                    rankings = await db.get_global_usage_rankings(limit=30)
                    await ws.send_text(json.dumps({
                        "type": "GLOBAL_RANKINGS_DATA",
                        "rankings": rankings,
                    }, ensure_ascii=False))
                    continue

                if action == "GM_DELETE_ROOM_CHAT" and is_gm_session and current_room:
                    target_mid = str(data.get("msgId", "")).strip()
                    if target_mid:
                        current_room.chat_messages[:] = [m for m in current_room.chat_messages if m.get("msgId") != target_mid]
                        await current_room.broadcast_chat_only()
                    continue

                if action == "GM_DISSOLVE_ROOM" and is_gm_session:
                    rid = str(data.get("roomId", "")).strip()
                    target_r = rooms.get(rid)
                    if target_r:
                        await dissolve_room_by_gm(target_r)
                    continue

                if action == "GM_KICK_USER" and is_gm_session:
                    target_uid = str(data.get("targetClientId", "")).strip()
                    u_obj = connected_users.get(target_uid)
                    if u_obj and u_obj.get("room_id") in rooms:
                        target_r = rooms[u_obj["room_id"]]
                        t_ws = u_obj.get("ws")
                        if t_ws:
                            try:
                                await t_ws.send_text('{"type":"LEFT_ROOM_OK"}')
                                await t_ws.send_text(
                                    json.dumps(
                                        {"type": "TOAST_ALERT", "title": "退室通知", "body": "GM権限によりルームから退室させられました。"},
                                        ensure_ascii=False,
                                    )
                                )
                            except Exception:
                                pass
                        await remove_user_from_room(target_uid, target_r, kicked_by_gm=True)
                    continue

                if action == "GM_TOGGLE_USER_PENALTY" and is_gm_session:
                    target_uid = str(data.get("targetClientId", "")).strip()
                    p_type = str(data.get("penaltyType", "")).strip()
                    if target_uid and target_uid != client_id:
                        t_rec = await db.get_or_create_user(target_uid)
                        if p_type == "mute":
                            t_rec["is_muted"] = not bool(t_rec.get("is_muted", False))
                            if target_uid in connected_users:
                                connected_users[target_uid]["is_muted"] = t_rec["is_muted"]
                        elif p_type == "ban":
                            t_rec["is_banned"] = not bool(t_rec.get("is_banned", False))
                            await db.save_user(t_rec)
                            if target_uid in connected_users:
                                connected_users[target_uid]["is_banned"] = t_rec["is_banned"]
                                if t_rec["is_banned"]:
                                    if connected_users[target_uid].get("room_id") in rooms:
                                        await remove_user_from_room(target_uid, rooms[connected_users[target_uid]["room_id"]], kicked_by_gm=True)
                                    if connected_users[target_uid].get("ws"):
                                        try:
                                            await connected_users[target_uid]["ws"].send_text(
                                                json.dumps({"type": "BANNED_LOCKOUT", "message": "管理者によりアクセスが制限（BAN）されました。"}, ensure_ascii=False)
                                            )
                                        except Exception:
                                            pass
                        await db.save_user(t_rec)
                    continue

                if action == "GM_MIGRATE_USER_DATA" and is_gm_session:
                    from_cid = str(data.get("fromClientId", "")).strip()
                    to_cid = str(data.get("toClientId", "")).strip()
                    ok, msg_txt = await db.migrate_user_data(from_cid, to_cid)
                    await ws.send_text(json.dumps({"type": "GM_ACTION_RESULT", "ok": ok, "message": msg_txt}, ensure_ascii=False))
                    continue

                if action == "GM_MARK_MSG_READ" and is_gm_session:
                    mid = str(data.get("msgId", "")).strip()
                    is_read = bool(data.get("isRead", True))
                    if mid:
                        await db.mark_gm_message_read(mid, is_read)
                    continue

                if action == "GM_DELETE_MESSAGE" and is_gm_session:
                    mid = str(data.get("msgId", "")).strip()
                    if mid:
                        await db.delete_gm_message(mid)
                    continue

                if action == "GM_DELETE_UNREGISTERED_LOG" and is_gm_session:
                    lid = str(data.get("logId", "")).strip()
                    if lid:
                        await db.delete_unregistered_log(lid)
                    continue

                if action == "GM_ADD_FEATURED_DECK" and is_gm_session:
                    d_title = str(data.get("title", "")).strip()
                    d_desc = str(data.get("description", "")).strip()
                    d_code = str(data.get("deckCode", "")).strip()
                    if d_title and d_code:
                        await db.add_featured_deck(d_title, d_desc, d_code)
                        await broadcast_featured_decks()
                    continue

                if action == "GM_DELETE_FEATURED_DECK" and is_gm_session:
                    did = str(data.get("deckId", "")).strip()
                    if did:
                        await db.delete_featured_deck(did)
                        await broadcast_featured_decks()
                    continue

                if action == "GM_UPDATE_SYSTEM_FLAGS" and is_gm_session:
                    if "maintenanceMode" in data:
                        maintenance_mode = bool(data["maintenanceMode"])
                    if "doublePointsMode" in data:
                        double_points_mode = bool(data["doublePointsMode"])
                    if "turnTimeLimit" in data:
                        global_turn_time_limit = max(0, min(int(data["turnTimeLimit"]), 120))
                    if "pointMultiplier" in data:
                        try:
                            point_multiplier = max(0.5, min(10.0, round(float(data["pointMultiplier"]), 2)))
                        except Exception:
                            pass
                    if "pointEventLabel" in data:
                        point_event_label = str(data["pointEventLabel"] or "").strip()[:40]
                    if "pointEventExpiresAt" in data:
                        point_event_expires_at = str(data["pointEventExpiresAt"] or "").strip()[:30]
                    if "adsPaused" in data:
                        ads_paused = bool(data["adsPaused"])
                    await db.save_system_config({
                        "point_multiplier": point_multiplier,
                        "point_event_label": point_event_label,
                        "point_event_expires_at": point_event_expires_at,
                        "ads_paused": ads_paused,
                        "maintenance_mode": maintenance_mode,
                        "double_points_mode": double_points_mode,
                        "turn_time_limit": global_turn_time_limit,
                    })
                    if "turnTimeLimit" in data:
                        for active_r in list(rooms.values()):
                            if active_r.phase == "PLAYING":
                                active_r.schedule_turn_timer()
                                await active_r.broadcast()
                    await broadcast_system_status()
                    continue

                if action == "SET_ROOM_BGM" and current_room:
                    if client_id == current_room.host_id or is_gm_session:
                        if current_room.phase in ("LOBBY", "RESULT"):
                            mode = str(data.get("mode", "default")).strip().lower()
                            if mode not in ("default", "youtube", "off"):
                                mode = "default"
                            if mode == "youtube":
                                raw_url = str(data.get("url", "")).strip()[:240]
                                ym = YOUTUBE_URL_RE.match(raw_url)
                                if not ym:
                                    await ws.send_text(json.dumps({
                                        "type": "ERROR",
                                        "message": "有効なYouTube URLを入力してください。"
                                    }, ensure_ascii=False))
                                    continue
                                yt_id = ym.group(1)
                                current_room.bgm_state = {
                                    "mode": "youtube",
                                    "youtubeId": yt_id,
                                    "url": raw_url,
                                    "title": str(data.get("title", "")).strip()[:80],
                                    "startedAt": time.time(),
                                    "ended": False,
                                }
                            elif mode == "off":
                                current_room.bgm_state = {
                                    "mode": "off",
                                    "youtubeId": "",
                                    "url": "",
                                    "title": "",
                                    "startedAt": 0.0,
                                    "ended": False,
                                }
                            else:
                                current_room.bgm_state = {
                                    "mode": "default",
                                    "youtubeId": "",
                                    "url": "",
                                    "title": "",
                                    "startedAt": 0.0,
                                    "ended": False,
                                }
                            await current_room.broadcast_bgm_only()
                    continue

                if action == "ROOM_BGM_ENDED" and current_room:
                    if current_room.bgm_state.get("mode") == "youtube" and not current_room.bgm_state.get("ended"):
                        yt_id_chk = str(data.get("youtubeId", "")).strip()
                        if not yt_id_chk or yt_id_chk == current_room.bgm_state.get("youtubeId"):
                            current_room.bgm_state["ended"] = True
                            await current_room.broadcast_bgm_only()
                    continue

                if action == "GM_ROOM_CONTROL" and is_gm_session:
                    req_rid = str(data.get("roomId", "")).strip() or connected_users.get(client_id, {}).get("room_id", "")
                    target_room = current_room or (rooms.get(req_rid) if req_rid else None)
                    if not target_room:
                        continue
                    current_room = target_room
                    cmd = str(data.get("command", "")).strip()
                    if cmd == "FORCE_SKIP_TURN" and current_room.phase == "PLAYING":
                        p = current_room.players[current_room.current_pid]
                        endless_flag = bool(current_room.settings.get("endlessMode", False))
                        if p["hand"]:
                            discarded = p["hand"].pop(0)
                            if not endless_flag:
                                drawn = current_room.draw_card()
                                if drawn:
                                    p["hand"].append(drawn)
                            act_msg = f"GM権限: {p['name']} の手番を強制スキップ（{discarded}交換）"
                        else:
                            act_msg = f"GM権限: {p['name']} の手番を強制スキップ"
                        current_room.add_log(act_msg)
                        current_room.set_last_snapshot_action(act_msg)
                        current_room.check_victory_and_advance()
                        await current_room.broadcast()
                        asyncio.create_task(run_ai_turns_if_needed(current_room))
                    elif cmd == "SHUFFLE_FIELD" and current_room.phase == "PLAYING":
                        for idx_f in range(len(current_room.field)):
                            new_c = current_room.draw_card()
                            if new_c:
                                current_room.field[idx_f] = new_c
                        current_room.add_log("GM権限により場のカード3枚がすべて入れ替えられました")
                        await current_room.broadcast()
                    elif cmd == "SET_FIELD_CARD" and current_room.phase == "PLAYING":
                        f_idx = int(data.get("fieldIdx", 0))
                        new_actor = str(data.get("actorName", "")).strip()
                        if 0 <= f_idx < len(current_room.field) and new_actor:
                            old_a = current_room.field[f_idx]
                            current_room.field[f_idx] = new_actor
                            current_room.last_changed_field_idx = f_idx
                            current_room.add_log(f"GM権限により場の「{old_a}」が「{new_actor}」に変更されました")
                            await current_room.broadcast()
                    elif cmd == "TOGGLE_REFEREE":
                        target_uid = str(data.get("targetClientId", client_id)).strip()
                        if target_uid in current_room.referee_ids:
                            current_room.referee_ids.discard(target_uid)
                        else:
                            current_room.referee_ids.add(target_uid)
                        await current_room.broadcast()
                    continue

                if action == "GM_SAVE_GHOST_EVENT" and is_gm_session:
                    target_cid = str(data.get("targetClientId", "")).strip()
                    title = str(data.get("title", "")).strip()[:60]
                    boss_name = str(data.get("bossName", "")).strip()[:30]
                    reward_title = str(data.get("rewardTitle", "")).strip()[:24]
                    expires_at = str(data.get("expiresAt", "")).strip()
                    if not target_cid or not title or not boss_name or not expires_at:
                        continue
                    ev_id = str(data.get("eventId") or "").strip() or f"ev_{''.join(random.choices(string.ascii_lowercase + string.digits, k=6))}"
                    await db.upsert_ghost_event({
                        "event_id": ev_id,
                        "title": title,
                        "target_client_id": target_cid,
                        "boss_name": boss_name,
                        "reward_title": reward_title,
                        "expires_at": expires_at,
                        "is_active": True,
                    })
                    await broadcast_ghost_events()
                    continue

                if action == "GM_DELETE_GHOST_EVENT" and is_gm_session:
                    ev_id = str(data.get("eventId", "")).strip()
                    if ev_id:
                        await db.delete_ghost_event(ev_id)
                        await broadcast_ghost_events()
                    continue

                if action == "SEND_CHAT":
                    chk_u = await db.get_or_create_user(client_id)
                    if chk_u.get("is_banned") and not is_gm_session:
                        await ws.send_text(json.dumps({"type": "BANNED_LOCKOUT", "message": "アカウントが制限されています。"}, ensure_ascii=False))
                        continue
                    if (chk_u.get("is_muted") or connected_users.get(client_id, {}).get("is_muted")) and not is_gm_session:
                        await ws.send_text(
                            json.dumps({"type": "ERROR", "message": "現在チャット発言が制限されています。"}, ensure_ascii=False)
                        )
                        continue

                    text = str(data.get("text", "")).strip()[:500]
                    raw_images = data.get("images")
                    if not isinstance(raw_images, list):
                        single_img = str(data.get("image", "")).strip()
                        raw_images = [single_img] if single_img else []
                    images = [str(im)[:220000] for im in raw_images[:5] if str(im).strip()]

                    to_cid = str(data.get("toClientId", "")).strip()
                    to_name = ""
                    if to_cid and to_cid != "__GM__":
                        to_name = connected_users.get(to_cid, {}).get("name") or str(data.get("toName", "")).strip()
                        if not to_name:
                            t_rec = await db.get_user_if_exists(to_cid)
                            to_name = (t_rec or {}).get("name") or "相手"

                    if text or images:
                        u = connected_users.get(client_id, {})
                        name = u.get("name") or data.get("playerName", "プレイヤー")
                        avatar = u.get("avatar", "")
                        send_as_gm = bool(data.get("sendAsGm", False)) and is_gm_session
                        sender_cid = "__GM__" if send_as_gm else client_id
                        sender_name = "GM" if send_as_gm else name
                        sender_avatar = "/icon-192.png" if send_as_gm else avatar

                        is_gm_target = (not send_as_gm) and (
                            (to_cid == "__GM__") or text.lower().startswith("@gm ") or text.lower() == "@gm" or text.startswith("＠GM ") or text.startswith("＠gm ")
                        )
                        if is_gm_target:
                            if to_cid == "__GM__":
                                gm_body = text.strip()
                            else:
                                gm_body = text[3:].strip() if len(text) > 3 else ""
                            if gm_body:
                                await db.add_gm_message(client_id, name, gm_body)
                                await add_global_chat(
                                    client_id, name, avatar, gm_body, images=images, is_system=False,
                                    to_client_id="__GM__", to_name="GM"
                                )
                                await broadcast_global_chat()
                                await ws.send_text(
                                    json.dumps(
                                        {
                                            "type": "GM_MSG_SENT_OK",
                                            "message": "GM（ゲームマスター）宛てにメッセージを送信しました。",
                                        },
                                        ensure_ascii=False,
                                    )
                                )
                                for g_cid, g_u in list(connected_users.items()):
                                    if g_u.get("is_gm") and g_u.get("ws"):
                                        try:
                                            await g_u["ws"].send_text(
                                                json.dumps(
                                                    {
                                                        "type": "GM_INBOX_NOTIFY",
                                                        "senderName": name,
                                                        "body": gm_body,
                                                        "avatar": avatar,
                                                    },
                                                    ensure_ascii=False,
                                                )
                                            )
                                        except Exception:
                                            pass
                            continue

                        if send_as_gm and to_cid == "__GM__":
                            to_cid = ""
                            to_name = ""

                        if current_room:
                            current_room.add_chat(
                                sender_cid, sender_name, sender_avatar, text, images=images, is_system=False,
                                to_client_id=to_cid, to_name=to_name
                            )
                            await current_room.broadcast_chat_only()
                        else:
                            await add_global_chat(
                                sender_cid, sender_name, sender_avatar, text, images=images, is_system=False,
                                to_client_id=to_cid, to_name=to_name
                            )
                            await broadcast_global_chat()
                        if to_cid and to_cid != client_id and to_cid != "__GM__":
                            preview_txt = text[:80] if text else "画像が送信されました"
                            asyncio.create_task(
                                send_web_push_to_users(
                                    [to_cid],
                                    title=f"個別メッセージ（{sender_name}）",
                                    body=preview_txt,
                                    tag=f"whisper-{sender_cid}",
                                    url="/",
                                )
                            )
                    continue

                if action == "CREATE_ROOM":
                    if not client_id:
                        client_id = str(data.get("clientId", "")).strip()
                    user_rec = await db.get_or_create_user(client_id)
                    if user_rec.get("is_banned") and not is_gm_session:
                        await ws.send_text(json.dumps({"type": "BANNED_LOCKOUT", "message": "アカウントが制限されています。"}, ensure_ascii=False))
                        continue

                    if maintenance_mode and not is_gm_session:
                        await ws.send_text(
                            json.dumps(
                                {"type": "ERROR", "message": "現在メンテナンスモード中のため新規ルーム作成を一時停止しています。"},
                                ensure_ascii=False,
                            )
                        )
                        continue

                    cancel_disconnect_timer(client_id)

                    name = data.get("playerName", "").strip() or user_rec.get("name") or f"プレイヤー_{client_id[-4:]}"
                    avatar = (data.get("avatar", "") or user_rec.get("avatar", ""))[:35000]

                    existing_hosted = next((r for r in rooms.values() if r.host_id == client_id), None)
                    if existing_hosted:
                        await ws.send_text(
                            json.dumps(
                                {
                                    "type": "ERROR",
                                    "message": f"同時に作成できる部屋は1つまでです（すでに「{existing_hosted.room_name}」を作成中です）。",
                                },
                                ensure_ascii=False,
                            )
                        )
                        continue

                    if current_room and current_room.room_id in rooms:
                        await remove_user_from_room(client_id, current_room)
                        current_room = None

                    my_friends_set = set(user_rec.get("friends", []))

                    settings = data.get("settings") or {}
                    if settings.get("isTournament") and not is_gm_session:
                        settings["isTournament"] = False
                        settings["allowedTourneyIds"] = []

                    raw_ai_list = (settings.get("aiList") or [])[:10]
                    active_events = await db.get_active_ghost_events()
                    event_target_ids = {ev["target_client_id"] for ev in active_events}
                    sanitized_ai = []
                    for idx_a, ai_cfg in enumerate(raw_ai_list):
                        gid = str(ai_cfg.get("ghostTargetId") or "").strip()
                        if (
                            gid
                            and gid != client_id
                            and gid not in my_friends_set
                            and not is_gm_session
                            and gid not in event_target_ids
                        ):
                            gid = ""
                        sanitized_ai.append({
                            "name": str(ai_cfg.get("name") or f"AI-{idx_a+1}")[:30],
                            "pct": max(1.0, min(float(ai_cfg.get("pct", 80)), 100.0)),
                            "ghostTargetId": gid,
                        })
                    settings["aiList"] = sanitized_ai

                    room_name = str(settings.get("roomName", "")).strip()[:40] or f"{name}の部屋"

                    eq_title = user_rec.get("equipped_title", "")
                    eq_color = user_rec.get("equipped_color", "gold")

                    rid = gen_room_id()
                    room = GameRoom(rid, client_id, room_name, settings, host_friends=my_friends_set)
                    room.connections[client_id] = ws
                    room.lobby_humans.append({
                        "id": client_id,
                        "name": name,
                        "avatar": avatar,
                        "equippedTitle": eq_title,
                        "equippedColor": eq_color,
                    })
                    f_note = "（フレンド限定）" if room.friends_only else ""
                    room.add_chat("system", "システム", "", f"{name} さんがルームを作成・入室しました{f_note}", is_system=True)
                    base_actor_set = set(all_actors)
                    custom_only = [ca for ca in (settings.get("customActors") or []) if ca and ca not in base_actor_set]
                    if custom_only:
                        asyncio.create_task(db.record_temp_actors(custom_only, room_name, name))
                    rooms[rid] = room
                    current_room = room
                    connected_users[client_id] = {
                        "id": client_id,
                        "name": name,
                        "avatar": avatar,
                        "equipped_title": eq_title,
                        "equipped_color": eq_color,
                        "bio": user_rec.get("bio", ""),
                        "friends": list(my_friends_set),
                        "is_muted": bool(user_rec.get("is_muted", False)),
                        "is_banned": bool(user_rec.get("is_banned", False)),
                        "ws": ws,
                        "room_id": rid,
                        "is_gm": is_gm_session,
                    }
                    await room.broadcast()

                elif action == "JOIN_ROOM":
                    if not client_id:
                        client_id = str(data.get("clientId", "")).strip()
                    user_rec = await db.get_or_create_user(client_id)
                    if user_rec.get("is_banned") and not is_gm_session:
                        await ws.send_text(json.dumps({"type": "BANNED_LOCKOUT", "message": "アカウントが制限されています。"}, ensure_ascii=False))
                        continue

                    cancel_disconnect_timer(client_id)

                    rid = data.get("roomId", "").strip()
                    name = data.get("playerName", "").strip() or user_rec.get("name") or f"プレイヤー_{client_id[-4:]}"
                    avatar = (data.get("avatar", "") or user_rec.get("avatar", ""))[:35000]
                    room = rooms.get(rid)
                    if not room:
                        await ws.send_text(json.dumps({"type": "ERROR", "message": "選択したルームはすでに解散されました。"}, ensure_ascii=False))
                        u_f = set(connected_users.get(client_id, {}).get("friends", []))
                        await ws.send_text(json.dumps({"type": "ROOM_LIST", "rooms": get_room_list_data(client_id, is_gm_session, u_f)}, ensure_ascii=False))
                        continue

                    my_friends_set = set(user_rec.get("friends", []))

                    can_enter, deny_reason = await check_can_user_access_room(
                        client_id, room, is_gm=is_gm_session, user_friends=my_friends_set
                    )
                    if not can_enter:
                        await ws.send_text(json.dumps({"type": "ERROR", "message": deny_reason}, ensure_ascii=False))
                        await ws.send_text(
                            json.dumps(
                                {"type": "ROOM_LIST", "rooms": get_room_list_data(client_id, is_gm_session, my_friends_set)},
                                ensure_ascii=False,
                            )
                        )
                        continue

                    if current_room and current_room.room_id != rid and current_room.room_id in rooms:
                        await remove_user_from_room(client_id, current_room)
                        current_room = None

                    eq_title = user_rec.get("equipped_title", "")
                    eq_color = user_rec.get("equipped_color", "gold")

                    room.connections[client_id] = ws
                    room.restore_human_from_ghost_substitute(client_id, name)

                    already_in_lobby = any(h["id"] == client_id for h in room.lobby_humans)
                    if not already_in_lobby:
                        room.lobby_humans.append({
                            "id": client_id,
                            "name": name,
                            "avatar": avatar,
                            "equippedTitle": eq_title,
                            "equippedColor": eq_color,
                        })
                        if room.phase != "LOBBY":
                            room.spectator_ids_in_match.add(client_id)
                            room.add_log(f"{name} が途中参加（観戦モード／次戦から参戦）しました。")
                            room.add_chat("system", "システム", "", f"{name} さんが入室しました（観戦・次戦から参加）", is_system=True)
                        else:
                            room.add_chat("system", "システム", "", f"{name} さんが入室しました", is_system=True)
                    else:
                        for h in room.lobby_humans:
                            if h["id"] == client_id:
                                h["name"] = name
                                h["avatar"] = avatar
                                h["equippedTitle"] = eq_title
                                h["equippedColor"] = eq_color

                    current_room = room
                    connected_users[client_id] = {
                        "id": client_id,
                        "name": name,
                        "avatar": avatar,
                        "equipped_title": eq_title,
                        "equipped_color": eq_color,
                        "bio": user_rec.get("bio", ""),
                        "friends": list(my_friends_set),
                        "is_muted": bool(user_rec.get("is_muted", False)),
                        "is_banned": bool(user_rec.get("is_banned", False)),
                        "ws": ws,
                        "room_id": rid,
                        "is_gm": is_gm_session,
                    }
                    await room.broadcast()

                elif action == "LEAVE_ROOM":
                    if not client_id:
                        client_id = str(data.get("clientId", "")).strip()
                    if current_room:
                        room_to_leave = current_room
                        current_room = None
                        await ws.send_text('{"type":"LEFT_ROOM_OK"}')
                        await remove_user_from_room(client_id, room_to_leave)
                    else:
                        await ws.send_text('{"type":"LEFT_ROOM_OK"}')
                    continue

                elif action == "RECONNECT":
                    incoming_id = str(data.get("clientId", "")).strip()
                    if incoming_id:
                        client_id = incoming_id
                    user_rec = await db.get_or_create_user(client_id)
                    if user_rec.get("is_banned") and not is_gm_session:
                        await ws.send_text(json.dumps({"type": "BANNED_LOCKOUT", "message": "アカウントが制限されています。"}, ensure_ascii=False))
                        continue

                    cancel_disconnect_timer(client_id)

                    rid = data.get("roomId", "")
                    name = data.get("playerName", "").strip()
                    avatar = data.get("avatar", "")[:35000]
                    if client_id in connected_users:
                        connected_users[client_id]["ws"] = ws
                        if name:
                            connected_users[client_id]["name"] = name
                        if avatar:
                            connected_users[client_id]["avatar"] = avatar

                    room = rooms.get(rid)
                    if room:
                        is_member = any(h["id"] == client_id for h in room.lobby_humans) or any(
                            p["id"] == client_id and not p.get("leftRoom") for p in room.players
                        )
                        if is_member:
                            was_disconnected = client_id not in room.connections
                            room.connections[client_id] = ws
                            current_room = room
                            if client_id in room.voice_peers:
                                del room.voice_peers[client_id]
                                await room.broadcast_voice_peers()
                            room.restore_human_from_ghost_substitute(client_id, name)
                            if client_id in connected_users:
                                connected_users[client_id]["room_id"] = rid
                            if was_disconnected and name:
                                room.add_chat("system", "システム", "", f"{name} さんが再接続しました", is_system=True)
                                await room.broadcast_chat_only()
                            await ws.send_text(json.dumps(room.get_state_for_client(client_id), ensure_ascii=False))
                            await broadcast_online_users()
                            continue
                    await ws.send_text('{"type":"SESSION_EXPIRED"}')

                elif action in ("START_GAME", "RESTART_GAME") and current_room:
                    if client_id == current_room.host_id or is_gm_session:
                        if isinstance(data.get("settings"), dict):
                            new_s = dict(data["settings"])
                            host_rec = await db.get_or_create_user(current_room.host_id)
                            host_friends = set(host_rec.get("friends", []))
                            current_room.host_friends_cache = host_friends
                            if isinstance(new_s.get("aiList"), list):
                                active_events = await db.get_active_ghost_events()
                                event_target_ids = {ev["target_client_id"] for ev in active_events}
                                cleaned_ai = []
                                for idx_a, ai_cfg in enumerate(new_s["aiList"][:10]):
                                    gid = str(ai_cfg.get("ghostTargetId") or "").strip()
                                    if (
                                        gid
                                        and gid != current_room.host_id
                                        and gid not in host_friends
                                        and not is_gm_session
                                        and gid not in event_target_ids
                                    ):
                                        gid = ""
                                    cleaned_ai.append({
                                        "name": str(ai_cfg.get("name") or f"AI-{idx_a+1}")[:30],
                                        "pct": max(1.0, min(float(ai_cfg.get("pct", 80)), 100.0)),
                                        "ghostTargetId": gid,
                                    })
                                new_s["aiList"] = cleaned_ai

                            base_actor_set = set(all_actors)
                            custom_only = [ca for ca in (new_s.get("customActors") or []) if ca and ca not in base_actor_set]
                            if custom_only:
                                asyncio.create_task(db.record_temp_actors(custom_only, current_room.room_name, (connected_users.get(client_id) or {}).get("name", "")))
                            changed = current_room.update_settings(new_s)
                            if changed:
                                current_room.add_chat("system", "システム", "", "ホストが次戦のルール・使用カード設定を更新しました", is_system=True)
                        await current_room.start_game()
                        await current_room.broadcast(include_lobby=True, include_chat=True)
                        asyncio.create_task(run_ai_turns_if_needed(current_room))

                elif action == "CHECK_ANIME" and current_room:
                    pid = next(
                        (i for i, p in enumerate(current_room.players) if p["id"] == client_id and not p.get("leftRoom")),
                        -1,
                    )
                    if pid < 0:
                        continue
                    hand_card = data["handCard"]
                    field_card = data["fieldCard"]
                    animes = current_room.find_common_anime(hand_card, field_card, pid)
                    options = [
                        {
                            "anime": a,
                            "roleHand": get_first_character(a, hand_card) or "？",
                            "roleField": get_first_character(a, field_card) or "？",
                        }
                        for a in animes
                    ]
                    await ws.send_text(json.dumps({
                        "type": "ANIME_OPTIONS",
                        "handCard": hand_card,
                        "fieldCard": field_card,
                        "options": options,
                    }, ensure_ascii=False))

                elif action == "PLAY_CARD" and current_room and current_room.phase == "PLAYING":
                    pid = current_room.current_pid
                    p = current_room.players[pid]
                    if p["id"] != client_id or p["isAI"]:
                        continue
                    hand_card = data["handCard"]
                    field_idx = int(data["fieldIdx"])
                    if not (0 <= field_idx < len(current_room.field)):
                        continue

                    anime = str(data.get("anime", "")).strip()[:100]
                    force_play = bool(data.get("forcePlay", False))
                    declare_mode = bool(current_room.settings.get("declareMode", False))
                    target = current_room.field[field_idx]

                    if hand_card not in p["hand"]:
                        continue

                    if declare_mode:
                        if not anime:
                            continue
                        r1 = get_first_character(anime, hand_card)
                        r2 = get_first_character(anime, target)
                        h_disp = f"{hand_card}（{r1}）" if r1 else hand_card
                        t_disp = f"{target}（{r2}）" if r2 else target
                        act_msg = f"{p['name']}: {h_disp} を {t_disp} に重ね『{anime}』を宣言"
                        current_room.add_log(act_msg, actor_id=client_id, actor_name=p["name"])
                        current_room.set_last_snapshot_action(act_msg)
                        current_room.used_anime.add(anime)
                        p["usedAnime"].append(anime)
                        current_room._track_human_play(client_id, hand_card, target, anime)
                        if len(current_room.voice_actors) >= 200:
                            asyncio.create_task(db.record_global_usage({anime: 1} if anime else {}, {hand_card: 1, target: 1}))
                        await _process_daily_mission_play(current_room, client_id, hand_card, target, ws, is_gm_session)

                        if anime not in get_db_common_animes(hand_card, target):
                            asyncio.create_task(db.add_unregistered_log(hand_card, target, anime, p["name"]))

                        current_room.field[field_idx] = hand_card
                        current_room.last_changed_field_idx = field_idx
                        p["hand"].remove(hand_card)
                        current_room.acted_in_round = True
                        current_room.check_victory_and_advance()
                        await current_room.broadcast()
                        asyncio.create_task(run_ai_turns_if_needed(current_room))
                    elif force_play or anime in current_room.find_common_anime(hand_card, target, pid):
                        if force_play:
                            fp_anime = anime or "（強制出し・作品名未入力）"
                            display_anime = f"{anime}（強制出し）" if anime else "未登録作品（強制出し）"
                            act_msg = f"{p['name']}: {hand_card} を {target} に重ね『{display_anime}』を宣言"
                            current_room.add_log(act_msg, actor_id=client_id, actor_name=p["name"])
                            current_room.set_last_snapshot_action(act_msg)
                            if anime:
                                current_room.used_anime.add(anime)
                                p["usedAnime"].append(f"{anime}(強制出し)")
                            else:
                                p["usedAnime"].append(f"{hand_card}×{target}(未登録)")
                            current_room._track_human_play(client_id, hand_card, target, anime)
                            asyncio.create_task(db.add_unregistered_log(hand_card, target, fp_anime, p["name"]))
                        else:
                            r1 = get_first_character(anime, hand_card) or "？"
                            r2 = get_first_character(anime, target) or "？"
                            act_msg = f"{p['name']}: {hand_card}（{r1}）を {target}（{r2}）に重ね『{anime}』を宣言"
                            current_room.add_log(act_msg, actor_id=client_id, actor_name=p["name"])
                            current_room.set_last_snapshot_action(act_msg)
                            current_room.used_anime.add(anime)
                            p["usedAnime"].append(anime)
                            current_room._track_human_play(client_id, hand_card, target, anime)
                            if len(current_room.voice_actors) >= 200:
                                asyncio.create_task(db.record_global_usage({anime: 1} if anime else {}, {hand_card: 1, target: 1}))
                            await _process_daily_mission_play(current_room, client_id, hand_card, target, ws, is_gm_session)

                        current_room.field[field_idx] = hand_card
                        current_room.last_changed_field_idx = field_idx
                        p["hand"].remove(hand_card)
                        current_room.acted_in_round = True
                        current_room.check_victory_and_advance()
                        await current_room.broadcast()
                        asyncio.create_task(run_ai_turns_if_needed(current_room))

                elif action == "SKIP_TURN" and current_room and current_room.phase == "PLAYING":
                    pid = current_room.current_pid
                    p = current_room.players[pid]
                    if p["id"] != client_id or p["isAI"]:
                        continue
                    mode = data.get("mode", "EXCHANGE")
                    hand_len_before = len(p["hand"])
                    if mode == "KEEP" and hand_len_before == 1:
                        act_msg = f"{p['name']}: 手札1枚のため保持してスキップ"
                        current_room.add_log(act_msg, actor_id=client_id, actor_name=p["name"])
                        current_room.set_last_snapshot_action(act_msg)
                        current_room._track_human_pass(client_id, hand_len_before, kept_one=True)
                    else:
                        d_idx = int(data.get("discardIdx", 0))
                        if 0 <= d_idx < len(p["hand"]):
                            discarded = p["hand"].pop(d_idx)
                            drawn = current_room.draw_card()
                            if drawn:
                                p["hand"].append(drawn)
                            act_msg = f"{p['name']}: {discarded} を捨てて1枚引きました"
                            current_room.add_log(act_msg, actor_id=client_id, actor_name=p["name"])
                            current_room.set_last_snapshot_action(act_msg)
                            current_room._track_human_pass(client_id, hand_len_before, kept_one=False)
                    current_room.check_victory_and_advance()
                    await current_room.broadcast()
                    asyncio.create_task(run_ai_turns_if_needed(current_room))

            except Exception as inner_err:
                print(f"WSメッセージ処理エラー ({data.get('action')}): {inner_err}")
                traceback.print_exc()

    except WebSocketDisconnect:
        if client_id:
            for _rm in list(rooms.values()):
                if _rm.stealth_gm_connections.get(client_id) is ws:
                    _rm.stealth_gm_connections.pop(client_id, None)
                    _rm.stealth_voice_ids.discard(client_id)
        if current_room and current_room.connections.get(client_id) is ws:
            del current_room.connections[client_id]
            if client_id in current_room.voice_peers:
                del current_room.voice_peers[client_id]
                await current_room.broadcast_voice_peers()
            u_info = connected_users.get(client_id, {})
            disc_name = u_info.get("name", "")
            if disc_name:
                if current_room.phase == "PLAYING":
                    current_room.add_chat(
                        "system",
                        "システム",
                        "",
                        f"{disc_name} さんの接続が切れました（1分後にゴーストAI代打ち、さらに3分後に自動退室します）",
                        is_system=True,
                    )
                else:
                    current_room.add_chat(
                        "system",
                        "システム",
                        "",
                        f"{disc_name} さんの接続が切れました（1分以内に再接続しない場合自動退室します）",
                        is_system=True,
                    )
                await current_room.broadcast_chat_only()

            cancel_disconnect_timer(client_id)
            disconnect_timers[client_id] = asyncio.create_task(
                schedule_ghost_sub_on_disconnect(client_id, current_room.room_id)
            )

        if client_id in connected_users and connected_users[client_id].get("ws") is ws:
            if current_room and current_room.room_id in rooms:
                connected_users[client_id]["ws"] = None
            else:
                del connected_users[client_id]
            await broadcast_online_users()


STATIC_DIR.mkdir(parents=True, exist_ok=True)
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("server:app", host="0.0.0.0", port=8000, reload=False)