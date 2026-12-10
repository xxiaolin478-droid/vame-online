import asyncio
import datetime
import gc
import json
import os
import random
import string
import sys
import time
import traceback
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Set

import openpyxl
from fastapi import FastAPI, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse, PlainTextResponse
from fastapi.staticfiles import StaticFiles

import db

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
COAPPEAR_FILE = BASE_DIR / "共演表.xlsx"
CHARACTER_FILE = BASE_DIR / "キャラ表2.xlsx"

DISCONNECT_GRACE_SECONDS = 180  # 3分間継続切断で自動退室
GLOBAL_CHAT_TTL_SECONDS = 86400  # 24時間でロビーチャット自動削除
GM_SECRET_KEY = os.environ.get("GM_SECRET_KEY", "").strip()
SERVER_START_TIME = time.time()

# --------- グローバル運営ステート（GM制御） ---------
maintenance_mode: bool = False
double_points_mode: bool = False
global_turn_time_limit: int = 0  # 0=無制限, 15/30=秒数制限
whisper_audit_logs: List[dict] = []  # 内緒モード監査ログ（直近200件）

# --------- 起動時にExcelを省メモリモード（openpyxl read_only）で読み込み ---------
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
    actor = str(row[0]).strip()
    if not actor or actor in ("nan", "NaN", "None"):
        continue
    all_actors.append(actor)
    actor_animes_map.setdefault(actor, [])

    for c_idx, cell in enumerate(row[1:]):
        if cell is None or c_idx >= len(anime_titles_for_char):
            continue
        anime_title = anime_titles_for_char[c_idx]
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
    a1 = str(row[0]).strip()
    if not a1:
        continue
    for j, cell in enumerate(row[1:]):
        if cell is None or j >= len(col_list):
            continue
        a2 = col_list[j]
        if not a2 or a1 == a2:
            continue
        cell_str = str(cell).strip()
        if cell_str in ("-", "", "nan", "NaN"):
            continue
        animes = [x.strip() for x in cell_str.split("`") if x.strip()]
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

del unique_occurrences_full
del coactor_count_map
del anime_max_coactor_map
gc.collect()

print(f"読み込み完了！ (全声優数: {len(all_actors)}名 / 全アニメ数: {len(all_animes)}作)")


def get_first_character(anime: str, actor: str) -> str:
    roles = character_map.get(anime, {}).get(actor, [])
    return roles[0] if roles else ""


def get_db_common_animes(v1: str, v2: str) -> List[str]:
    if v1 == v2:
        return []
    s_key = (v1, v2) if v1 < v2 else (v2, v1)
    return common_animes_db.get(s_key, [])


# --------- 常時起動（Keep-Alive）＆24時間チャット掃除タスク ---------
async def background_maintenance_loop():
    external_url = os.environ.get("RENDER_EXTERNAL_URL", "").rstrip("/")
    health_url = f"{external_url}/health" if external_url else ""
    while True:
        await asyncio.sleep(600)
        try:
            before_len = len(global_chat_messages)
            prune_expired_global_chat()
            if len(global_chat_messages) != before_len:
                await broadcast_global_chat()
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
    asyncio.create_task(background_maintenance_loop())


@app.on_event("shutdown")
async def on_shutdown():
    await db.close_db()


@app.get("/health")
@app.head("/health")
async def health_check():
    return PlainTextResponse("OK")


# --------- グローバル接続ユーザー＆全体チャット管理 ---------
connected_users: Dict[str, dict] = {}
global_chat_messages: List[dict] = []
disconnect_timers: Dict[str, asyncio.Task] = {}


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


def prune_expired_global_chat():
    cutoff = time.time() - GLOBAL_CHAT_TTL_SECONDS
    while global_chat_messages and global_chat_messages[0].get("ts", 0) < cutoff:
        global_chat_messages.pop(0)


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
    if len(whisper_audit_logs) > 200:
        whisper_audit_logs.pop(0)


def add_global_chat(
    client_id: str,
    name: str,
    avatar: str,
    text: str,
    images: Optional[List[str]] = None,
    is_system: bool = False,
    to_client_id: str = "",
    to_name: str = "",
):
    prune_expired_global_chat()
    msg_id = f"gchat_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"
    global_chat_messages.append({
        "msgId": msg_id,
        "clientId": client_id,
        "name": name,
        "avatar": avatar,
        "text": text,
        "images": images or [],
        "isSystem": is_system,
        "toClientId": to_client_id,
        "toName": to_name,
        "time": now_jst_str(),
        "ts": time.time(),
    })
    if to_client_id:
        record_whisper_audit(
            "ロビー全体", client_id, name, to_client_id, to_name, text, len(images or [])
        )
    if len(global_chat_messages) > 150:
        global_chat_messages.pop(0)


def filter_chat_for_client(messages: List[dict], client_id: str) -> List[dict]:
    """
    通常ユーザー：全体メッセージ＋自分宛て・自分送信の内緒メッセージのみ表示
    GM権限ユーザー：全ユーザー間の内緒メッセージもリアルタイム監査表示
    """
    is_gm = bool(connected_users.get(client_id, {}).get("is_gm", False))
    res = []
    for m in messages:
        to_cid = m.get("toClientId", "")
        if not to_cid or to_cid == client_id or m.get("clientId") == client_id or is_gm:
            res.append(m)
    return res[-80:]


async def broadcast_global_chat():
    prune_expired_global_chat()
    for cid, u in list(connected_users.items()):
        ws = u.get("ws")
        if ws:
            try:
                visible = filter_chat_for_client(global_chat_messages, cid)
                await ws.send_text(
                    json.dumps(
                        {"type": "GLOBAL_CHAT_UPDATE", "chatMessages": visible},
                        ensure_ascii=False,
                    )
                )
            except Exception:
                pass


async def broadcast_system_status():
    """メンテナンスモード・2倍期間・ターン制限時間の状態を全クライアントへ配信"""
    payload = json.dumps(
        {
            "type": "SYSTEM_STATUS_UPDATE",
            "maintenanceMode": maintenance_mode,
            "doublePointsMode": double_points_mode,
            "turnTimeLimit": global_turn_time_limit,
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


def get_room_list_data() -> List[dict]:
    res = []
    for rid, room in rooms.items():
        host_name = next((h["name"] for h in room.lobby_humans if h["id"] == room.host_id), "ホスト")
        selected_count = len(room.settings.get("selectedActors") or [])
        custom_count = len(room.custom_actors)
        res.append({
            "roomId": rid,
            "roomName": room.room_name,
            "roomDesc": room.room_desc,
            "hostId": room.host_id,
            "hostName": host_name,
            "phase": room.phase,
            "humanCount": len(room.lobby_humans),
            "aiCount": len(room.ai_configs),
            "endlessMode": bool(room.settings.get("endlessMode", False)),
            "declareMode": bool(room.settings.get("declareMode", False)),
            "isTournament": bool(room.is_tournament),
            "actorCount": selected_count,
            "customActorCount": custom_count,
            "matchCount": room.match_count,
            "eventTitle": room.event_info.get("title", "") if room.event_info else "",
        })
    return res


async def broadcast_room_list():
    payload = json.dumps({"type": "ROOM_LIST", "rooms": get_room_list_data()}, ensure_ascii=False)
    for u in list(connected_users.values()):
        ws = u.get("ws")
        if ws:
            try:
                await ws.send_text(payload)
            except Exception:
                pass


async def broadcast_online_users():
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
        for u in connected_users.values()
        if u.get("ws") is not None
    ]
    payload = json.dumps({"type": "ONLINE_USERS", "users": user_list}, ensure_ascii=False)
    for u in list(connected_users.values()):
        ws = u.get("ws")
        if ws:
            try:
                await ws.send_text(payload)
            except Exception:
                pass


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


async def broadcast_user_login_toast(login_client_id: str, name: str, avatar: str):
    payload = json.dumps(
        {
            "type": "USER_LOGIN_NOTIFY",
            "clientId": login_client_id,
            "name": name,
            "avatar": avatar,
        },
        ensure_ascii=False,
    )
    for cid, u in list(connected_users.items()):
        if cid == login_client_id:
            continue
        ws = u.get("ws")
        if ws:
            try:
                await ws.send_text(payload)
            except Exception:
                pass


def build_public_profile_payload(user_rec: Dict[str, Any]) -> dict:
    cid = user_rec["client_id"]
    online_u = connected_users.get(cid, {})
    st = user_rec.get("stats", {})
    matches = st.get("matches", 0)
    wins = st.get("wins", 0)
    rank_sum = st.get("rank_sum", 0)
    win_rate = round((wins / matches) * 100.0, 1) if matches > 0 else 0.0
    avg_rank = round(rank_sum / matches, 2) if matches > 0 else 0.0

    anime_counts: Dict[str, int] = st.get("anime_counts", {})
    top_animes = sorted(anime_counts.items(), key=lambda x: x[1], reverse=True)[:5]

    actor_counts: Dict[str, int] = st.get("actor_counts", {})
    top_actors = sorted(actor_counts.items(), key=lambda x: x[1], reverse=True)[:5]

    return {
        "clientId": cid,
        "name": online_u.get("name") or user_rec.get("name", ""),
        "avatar": online_u.get("avatar", ""),
        "bio": user_rec.get("bio", ""),
        "equippedTitle": user_rec.get("equipped_title", ""),
        "equippedColor": user_rec.get("equipped_color", "gold"),
        "titles": user_rec.get("titles", []),
        "titleCatalog": db.build_title_progress_catalog(user_rec),
        "transferCode": user_rec.get("transfer_code", ""),
        "loginCount": user_rec.get("login_count", 0),
        "firstLoginAt": user_rec.get("first_login_at", "-"),
        "lastLoginAt": user_rec.get("last_login_at", "-"),
        "isMuted": bool(user_rec.get("is_muted", False)),
        "isBanned": bool(user_rec.get("is_banned", False)),
        "stats": {
            "matches": matches,
            "wins": wins,
            "winRate": win_rate,
            "avgRank": avg_rank,
            "totalTurns": st.get("total_turns", 0),
            "topAnimes": [{"name": k, "count": v} for k, v in top_animes],
            "topActors": [{"name": k, "count": v} for k, v in top_actors],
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
    }


# --------- ルーム管理クラス ---------
class GameRoom:
    def __init__(self, room_id: str, host_id: str, room_name: str, room_desc: str, settings: dict):
        self.room_id = room_id
        self.host_id = host_id
        self.room_name = room_name
        self.room_desc = room_desc
        self.settings = settings
        self.is_tournament: bool = bool(settings.get("isTournament", False))
        self.referee_ids: Set[str] = set()  # 公式大会ルームの観戦審判ID集合
        if self.is_tournament:
            self.referee_ids.add(host_id)

        self.phase = "LOBBY"
        self.connections: Dict[str, WebSocket] = {}
        self.lobby_humans: List[dict] = []
        self.ai_configs: List[dict] = (settings.get("aiList") or [])[:10]
        self.event_info: Optional[dict] = settings.get("eventInfo")
        self.match_count = 0
        self.chat_messages: List[dict] = []
        self.ai_task_running: bool = False
        self.turn_timer_task: Optional[asyncio.Task] = None
        self.turn_deadline_ts: float = 0.0

        self.custom_actors: List[str] = []
        self._sync_custom_actors_from_settings(settings)

        self.players: List[dict] = []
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
        self.logs: List[str] = []
        self.ai_known_sets: Dict[int, Dict[tuple, List[str]]] = {}
        self.ai_co_counts: Dict[int, Dict[str, int]] = {}
        self.ai_ghost_profiles: Dict[int, dict] = {}
        self.turn_history: List[dict] = []
        self.match_telemetry: Dict[str, dict] = {}

    def _sync_custom_actors_from_settings(self, settings: dict):
        raw_custom = settings.get("customActors") or []
        seen_c: Set[str] = set()
        self.custom_actors = []
        for c in raw_custom:
            name_c = str(c).strip()[:60]
            if name_c and name_c not in seen_c:
                seen_c.add(name_c)
                self.custom_actors.append(name_c)

    def update_settings(self, new_settings: dict):
        merged = dict(self.settings)
        if "endlessMode" in new_settings:
            merged["endlessMode"] = bool(new_settings["endlessMode"])
        if "declareMode" in new_settings:
            merged["declareMode"] = bool(new_settings["declareMode"])
        if "startHandSize" in new_settings:
            merged["startHandSize"] = max(1, min(int(new_settings.get("startHandSize", 5)), 20))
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
            "images": images or [],
            "isSystem": is_system,
            "toClientId": to_client_id,
            "toName": to_name,
            "time": now_jst_str(),
        })
        if to_client_id:
            record_whisper_audit(
                f"部屋「{self.room_name}」", client_id, name, to_client_id, to_name, text, len(images or [])
            )
        if len(self.chat_messages) > 120:
            self.chat_messages.pop(0)

    def add_log(self, msg: str):
        self.logs.append(msg)
        if len(self.logs) > 60:
            self.logs.pop(0)

    def _track_human_play(self, client_id: str, hand_card: str, field_card: str, anime: str):
        if not client_id or client_id.startswith("ai_"):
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
        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 20))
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
                    p = self.players[self.current_pid]
                    if p["hand"]:
                        discarded = p["hand"].pop(0)
                        drawn = self.draw_card()
                        if drawn:
                            p["hand"].append(drawn)
                        act_msg = f"⏰ {p['name']}: 時間切れのため強制パス（{discarded}を交換）"
                    else:
                        act_msg = f"⏰ {p['name']}: 時間切れのためスキップ"
                    self.add_log(act_msg)
                    self.set_last_snapshot_action(act_msg)
                    self.check_victory_and_advance()
                    await self.broadcast()
                    asyncio.create_task(run_ai_turns_if_needed(self))
            except asyncio.CancelledError:
                pass

        self.turn_timer_task = asyncio.create_task(_timeout_worker())

    async def start_game(self):
        self.match_count += 1
        self.match_telemetry = {}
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

        # 審判モード（referee_ids）に指定されたユーザーはプレイヤー枠から除外して観戦審判専任にする
        humans = [dict(h) for h in self.lobby_humans if h["id"] not in self.referee_ids]
        random.shuffle(humans)

        self.players = []
        for h in humans:
            self.players.append({
                "id": h["id"],
                "name": h["name"],
                "avatar": h.get("avatar", ""),
                "equippedTitle": h.get("equippedTitle", ""),
                "equippedColor": h.get("equippedColor", "gold"),
                "isAI": False,
                "aiPct": 100.0,
                "ghostTargetId": "",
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
            g_avatar = connected_users.get(gid, {}).get("avatar", "") if gid else ""
            g_title = "👻 再現AI" if gid else ""
            self.players.append({
                "id": f"ai_{idx+1}",
                "name": ai.get("name", f"AI-{idx+1}"),
                "avatar": g_avatar,
                "equippedTitle": g_title,
                "equippedColor": "blue",
                "isAI": True,
                "aiPct": max(0.0, min(float(ai.get("pct", 80)), 100.0)),
                "ghostTargetId": gid,
                "hand": [],
                "usedAnime": [],
                "finished": False,
                "rank": None,
                "leftRoom": False,
            })

        if not self.players:
            self.add_log("⚠️ 対戦参加プレイヤーが0人のため開始できません（審判以外の参加者が必要です）。")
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
                g_stats = ghost_records[gid].get("stats", {})
                anime_counts: Dict[str, int] = g_stats.get("anime_counts", {})
                actor_counts: Dict[str, int] = g_stats.get("actor_counts", {})
                opp = g_stats.get("keep_one_opportunities", 0)
                cnt = g_stats.get("keep_one_count", 0)
                keep_one_rate = (cnt / opp) if opp > 0 else 0.5

                self.ai_ghost_profiles[pid] = {
                    "anime_counts": anime_counts,
                    "actor_counts": actor_counts,
                    "keep_one_rate": keep_one_rate,
                }

                fav_actors: Set[str] = set(actor_counts.keys())
                for fav_anime in anime_counts.keys():
                    fav_actors.update(character_map.get(fav_anime, {}).keys())

                known_map_set: Dict[tuple, Set[str]] = {}
                for a1 in self.voice_actors:
                    entries = actor_coappear_base.get(a1)
                    if not entries:
                        continue
                    a1_fav = a1 in fav_actors
                    for a2, anime, p_base in entries:
                        if a2 not in va_set:
                            continue
                        used_cnt = anime_counts.get(anime, 0)
                        if used_cnt >= 1:
                            prob = min(99.0, 88.0 + used_cnt * 4.0)
                        elif a1_fav or (a2 in fav_actors):
                            prob = (pct * 0.85) * p_base
                        else:
                            prob = (pct * 0.45) * p_base

                        if rand() * 100.0 < prob:
                            known_map_set.setdefault((a1, a2), set()).add(anime)

                self.ai_known_sets[pid] = {k: sorted(list(v)) for k, v in known_map_set.items()}
                co_counter: Dict[str, int] = {va: 0 for va in self.voice_actors}
                for x1, x2 in known_map_set.keys():
                    co_counter[x1] += 1
                    co_counter[x2] += 1
                self.ai_co_counts[pid] = co_counter
                continue

            if pct >= 100.0:
                if full_co_counter is None:
                    full_co_counter = {
                        va: len(actor_total_coactors.get(va, set()) & va_set)
                        for va in self.voice_actors
                    }
                self.ai_co_counts[pid] = full_co_counter
                continue

            known_map_set = {}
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
        self.turn_history = []
        self.turn = 1
        self.current_pid = 0
        self.acted_in_round = False
        self.last_changed_field_idx = None

        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 20))
        for p in self.players:
            p["hand"] = [c for _ in range(start_hand) if (c := self.draw_card())]

        self.field = [c for _ in range(3) if (c := self.draw_card())]
        self.phase = "PLAYING"
        mode_label = "宣言モード" if self.settings.get("declareMode", False) else "選択モード"
        custom_note = f" / 一時カード: {len(self.custom_actors)}枚" if self.custom_actors else ""
        tourney_note = "【🏆 公式大会試合】" if self.is_tournament else ""
        self.add_log(
            f"{tourney_note}第{self.match_count}戦 開始！（{mode_label} / 使用カード: {len(self.voice_actors)}枚{custom_note} / 残り山札: {len(self.deck)}枚）"
        )
        self.record_turn_snapshot()
        self.schedule_turn_timer()

    def get_state_for_client(self, client_id: str) -> dict:
        my_pid = next(
            (i for i, p in enumerate(self.players) if p["id"] == client_id and not p.get("leftRoom")),
            -1,
        )
        is_gm_user = bool(connected_users.get(client_id, {}).get("is_gm", False))
        is_referee = client_id in self.referee_ids or is_gm_user

        can_see_all_hands = (
            self.phase == "RESULT"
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

        return {
            "type": "STATE",
            "roomId": self.room_id,
            "roomName": self.room_name,
            "roomDesc": self.room_desc,
            "hostId": self.host_id,
            "phase": self.phase,
            "matchCount": self.match_count,
            "canSeeAllHands": can_see_all_hands,
            "isTournament": self.is_tournament,
            "refereeIds": list(self.referee_ids),
            "eventInfo": self.event_info,
            "turnRemainingSec": rem_seconds,
            "settings": {
                "endlessMode": bool(self.settings.get("endlessMode", False)),
                "declareMode": bool(self.settings.get("declareMode", False)),
                "startHandSize": self.settings.get("startHandSize", 5),
                "extraCard": self.settings.get("extraCard", 3),
                "selectedCount": len(self.settings.get("selectedActors") or []),
                "selectedActors": self.settings.get("selectedActors") or [],
                "customActors": self.custom_actors,
                "aiList": self.ai_configs,
            },
            "lobbyHumans": self.lobby_humans,
            "aiConfigs": self.ai_configs,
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
            "chatMessages": filter_chat_for_client(self.chat_messages, client_id),
            "turnHistory": self.turn_history if self.phase == "RESULT" else [],
        }

    async def broadcast(self):
        for cid, ws in list(self.connections.items()):
            try:
                await ws.send_text(json.dumps(self.get_state_for_client(cid), ensure_ascii=False))
            except Exception:
                pass
        await broadcast_online_users()
        await broadcast_room_list()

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

    async def _persist_match_results(self):
        try:
            human_players = [p for p in self.players if not p["isAI"]]
            if not human_players:
                return

            is_pvp = len(human_players) >= 2
            mult = 2 if double_points_mode else 1

            boss_rank = 999
            if self.event_info:
                target_gid = self.event_info.get("target_client_id", "")
                for p in self.players:
                    if p["isAI"] and p.get("ghostTargetId") == target_gid:
                        boss_rank = p.get("rank") or 999
                        break

            for p in human_players:
                cid = p["id"]
                rank = p.get("rank") or len(self.players)
                is_win = (rank == 1 and not p.get("leftRoom"))

                user_rec = await db.get_or_create_user(cid, p["name"])
                st = user_rec["stats"]

                if is_pvp:
                    st["matches"] = st.get("matches", 0) + mult
                    if is_win:
                        st["wins"] = st.get("wins", 0) + mult
                    st["rank_sum"] = st.get("rank_sum", 0) + rank

                tel = self.match_telemetry.get(cid, {})
                st["total_turns"] = st.get("total_turns", 0) + tel.get("turns", 0)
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
                            if not user_rec.get("equipped_title"):
                                user_rec["equipped_title"] = reward_label
                                user_rec["equipped_color"] = "red"
                            self.add_log(f"🎉 {p['name']} がイベント報酬称号『{reward_label}』を獲得しました！")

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

            if not is_pvp:
                self.add_log("※ AIのみとの対戦のため、対戦回数・優勝回数はカウントされません。")
        except Exception as e:
            print(f"戦績保存エラー: {e}")
            traceback.print_exc()

    def finish_game_and_assign_ranks(self, reason_log: str):
        if self.turn_timer_task and not self.turn_timer_task.done():
            self.turn_timer_task.cancel()
        self.turn_deadline_ts = 0.0

        active = [x for x in self.players if not x["finished"] and not x.get("leftRoom")]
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
        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 20))
        extra_card = max(1, min(int(self.settings.get("extraCard", 3)), 15))
        end_limit = start_hand + extra_card
        n = len(self.players)

        p = self.players[self.current_pid]
        if not endless and len(p["hand"]) == 0 and not p["finished"] and not p.get("leftRoom"):
            p["finished"] = True
            p["rank"] = sum(1 for x in self.players if x["finished"] and not x.get("leftRoom"))
            self.add_log(f"🏆 {p['name']} が手札を使い切り {p['rank']}位 で上がり！")

        if endless:
            drawn = self.draw_card()
            if drawn:
                p["hand"].append(drawn)
            if len(p["hand"]) >= end_limit and not p["finished"] and not p.get("leftRoom"):
                p["finished"] = True
                p["rank"] = sum(1 for x in self.players if x["finished"] and not x.get("leftRoom"))
                self.add_log(f"💀 上限 {end_limit} 枚到達: {p['name']} が脱落 ({p['rank']}位)")

            if self.is_deck_completely_empty():
                self.finish_game_and_assign_ranks("📭 山札（リフル上限含む）がなくなったためゲーム終了！")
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
                            self.add_log(f"⏭️ 全員スキップ: 場の {old_c} に {new_c} を重ねました！")
                    if self.is_deck_completely_empty() and endless:
                        self.finish_game_and_assign_ranks("📭 山札（リフル上限含む）がなくなったためゲーム終了！")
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
        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 20))
        end_limit = start_hand + max(1, min(int(self.settings.get("extraCard", 3)), 15))

        ghost_prof = self.ai_ghost_profiles.get(pid)
        fav_animes: Dict[str, int] = ghost_prof["anime_counts"] if ghost_prof else {}
        fav_actors: Dict[str, int] = ghost_prof["actor_counts"] if ghost_prof else {}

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
            base_score += (total_va - co_cnt) * 0.1

            if fav_actors:
                base_score += min(5.0, fav_actors.get(h, 0) * 0.4)

            for f_idx, fc in enumerate(self.field):
                valid = self.find_common_anime(h, fc, pid)
                if not valid:
                    continue

                chosen_anime = valid[0]
                anime_bonus = 0.0
                if fav_animes:
                    chosen_anime = max(valid, key=lambda a: fav_animes.get(a, 0))
                    anime_bonus = min(15.0, fav_animes.get(chosen_anime, 0) * 1.5)

                score = base_score + anime_bonus
                if score > best_score:
                    best_score = score
                    best_move = (h, f_idx, chosen_anime)

        if best_move:
            h, f_idx, anime = best_move
            target = self.field[f_idx]
            r1 = get_first_character(anime, h) or "？"
            r2 = get_first_character(anime, target) or "？"
            is_signature = bool(fav_animes and fav_animes.get(anime, 0) >= 2)
            sig_tag = " ✨(得意作!)" if is_signature else ""
            act_msg = f"{p['name']}: {h}（{r1}）を {target}（{r2}）に重ね『{anime}』を宣言{sig_tag}"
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
                    hand.pop(discard_scores[0][1])
                    drawn = self.draw_card()
                    if drawn:
                        hand.append(drawn)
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


async def run_ai_turns_if_needed(room: GameRoom):
    if room.ai_task_running:
        return
    room.ai_task_running = True
    try:
        while room.phase == "PLAYING" and room.players[room.current_pid]["isAI"]:
            await asyncio.sleep(0.35)
            if room.phase != "PLAYING" or not room.players[room.current_pid]["isAI"]:
                break
            room.execute_ai_single_step()
            await room.broadcast()
    finally:
        room.ai_task_running = False


async def dissolve_room_by_gm(room: GameRoom, reason: str = "👑 GM権限によりルームが解散されました。"):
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
            room.add_log(f"🚪 {p['name']} がルームを退出しました（最下位扱い）。")

    leavers = [x for x in room.players if x.get("leftRoom")]
    if leavers:
        non_leaver_count = sum(1 for x in room.players if not x.get("leftRoom"))
        for lv in leavers:
            lv["rank"] = non_leaver_count + 1

    if kicked_by_gm:
        room.add_chat("system", "システム", "", f"🚫 GM権限により {leaver_name} さんが退室させられました", is_system=True)
    else:
        room.add_chat("system", "システム", "", f"🚪 {leaver_name} さんが退室しました", is_system=True)

    if room.host_id == client_id and room.lobby_humans:
        room.host_id = room.lobby_humans[0]["id"]
        new_host_name = room.lobby_humans[0]["name"]
        room.add_chat("system", "システム", "", f"👑 {new_host_name} さんが新しいホストになりました", is_system=True)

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


async def schedule_auto_leave_on_disconnect(client_id: str, room_id: str):
    try:
        await asyncio.sleep(DISCONNECT_GRACE_SECONDS)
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


@app.get("/")
async def index():
    return FileResponse(STATIC_DIR / "index.html")


@app.get("/api/meta")
async def get_meta():
    return {
        "totalActors": len(all_actors),
        "actors": all_actors,
        "actorAnimes": actor_animes_map,
        "allAnimes": all_animes,
    }


@app.websocket("/ws")
async def websocket_endpoint(ws: WebSocket):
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
                    await ws.send_text('{"type":"PONG"}')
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

                    if GM_SECRET_KEY and gm_key_attempt == GM_SECRET_KEY:
                        is_gm_session = True

                    # 初回ロード時はログイン回数＋最終ログイン日時を記録
                    user_rec = await db.get_or_create_user(client_id, name, record_login=is_first_login)

                    if user_rec.get("is_banned") and not is_gm_session:
                        await ws.send_text(
                            json.dumps(
                                {
                                    "type": "ERROR",
                                    "message": "🚫 このアカウントは管理者によりアクセス制限されています。",
                                },
                                ensure_ascii=False,
                            )
                        )
                        continue

                    existing = connected_users.get(client_id)
                    room_id = existing.get("room_id") if existing else None
                    if room_id and room_id not in rooms:
                        room_id = None

                    connected_users[client_id] = {
                        "id": client_id,
                        "name": name,
                        "avatar": avatar,
                        "equipped_title": user_rec.get("equipped_title", ""),
                        "equipped_color": user_rec.get("equipped_color", "gold"),
                        "bio": user_rec.get("bio", ""),
                        "is_muted": bool(user_rec.get("is_muted", False)),
                        "is_banned": bool(user_rec.get("is_banned", False)),
                        "ws": ws,
                        "room_id": room_id,
                        "is_gm": is_gm_session,
                    }

                    prune_expired_global_chat()
                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "MY_PROFILE_DATA",
                                "profile": build_public_profile_payload(user_rec),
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
                            },
                            ensure_ascii=False,
                        )
                    )
                    await ws.send_text(
                        json.dumps(
                            {"type": "GLOBAL_CHAT_UPDATE", "chatMessages": filter_chat_for_client(global_chat_messages, client_id)},
                            ensure_ascii=False,
                        )
                    )
                    await ws.send_text(
                        json.dumps({"type": "ROOM_LIST", "rooms": get_room_list_data()}, ensure_ascii=False)
                    )
                    active_events = await db.get_active_ghost_events()
                    await ws.send_text(
                        json.dumps({"type": "GHOST_EVENTS_UPDATE", "events": active_events}, ensure_ascii=False)
                    )
                    featured_decks = await db.get_featured_decks()
                    await ws.send_text(
                        json.dumps({"type": "FEATURED_DECKS_UPDATE", "decks": featured_decks}, ensure_ascii=False)
                    )

                    if room_id and room_id in rooms:
                        r = rooms[room_id]
                        r.connections[client_id] = ws
                        current_room = r
                        for h in r.lobby_humans:
                            if h["id"] == client_id:
                                h["name"] = name
                                h["avatar"] = avatar
                                h["equippedTitle"] = user_rec.get("equipped_title", "")
                                h["equippedColor"] = user_rec.get("equipped_color", "gold")
                        await r.broadcast()
                    await broadcast_online_users()
                    if is_first_login:
                        await broadcast_user_login_toast(client_id, name, avatar)
                    continue

                if action == "UPDATE_PROFILE":
                    if not client_id:
                        client_id = str(data.get("clientId", "")).strip()
                    name = data.get("playerName", "").strip() or f"プレイヤー_{client_id[-4:]}"
                    avatar = data.get("avatar", "")[:35000]
                    user_rec = await db.get_or_create_user(client_id, name)

                    if "bio" in data:
                        user_rec["bio"] = str(data.get("bio", "")).strip()[:80]
                    if "equippedTitle" in data:
                        req_title = str(data.get("equippedTitle", "")).strip()
                        matched_t = next((t for t in user_rec.get("titles", []) if t["label"] == req_title), None)
                        if req_title == "":
                            user_rec["equipped_title"] = ""
                            user_rec["equipped_color"] = "gold"
                        elif matched_t:
                            user_rec["equipped_title"] = req_title
                            user_rec["equipped_color"] = matched_t.get("color", "gold")

                    await db.save_user(user_rec)

                    if client_id in connected_users:
                        connected_users[client_id]["name"] = name
                        connected_users[client_id]["avatar"] = avatar
                        connected_users[client_id]["bio"] = user_rec["bio"]
                        connected_users[client_id]["equipped_title"] = user_rec["equipped_title"]
                        connected_users[client_id]["equipped_color"] = user_rec.get("equipped_color", "gold")

                    await ws.send_text(
                        json.dumps(
                            {
                                "type": "MY_PROFILE_DATA",
                                "profile": build_public_profile_payload(user_rec),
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
                                p["avatar"] = avatar
                                p["equippedTitle"] = user_rec["equipped_title"]
                                p["equippedColor"] = user_rec.get("equipped_color", "gold")
                        await current_room.broadcast()
                    else:
                        await broadcast_online_users()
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
                                "profile": build_public_profile_payload(target_rec),
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "SET_TRANSFER_CODE":
                    new_code = str(data.get("code", "")).strip()
                    if GM_SECRET_KEY and new_code == GM_SECRET_KEY:
                        is_gm_session = True
                        if client_id in connected_users:
                            connected_users[client_id]["is_gm"] = True
                        await ws.send_text(json.dumps({"type": "GM_VERIFIED", "ok": True}, ensure_ascii=False))
                        await broadcast_global_chat()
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
                                "profile": build_public_profile_payload(user_rec),
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "RECOVER_BY_TRANSFER_CODE":
                    code = str(data.get("code", "")).strip()
                    found = await db.find_user_by_transfer_code(code)
                    if not found:
                        await ws.send_text(
                            json.dumps(
                                {
                                    "type": "TRANSFER_RESULT",
                                    "ok": False,
                                    "message": "該当する引き継ぎコードが見つかりません。",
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
                                    "profile": build_public_profile_payload(found),
                                },
                                ensure_ascii=False,
                            )
                        )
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
                    if not target_rec.get("equipped_title"):
                        target_rec["equipped_title"] = label
                        target_rec["equipped_color"] = color
                    await db.save_user(target_rec)

                    if target_id in connected_users:
                        connected_users[target_id]["equipped_title"] = target_rec["equipped_title"]
                        connected_users[target_id]["equipped_color"] = target_rec.get("equipped_color", "gold")
                        t_ws = connected_users[target_id].get("ws")
                        if t_ws:
                            try:
                                await t_ws.send_text(
                                    json.dumps(
                                        {
                                            "type": "MY_PROFILE_DATA",
                                            "profile": build_public_profile_payload(target_rec),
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
                                "profile": build_public_profile_payload(target_rec),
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
                    removed_label = next((t["label"] for t in target_rec["titles"] if t["id"] == title_id), "")
                    target_rec["titles"] = [t for t in target_rec["titles"] if t["id"] != title_id]
                    if removed_label and target_rec.get("equipped_title") == removed_label:
                        target_rec["equipped_title"] = target_rec["titles"][0]["label"] if target_rec["titles"] else ""
                        target_rec["equipped_color"] = target_rec["titles"][0].get("color", "gold") if target_rec["titles"] else "gold"
                    await db.save_user(target_rec)

                    if target_id in connected_users:
                        connected_users[target_id]["equipped_title"] = target_rec["equipped_title"]
                        connected_users[target_id]["equipped_color"] = target_rec.get("equipped_color", "gold")
                        t_ws = connected_users[target_id].get("ws")
                        if t_ws:
                            try:
                                await t_ws.send_text(
                                    json.dumps(
                                        {
                                            "type": "MY_PROFILE_DATA",
                                            "profile": build_public_profile_payload(target_rec),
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
                                "profile": build_public_profile_payload(target_rec),
                            },
                            ensure_ascii=False,
                        )
                    )
                    await broadcast_online_users()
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
                                "rooms": get_room_list_data(),
                                "metrics": get_server_metrics(),
                            },
                            ensure_ascii=False,
                        )
                    )
                    continue

                if action == "GM_ANNOUNCEMENT" and is_gm_session:
                    ann_text = str(data.get("text", "")).strip()[:300]
                    if ann_text:
                        add_global_chat("gm", "👑 GM運営通知", "", f"📢 【運営お知らせ】{ann_text}", is_system=False)
                        await broadcast_global_chat()
                        for r in list(rooms.values()):
                            r.add_chat("gm", "👑 GM運営通知", "", f"📢 【運営お知らせ】{ann_text}", is_system=False)
                            await r.broadcast_chat_only()
                        payload = json.dumps(
                            {
                                "type": "TOAST_ALERT",
                                "title": "📢 GM運営アナウンス",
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
                        global_chat_messages[:] = [m for m in global_chat_messages if m.get("msgId") != target_mid]
                        await broadcast_global_chat()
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
                                        {"type": "TOAST_ALERT", "title": "退室通知", "body": "🚫 GM権限によりルームから退室させられました。"},
                                        ensure_ascii=False,
                                    )
                                )
                            except Exception:
                                pass
                        await remove_user_from_room(target_uid, target_r, kicked_by_gm=True)
                    continue

                if action == "GM_TOGGLE_USER_PENALTY" and is_gm_session:
                    target_uid = str(data.get("targetClientId", "")).strip()
                    p_type = str(data.get("penaltyType", "")).strip()  # "mute" or "ban"
                    if target_uid and target_uid != client_id:
                        t_rec = await db.get_or_create_user(target_uid)
                        if p_type == "mute":
                            t_rec["is_muted"] = not bool(t_rec.get("is_muted", False))
                            if target_uid in connected_users:
                                connected_users[target_uid]["is_muted"] = t_rec["is_muted"]
                        elif p_type == "ban":
                            t_rec["is_banned"] = not bool(t_rec.get("is_banned", False))
                            if target_uid in connected_users:
                                connected_users[target_uid]["is_banned"] = t_rec["is_banned"]
                                if t_rec["is_banned"] and connected_users[target_uid].get("ws"):
                                    try:
                                        await connected_users[target_uid]["ws"].send_text(
                                            json.dumps({"type": "ERROR", "message": "🚫 管理者によりアクセスが制限されました。"}, ensure_ascii=False)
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
                    global maintenance_mode, double_points_mode, global_turn_time_limit
                    if "maintenanceMode" in data:
                        maintenance_mode = bool(data["maintenanceMode"])
                    if "doublePointsMode" in data:
                        double_points_mode = bool(data["doublePointsMode"])
                    if "turnTimeLimit" in data:
                        global_turn_time_limit = max(0, min(int(data["turnTimeLimit"]), 120))
                    await broadcast_system_status()
                    continue

                if action == "GM_ROOM_CONTROL" and is_gm_session and current_room:
                    cmd = str(data.get("command", "")).strip()
                    if cmd == "FORCE_SKIP_TURN" and current_room.phase == "PLAYING":
                        p = current_room.players[current_room.current_pid]
                        if p["hand"]:
                            discarded = p["hand"].pop(0)
                            drawn = current_room.draw_card()
                            if drawn:
                                p["hand"].append(drawn)
                            act_msg = f"👑 GM権限: {p['name']} の手番を強制スキップ（{discarded}交換）"
                        else:
                            act_msg = f"👑 GM権限: {p['name']} の手番を強制スキップ"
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
                        current_room.add_log("👑 GM権限により場のカード3枚がすべて入れ替えられました！")
                        await current_room.broadcast()
                    elif cmd == "SET_FIELD_CARD" and current_room.phase == "PLAYING":
                        f_idx = int(data.get("fieldIdx", 0))
                        new_actor = str(data.get("actorName", "")).strip()
                        if 0 <= f_idx < len(current_room.field) and new_actor:
                            old_a = current_room.field[f_idx]
                            current_room.field[f_idx] = new_actor
                            current_room.last_changed_field_idx = f_idx
                            current_room.add_log(f"👑 GM権限により場の「{old_a}」が「{new_actor}」に変更されました！")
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

                # ========== 通常チャット送信 ==========
                if action == "SEND_CHAT":
                    if connected_users.get(client_id, {}).get("is_muted") and not is_gm_session:
                        await ws.send_text(
                            json.dumps({"type": "ERROR", "message": "🔇 現在チャット発言が制限されています。"}, ensure_ascii=False)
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
                    if to_cid:
                        to_name = connected_users.get(to_cid, {}).get("name") or str(data.get("toName", "相手")).strip()

                    if text or images:
                        u = connected_users.get(client_id, {})
                        name = u.get("name") or data.get("playerName", "プレイヤー")
                        avatar = u.get("avatar", "")

                        if text.lower().startswith("@gm ") or text.lower() == "@gm" or text.startswith("＠GM ") or text.startswith("＠gm "):
                            gm_body = text[3:].strip() if len(text) > 3 else ""
                            if gm_body:
                                await db.add_gm_message(client_id, name, gm_body)
                                await ws.send_text(
                                    json.dumps(
                                        {
                                            "type": "GM_MSG_SENT_OK",
                                            "message": "📩 GM（ゲームマスター）宛てにメッセージを送信しました！",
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

                        if current_room:
                            current_room.add_chat(
                                client_id, name, avatar, text, images=images, is_system=False,
                                to_client_id=to_cid, to_name=to_name
                            )
                            await current_room.broadcast_chat_only()
                        else:
                            add_global_chat(
                                client_id, name, avatar, text, images=images, is_system=False,
                                to_client_id=to_cid, to_name=to_name
                            )
                            await broadcast_global_chat()
                    continue

                if action == "CREATE_ROOM":
                    if maintenance_mode and not is_gm_session:
                        await ws.send_text(
                            json.dumps(
                                {"type": "ERROR", "message": "🚧 現在メンテナンスモード中のため新規ルーム作成を一時停止しています。"},
                                ensure_ascii=False,
                            )
                        )
                        continue

                    if not client_id:
                        client_id = str(data.get("clientId", "")).strip()
                    cancel_disconnect_timer(client_id)

                    name = data.get("playerName", "").strip() or f"プレイヤー_{client_id[-4:]}"
                    avatar = data.get("avatar", "")[:35000]

                    existing_hosted = next((r for r in rooms.values() if r.host_id == client_id), None)
                    if existing_hosted and not is_gm_session:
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

                    settings = data.get("settings") or {}
                    if settings.get("isTournament") and not is_gm_session:
                        settings["isTournament"] = False

                    raw_ai_list = (settings.get("aiList") or [])[:10]
                    active_events = await db.get_active_ghost_events()
                    event_target_ids = {ev["target_client_id"] for ev in active_events}
                    sanitized_ai = []
                    for idx_a, ai_cfg in enumerate(raw_ai_list):
                        gid = str(ai_cfg.get("ghostTargetId") or "").strip()
                        if gid and gid != client_id and not is_gm_session and gid not in event_target_ids:
                            gid = ""
                        sanitized_ai.append({
                            "name": str(ai_cfg.get("name") or f"AI-{idx_a+1}")[:30],
                            "pct": max(1.0, min(float(ai_cfg.get("pct", 80)), 100.0)),
                            "ghostTargetId": gid,
                        })
                    settings["aiList"] = sanitized_ai

                    room_name = str(settings.get("roomName", "")).strip()[:40] or f"{name}の部屋"
                    room_desc = str(settings.get("roomDesc", "")).strip()[:100]

                    user_rec = await db.get_or_create_user(client_id, name)
                    eq_title = user_rec.get("equipped_title", "")
                    eq_color = user_rec.get("equipped_color", "gold")

                    rid = gen_room_id()
                    room = GameRoom(rid, client_id, room_name, room_desc, settings)
                    room.connections[client_id] = ws
                    room.lobby_humans.append({
                        "id": client_id,
                        "name": name,
                        "avatar": avatar,
                        "equippedTitle": eq_title,
                        "equippedColor": eq_color,
                    })
                    room.add_chat("system", "システム", "", f"🟢 {name} さんがルームを作成・入室しました", is_system=True)
                    rooms[rid] = room
                    current_room = room
                    connected_users[client_id] = {
                        "id": client_id,
                        "name": name,
                        "avatar": avatar,
                        "equipped_title": eq_title,
                        "equipped_color": eq_color,
                        "bio": user_rec.get("bio", ""),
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
                    cancel_disconnect_timer(client_id)

                    rid = data.get("roomId", "").strip()
                    name = data.get("playerName", "").strip() or f"プレイヤー_{client_id[-4:]}"
                    avatar = data.get("avatar", "")[:35000]
                    room = rooms.get(rid)
                    if not room:
                        await ws.send_text(json.dumps({"type": "ERROR", "message": "選択したルームはすでに解散されました。"}, ensure_ascii=False))
                        await ws.send_text(json.dumps({"type": "ROOM_LIST", "rooms": get_room_list_data()}, ensure_ascii=False))
                        continue

                    if current_room and current_room.room_id != rid and current_room.room_id in rooms:
                        await remove_user_from_room(client_id, current_room)
                        current_room = None

                    user_rec = await db.get_or_create_user(client_id, name)
                    eq_title = user_rec.get("equipped_title", "")
                    eq_color = user_rec.get("equipped_color", "gold")

                    room.connections[client_id] = ws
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
                            room.add_log(f"👀 {name} が途中参加（観戦モード／次戦から参戦）しました！")
                            room.add_chat("system", "システム", "", f"🟢 {name} さんが入室しました（観戦・次戦から参加）", is_system=True)
                        else:
                            room.add_chat("system", "システム", "", f"🟢 {name} さんが入室しました", is_system=True)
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
                            if client_id in connected_users:
                                connected_users[client_id]["room_id"] = rid
                            if was_disconnected and name:
                                room.add_chat("system", "システム", "", f"🔄 {name} さんが再接続しました", is_system=True)
                                await room.broadcast_chat_only()
                            await ws.send_text(json.dumps(room.get_state_for_client(client_id), ensure_ascii=False))
                            await broadcast_online_users()
                            continue
                    await ws.send_text('{"type":"SESSION_EXPIRED"}')

                elif action in ("START_GAME", "RESTART_GAME") and current_room:
                    if client_id == current_room.host_id or is_gm_session:
                        if isinstance(data.get("settings"), dict):
                            current_room.update_settings(data["settings"])
                            current_room.add_chat("system", "システム", "", "⚙️ ホストが次戦のルール・使用カード設定を更新しました", is_system=True)
                        await current_room.start_game()
                        await current_room.broadcast()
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
                    if p["id"] != client_id:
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
                        current_room.add_log(act_msg)
                        current_room.set_last_snapshot_action(act_msg)
                        current_room.used_anime.add(anime)
                        p["usedAnime"].append(anime)
                        current_room._track_human_play(client_id, hand_card, target, anime)

                        # DB未登録の共演組み合わせなら自動収集ログに記録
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
                            display_anime = "未登録作品（強制出し）"
                            act_msg = f"{p['name']}: {hand_card} を {target} に重ね『{display_anime}』を宣言"
                            current_room.add_log(act_msg)
                            current_room.set_last_snapshot_action(act_msg)
                            p["usedAnime"].append(f"{hand_card}×{target}(未登録)")
                            current_room._track_human_play(client_id, hand_card, target, "")
                            asyncio.create_task(db.add_unregistered_log(hand_card, target, "（強制出し・作品名未入力）", p["name"]))
                        else:
                            r1 = get_first_character(anime, hand_card) or "？"
                            r2 = get_first_character(anime, target) or "？"
                            act_msg = f"{p['name']}: {hand_card}（{r1}）を {target}（{r2}）に重ね『{anime}』を宣言"
                            current_room.add_log(act_msg)
                            current_room.set_last_snapshot_action(act_msg)
                            current_room.used_anime.add(anime)
                            p["usedAnime"].append(anime)
                            current_room._track_human_play(client_id, hand_card, target, anime)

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
                    if p["id"] != client_id:
                        continue
                    mode = data.get("mode", "EXCHANGE")
                    hand_len_before = len(p["hand"])
                    if mode == "KEEP" and hand_len_before == 1:
                        act_msg = f"{p['name']}: 手札1枚のため保持してスキップ"
                        current_room.add_log(act_msg)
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
                            current_room.add_log(act_msg)
                            current_room.set_last_snapshot_action(act_msg)
                            current_room._track_human_pass(client_id, hand_len_before, kept_one=False)
                    current_room.check_victory_and_advance()
                    await current_room.broadcast()
                    asyncio.create_task(run_ai_turns_if_needed(current_room))

            except Exception as inner_err:
                print(f"WSメッセージ処理エラー ({data.get('action')}): {inner_err}")
                traceback.print_exc()

    except WebSocketDisconnect:
        if current_room and current_room.connections.get(client_id) is ws:
            del current_room.connections[client_id]
            u_info = connected_users.get(client_id, {})
            disc_name = u_info.get("name", "")
            if disc_name:
                current_room.add_chat(
                    "system",
                    "システム",
                    "",
                    f"📴 {disc_name} さんの接続が切れました（3分以内に再接続しない場合自動退室します）",
                    is_system=True,
                )
                await current_room.broadcast_chat_only()

            cancel_disconnect_timer(client_id)
            disconnect_timers[client_id] = asyncio.create_task(
                schedule_auto_leave_on_disconnect(client_id, current_room.room_id)
            )

        if client_id in connected_users and connected_users[client_id].get("ws") is ws:
            if current_room and current_room.room_id in rooms:
                connected_users[client_id]["ws"] = None
            else:
                del connected_users[client_id]
            await broadcast_online_users()


app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("server:app", host="0.0.0.0", port=8000, reload=False)