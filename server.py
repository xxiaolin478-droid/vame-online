import asyncio
import datetime
import gc
import json
import os
import random
import string
import urllib.request
from pathlib import Path
from typing import Dict, List, Optional, Set

import openpyxl
from fastapi import FastAPI, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse, PlainTextResponse
from fastapi.staticfiles import StaticFiles

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
COAPPEAR_FILE = BASE_DIR / "共演表.xlsx"
CHARACTER_FILE = BASE_DIR / "キャラ表2.xlsx"

DISCONNECT_GRACE_SECONDS = 180  # 3分間継続切断で自動退室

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

# 無向キー (min(a1, a2), max(a1, a2)) に統一して検索を高速化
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

# AI知識抽選用の基礎確率テーブル（a1 < a2 のみ格納して重複排除＆半減）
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


# --------- 常時起動（Keep-Alive）用バックグラウンドタスク ---------
async def keep_alive_loop():
    """Render等のスリープ対策：外部URLが設定されていれば10分ごとに自身の/healthへアクセス"""
    external_url = os.environ.get("RENDER_EXTERNAL_URL", "").rstrip("/")
    if not external_url:
        return
    health_url = f"{external_url}/health"
    while True:
        await asyncio.sleep(600)  # 10分間隔
        try:
            await asyncio.to_thread(urllib.request.urlopen, health_url, timeout=10)
        except Exception:
            pass


@app.on_event("startup")
async def on_startup():
    asyncio.create_task(keep_alive_loop())


@app.get("/health")
@app.head("/health")
async def health_check():
    """外部監視サービス（UptimeRobot等）からの定期アクセス受け口"""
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


def add_global_chat(client_id: str, name: str, avatar: str, text: str, image: str = "", is_system: bool = False):
    global_chat_messages.append({
        "clientId": client_id,
        "name": name,
        "avatar": avatar,
        "text": text,
        "image": image,
        "isSystem": is_system,
        "time": now_jst_str(),
    })
    if len(global_chat_messages) > 80:
        global_chat_messages.pop(0)


async def broadcast_global_chat():
    payload = json.dumps(
        {"type": "GLOBAL_CHAT_UPDATE", "chatMessages": global_chat_messages},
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
            "actorCount": selected_count,
            "customActorCount": custom_count,
            "matchCount": room.match_count,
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


# --------- ルーム管理クラス ---------
class GameRoom:
    def __init__(self, room_id: str, host_id: str, room_name: str, room_desc: str, settings: dict):
        self.room_id = room_id
        self.host_id = host_id
        self.room_name = room_name
        self.room_desc = room_desc
        self.settings = settings
        self.phase = "LOBBY"
        self.connections: Dict[str, WebSocket] = {}
        self.lobby_humans: List[dict] = []
        self.ai_configs: List[dict] = (settings.get("aiList") or [])[:10]
        self.match_count = 0
        self.chat_messages: List[dict] = []
        self.ai_task_running: bool = False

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
        self.turn_history: List[dict] = []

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

    def add_chat(self, client_id: str, name: str, avatar: str, text: str, image: str = "", is_system: bool = False):
        self.chat_messages.append({
            "clientId": client_id,
            "name": name,
            "avatar": avatar,
            "text": text,
            "image": image,
            "isSystem": is_system,
            "time": now_jst_str(),
        })
        if len(self.chat_messages) > 80:
            self.chat_messages.pop(0)

    def add_log(self, msg: str):
        self.logs.append(msg)
        if len(self.logs) > 60:
            self.logs.pop(0)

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
        # 人間、または知識率100%のAIは共通DBを直接参照
        if not player["isAI"] or player["aiPct"] >= 100.0:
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

        # 振り返り表示に必要な「その手番のプレイヤー情報」だけを軽量保存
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

    def start_game(self):
        self.match_count += 1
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

        humans = [dict(h) for h in self.lobby_humans]
        random.shuffle(humans)

        self.players = []
        for h in humans:
            self.players.append({
                "id": h["id"],
                "name": h["name"],
                "avatar": h.get("avatar", ""),
                "isAI": False,
                "aiPct": 100.0,
                "hand": [],
                "usedAnime": [],
                "finished": False,
                "rank": None,
                "leftRoom": False,
            })

        for idx, ai in enumerate(self.ai_configs):
            self.players.append({
                "id": f"ai_{idx+1}",
                "name": ai.get("name", f"AI-{idx+1}"),
                "avatar": "",
                "isAI": True,
                "aiPct": max(0.0, min(float(ai.get("pct", 80)), 100.0)),
                "hand": [],
                "usedAnime": [],
                "finished": False,
                "rank": None,
                "leftRoom": False,
            })

        # 高速化されたAI知識マップ＆共演相手数キャッシュ生成
        self.ai_known_sets = {}
        self.ai_co_counts = {}
        va_set = self.voice_actors_set
        rand = random.random  # ローカル変数バインディングでループ高速化

        # 知識率100%AI用の共演カウントキャッシュ（全100%AIで共有可能）
        full_co_counter: Optional[Dict[str, int]] = None

        for pid, p in enumerate(self.players):
            if not p["isAI"]:
                continue
            pct = p["aiPct"]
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

            co_counter: Dict[str, int] = {va: 0 for va in self.voice_actors}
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
        self.add_log(
            f"第{self.match_count}戦 開始！（{mode_label} / 使用カード: {len(self.voice_actors)}枚{custom_note} / 残り山札: {len(self.deck)}枚）"
        )
        self.record_turn_snapshot()

    def get_state_for_client(self, client_id: str) -> dict:
        my_pid = next(
            (i for i, p in enumerate(self.players) if p["id"] == client_id and not p.get("leftRoom")),
            -1,
        )
        can_see_all_hands = (
            self.phase == "RESULT"
            or my_pid < 0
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
                "isAI": p["isAI"],
                "aiPct": p["aiPct"],
                "handCount": len(p["hand"]),
                "hand": p["hand"] if show_hand else [],
                "usedAnime": p["usedAnime"],
                "finished": p["finished"],
                "rank": p["rank"],
                "leftRoom": p.get("leftRoom", False),
            })

        return {
            "type": "STATE",
            "roomId": self.room_id,
            "roomName": self.room_name,
            "roomDesc": self.room_desc,
            "hostId": self.host_id,
            "phase": self.phase,
            "matchCount": self.match_count,
            "canSeeAllHands": can_see_all_hands,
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
            "chatMessages": self.chat_messages,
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
        payload = json.dumps(
            {"type": "CHAT_UPDATE", "chatMessages": self.chat_messages},
            ensure_ascii=False,
        )
        for ws in list(self.connections.values()):
            try:
                await ws.send_text(payload)
            except Exception:
                pass

    def finish_game_and_assign_ranks(self, reason_log: str):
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

    def execute_ai_single_step(self):
        pid = self.current_pid
        p = self.players[pid]
        hand = p["hand"]
        endless = bool(self.settings.get("endlessMode", False))
        start_hand = max(1, min(int(self.settings.get("startHandSize", 5)), 20))
        end_limit = start_hand + max(1, min(int(self.settings.get("extraCard", 3)), 15))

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

            if base_score <= best_score:
                continue

            for f_idx, fc in enumerate(self.field):
                valid = self.find_common_anime(h, fc, pid)
                if valid:
                    best_score = base_score
                    best_move = (h, f_idx, valid[0])
                    break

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


async def remove_user_from_room(client_id: str, room: GameRoom):
    cancel_disconnect_timer(client_id)

    u_info = connected_users.get(client_id, {})
    leaver_name = u_info.get("name") or next(
        (h["name"] for h in room.lobby_humans if h["id"] == client_id),
        "プレイヤー",
    )

    if client_id in room.connections:
        del room.connections[client_id]
    room.lobby_humans = [
        h for h in room.lobby_humans if h["id"] != client_id
    ]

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
    current_room: Optional[GameRoom] = None

    try:
        while True:
            raw = await ws.receive_text()
            try:
                data = json.loads(raw)
            except json.JSONDecodeError:
                continue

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

                existing = connected_users.get(client_id)
                room_id = existing.get("room_id") if existing else None
                if room_id and room_id not in rooms:
                    room_id = None

                connected_users[client_id] = {
                    "id": client_id,
                    "name": name,
                    "avatar": avatar,
                    "ws": ws,
                    "room_id": room_id,
                }
                await ws.send_text(
                    json.dumps(
                        {"type": "GLOBAL_CHAT_UPDATE", "chatMessages": global_chat_messages},
                        ensure_ascii=False,
                    )
                )
                await ws.send_text(
                    json.dumps({"type": "ROOM_LIST", "rooms": get_room_list_data()}, ensure_ascii=False)
                )
                if room_id and room_id in rooms:
                    r = rooms[room_id]
                    r.connections[client_id] = ws
                    current_room = r
                    for h in r.lobby_humans:
                        if h["id"] == client_id:
                            h["name"] = name
                            h["avatar"] = avatar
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
                if client_id in connected_users:
                    connected_users[client_id]["name"] = name
                    connected_users[client_id]["avatar"] = avatar
                if current_room:
                    for h in current_room.lobby_humans:
                        if h["id"] == client_id:
                            h["name"] = name
                            h["avatar"] = avatar
                    for p in current_room.players:
                        if p["id"] == client_id:
                            p["name"] = name
                            p["avatar"] = avatar
                    await current_room.broadcast()
                else:
                    await broadcast_online_users()
                    await broadcast_room_list()
                continue

            if action == "SEND_CHAT":
                text = str(data.get("text", "")).strip()[:500]
                image = str(data.get("image", ""))[:220000]
                if text or image:
                    u = connected_users.get(client_id, {})
                    name = u.get("name") or data.get("playerName", "プレイヤー")
                    avatar = u.get("avatar", "")
                    if current_room:
                        current_room.add_chat(client_id, name, avatar, text, image=image, is_system=False)
                        await current_room.broadcast_chat_only()
                    else:
                        add_global_chat(client_id, name, avatar, text, image=image, is_system=False)
                        await broadcast_global_chat()
                continue

            if action == "CREATE_ROOM":
                if not client_id:
                    client_id = str(data.get("clientId", "")).strip()
                cancel_disconnect_timer(client_id)

                name = data.get("playerName", "").strip() or f"プレイヤー_{client_id[-4:]}"
                avatar = data.get("avatar", "")[:35000]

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

                settings = data.get("settings") or {}
                room_name = str(settings.get("roomName", "")).strip()[:40] or f"{name}の部屋"
                room_desc = str(settings.get("roomDesc", "")).strip()[:100]

                rid = gen_room_id()
                room = GameRoom(rid, client_id, room_name, room_desc, settings)
                room.connections[client_id] = ws
                room.lobby_humans.append({"id": client_id, "name": name, "avatar": avatar})
                room.add_chat("system", "システム", "", f"🟢 {name} さんがルームを作成・入室しました", is_system=True)
                rooms[rid] = room
                current_room = room
                connected_users[client_id] = {
                    "id": client_id,
                    "name": name,
                    "avatar": avatar,
                    "ws": ws,
                    "room_id": rid,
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

                room.connections[client_id] = ws
                already_in_lobby = any(h["id"] == client_id for h in room.lobby_humans)
                if not already_in_lobby:
                    room.lobby_humans.append({"id": client_id, "name": name, "avatar": avatar})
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

                current_room = room
                connected_users[client_id] = {
                    "id": client_id,
                    "name": name,
                    "avatar": avatar,
                    "ws": ws,
                    "room_id": rid,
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
                if client_id == current_room.host_id:
                    if isinstance(data.get("settings"), dict):
                        current_room.update_settings(data["settings"])
                        current_room.add_chat("system", "システム", "", "⚙️ ホストが次戦の環境設定を更新しました", is_system=True)
                    current_room.start_game()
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
                    else:
                        r1 = get_first_character(anime, hand_card) or "？"
                        r2 = get_first_character(anime, target) or "？"
                        act_msg = f"{p['name']}: {hand_card}（{r1}）を {target}（{r2}）に重ね『{anime}』を宣言"
                        current_room.add_log(act_msg)
                        current_room.set_last_snapshot_action(act_msg)
                        current_room.used_anime.add(anime)
                        p["usedAnime"].append(anime)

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
                if mode == "KEEP" and len(p["hand"]) == 1:
                    act_msg = f"{p['name']}: 手札1枚のため保持してスキップ"
                    current_room.add_log(act_msg)
                    current_room.set_last_snapshot_action(act_msg)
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
                current_room.check_victory_and_advance()
                await current_room.broadcast()
                asyncio.create_task(run_ai_turns_if_needed(current_room))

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