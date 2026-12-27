import datetime
import json
import os
import random
import string
from pathlib import Path
from typing import Any, Dict, List, Optional

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
LOCAL_DB_FILE = Path(__file__).resolve().parent / "local_db.json"

USE_POSTGRES = False
pool = None

if DATABASE_URL:
    try:
        from psycopg_pool import AsyncConnectionPool

        USE_POSTGRES = True
    except ImportError:
        print("警告: psycopg_pool が見つからないためローカルJSON保存にフォールバックします。")

MATCH_TIERS = [
    ("auto_match_1", "初陣プレイヤー", 1, "green"),
    ("auto_match_2", "常連バトラー", 15, "blue"),
    ("auto_match_3", "歴戦の声優通", 50, "silver"),
    ("auto_match_4", "百戦錬磨の覇者", 200, "gold"),
    ("auto_match_5", "千戦不敗の神話", 1000, "red"),
]

WIN_TIERS = [
    ("auto_win_1", "初優勝", 1, "green"),
    ("auto_win_2", "5勝達成", 5, "blue"),
    ("auto_win_3", "20勝マスター", 20, "silver"),
    ("auto_win_4", "100勝レジェンド", 100, "gold"),
    ("auto_win_5", "500勝の絶対王者", 500, "red"),
]

LOGIN_DAY_TIERS = [
    ("auto_login_1", "旅立ちの一歩", 1, "green"),
    ("auto_login_2", "週間常連", 7, "blue"),
    ("auto_login_3", "月間プレイヤー", 30, "silver"),
    ("auto_login_4", "季節の住人", 100, "gold"),
    ("auto_login_5", "一年の軌跡", 365, "red"),
]

SPECTATE_TIERS = [
    ("auto_spec_1", "観戦ビギナー", 1, "green"),
    ("auto_spec_2", "客席の目撃者", 10, "blue"),
    ("auto_spec_3", "盤面ウォッチャー", 30, "silver"),
    ("auto_spec_4", "名勝負の証人", 75, "gold"),
    ("auto_spec_5", "観戦の守護神", 150, "red"),
]

DISTINCT_ACTOR_TIERS = [
    ("auto_va_div_1", "声優コレクター・入門", 50, "green"),
    ("auto_va_div_2", "声優コレクター・愛好家", 100, "blue"),
    ("auto_va_div_3", "声優コレクター・達人", 250, "silver"),
    ("auto_va_div_4", "声優コレクター・極み", 500, "gold"),
    ("auto_va_div_5", "声優コレクター・神域", 1000, "red"),
]

ANIME_MASTER_TIERS = [
    (1, "見習い", 3, "green"),
    (2, "熟練", 10, "blue"),
    (3, "達人", 30, "silver"),
    (4, "極み", 100, "gold"),
    (5, "神域", 300, "red"),
]

ACTOR_FAN_TIERS = [
    (1, "入門", 5, "green"),
    (2, "愛好家", 20, "blue"),
    (3, "熱狂", 60, "silver"),
    (4, "親衛隊", 200, "gold"),
    (5, "魂の伴侶", 500, "red"),
]

ENDLESS_SURVIVE_TIERS = [
    ("auto_endless_1", "エンドレス・見習い", 50, "green"),
    ("auto_endless_2", "エンドレス・耐久者", 100, "blue"),
    ("auto_endless_3", "エンドレス・不屈", 200, "silver"),
    ("auto_endless_4", "エンドレス・超越者", 300, "gold"),
    ("auto_endless_5", "エンドレス・永遠の番人", 500, "red"),
]

ANIME_DOCTOR_TIERS = [
    ("auto_anime_doc_1", "アニメウォッチャー", 50, "green"),
    ("auto_anime_doc_2", "アニメ通", 100, "blue"),
    ("auto_anime_doc_3", "アニメ博士", 300, "silver"),
    ("auto_anime_doc_4", "アニメ大百科", 500, "gold"),
    ("auto_anime_doc_5", "アニメの生き字引", 1000, "red"),
]

FRIEND_COUNT_TIERS = [
    ("auto_friend_1", "はじめの友達", 1, "green"),
    ("auto_friend_2", "輪の広がり", 10, "blue"),
    ("auto_friend_3", "社交の達人", 25, "silver"),
    ("auto_friend_4", "人気プレイヤー", 50, "gold"),
    ("auto_friend_5", "百人の絆", 100, "red"),
]

LIKES_GIVEN_TIERS = [
    ("auto_like_give_1", "気さくな応援者", 10, "green"),
    ("auto_like_give_2", "ナイスプレイ賞", 50, "blue"),
    ("auto_like_give_3", "称賛の達人", 150, "silver"),
    ("auto_like_give_4", "いいねマスター", 300, "gold"),
    ("auto_like_give_5", "慈愛の拍手王", 1000, "red"),
]

LIKES_RECEIVED_TIERS = [
    ("auto_like_recv_1", "初いいね！", 10, "green"),
    ("auto_like_recv_2", "注目の的", 50, "blue"),
    ("auto_like_recv_3", "魅せるプレイヤー", 150, "silver"),
    ("auto_like_recv_4", "名プレイの星", 300, "gold"),
    ("auto_like_recv_5", "伝説のエンターテイナー", 1000, "red"),
]

MAX_LOGIN_DAYS = 365
MAX_FRIENDS = 100
MAX_FAVORITE_DECKS = 5
MAX_EXTRA_DECK_SLOTS = 10
MAX_PENDING_NOTIFICATIONS = 30


def get_max_favorite_decks(user: Optional[Dict[str, Any]]) -> int:
    if not user:
        return MAX_FAVORITE_DECKS
    st = user.get("stats", {}) or {}
    try:
        extra = max(0, min(MAX_EXTRA_DECK_SLOTS, int(st.get("extra_deck_slots", 0) or 0)))
    except Exception:
        extra = 0
    return MAX_FAVORITE_DECKS + extra


def now_jst_full() -> str:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    return datetime.datetime.now(jst).strftime("%Y-%m-%d %H:%M")


def today_jst_date() -> str:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    return datetime.datetime.now(jst).strftime("%Y-%m-%d")


def _gen_default_transfer_code() -> str:
    return "".join(random.choices(string.ascii_uppercase + string.digits, k=8))


def compute_ghost_level_info(stats: Dict[str, Any]) -> Dict[str, Any]:
    anime_counts = stats.get("anime_counts", {}) or {}
    actor_counts = stats.get("actor_counts", {}) or {}
    distinct_animes = sum(1 for v in anime_counts.values() if int(v) > 0)
    qualified_animes = sum(1 for v in anime_counts.values() if int(v) >= 5)
    total_anime_uses = sum(int(v) for v in anime_counts.values() if int(v) > 0)
    distinct_actors = sum(1 for v in actor_counts.values() if int(v) > 0)

    exp = distinct_animes * 15 + total_anime_uses * 4 + distinct_actors * 2
    level = 1 + int((exp / 12.0) ** 0.55)
    level = max(1, min(99, level))
    next_exp = int(((level) ** (1.0 / 0.55)) * 12.0)
    return {
        "level": level,
        "exp": exp,
        "nextExp": max(exp + 1, next_exp),
        "distinctAnimes": distinct_animes,
        "qualifiedAnimes": qualified_animes,
        "totalAnimeUses": total_anime_uses,
    }


def default_user_record(client_id: str, name: str = "") -> Dict[str, Any]:
    now_s = now_jst_full()
    clean_name = (name or "").strip()
    return {
        "client_id": client_id,
        "transfer_code": _gen_default_transfer_code(),
        "name": clean_name or f"プレイヤー_{client_id[-4:]}",
        "avatar": "",
        "bio": "",
        "equipped_title": "",
        "equipped_color": "gold",
        "equipped_titles": [],
        "titles": [],
        "privacy": {
            "show_stats": True,
            "show_animes": True,
            "show_actors": True,
        },
        "friends": [],
        "friend_requests_in": [],
        "friend_requests_out": [],
        "pending_notifications": [],
        "favorite_decks": [],
        "login_count": 0,
        "login_days": 0,
        "last_login_date": "",
        "first_login_at": now_s,
        "last_login_at": now_s,
        "is_muted": False,
        "is_banned": False,
        "stats": {
            "matches": 0,
            "wins": 0,
            "rank_sum": 0,
            "total_turns": 0,
            "spectate_count": 0,
            "pass_count": 0,
            "keep_one_opportunities": 0,
            "keep_one_count": 0,
            "anime_counts": {},
            "actor_counts": {},
            "points": 0,
            "extra_deck_slots": 0,
            "unlocked_reactions": [],
            "daily_mission": {
                "date": "",
                "ai_cleared": False,
                "pvp_cleared": False,
                "points_earned": 0,
                "cleared_actors": [],
            },
        },
    }


LOCAL_DB_BACKUP_FILE = Path(__file__).resolve().parent / "local_db.json.bak"


def _empty_local_db() -> Dict[str, Any]:
    return {
        "users": {},
        "ghost_events": [],
        "gm_messages": [],
        "unregistered_logs": [],
        "featured_decks": [],
        "push_subscriptions": {},
        "lobby_chat_messages": [],
        "direct_chat_messages": [],
        "system_kv": {},
    }


def _normalize_local_db(data: Any) -> Dict[str, Any]:
    if not isinstance(data, dict):
        return _empty_local_db()
    data.setdefault("users", {})
    data.setdefault("ghost_events", [])
    data.setdefault("gm_messages", [])
    data.setdefault("unregistered_logs", [])
    data.setdefault("featured_decks", [])
    data.setdefault("push_subscriptions", {})
    data.setdefault("lobby_chat_messages", [])
    data.setdefault("direct_chat_messages", [])
    data.setdefault("system_kv", {})
    return data


def _load_local_json() -> Dict[str, Any]:
    for candidate in (LOCAL_DB_FILE, LOCAL_DB_BACKUP_FILE):
        if candidate.exists():
            try:
                data = json.loads(candidate.read_text(encoding="utf-8"))
                return _normalize_local_db(data)
            except Exception as e:
                print(f"ローカルJSON読み込みエラー ({candidate.name}): {e}")
    return _empty_local_db()


def _save_local_json(data: Dict[str, Any]):
    tmp_file = LOCAL_DB_FILE.with_suffix(".json.tmp")
    try:
        payload = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
        tmp_file.write_text(payload, encoding="utf-8")
        if LOCAL_DB_FILE.exists():
            try:
                LOCAL_DB_BACKUP_FILE.write_bytes(LOCAL_DB_FILE.read_bytes())
            except Exception:
                pass
        os.replace(tmp_file, LOCAL_DB_FILE)
    except Exception as e:
        print(f"ローカルJSON保存エラー: {e}")
        try:
            if tmp_file.exists():
                tmp_file.unlink()
        except Exception:
            pass


async def init_db():
    global pool, USE_POSTGRES
    if USE_POSTGRES:
        try:
            pool = AsyncConnectionPool(
                conninfo=DATABASE_URL,
                min_size=1,
                max_size=5,
                open=False,
            )
            await pool.open()
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS users (
                            client_id TEXT PRIMARY KEY,
                            transfer_code TEXT,
                            name TEXT NOT NULL,
                            avatar TEXT NOT NULL DEFAULT '',
                            bio TEXT NOT NULL DEFAULT '',
                            equipped_title TEXT NOT NULL DEFAULT '',
                            equipped_titles_json TEXT NOT NULL DEFAULT '[]',
                            privacy_json TEXT NOT NULL DEFAULT '{"show_stats":true,"show_animes":true,"show_actors":true}',
                            friends_json TEXT NOT NULL DEFAULT '{"friends":[],"in":[],"out":[]}',
                            pending_notifs_json TEXT NOT NULL DEFAULT '[]',
                            fav_decks_json TEXT NOT NULL DEFAULT '[]',
                            titles_json TEXT NOT NULL DEFAULT '[]',
                            stats_json TEXT NOT NULL DEFAULT '{}',
                            login_count INTEGER NOT NULL DEFAULT 0,
                            login_days INTEGER NOT NULL DEFAULT 0,
                            last_login_date TEXT NOT NULL DEFAULT '',
                            first_login_at TEXT NOT NULL DEFAULT '',
                            last_login_at TEXT NOT NULL DEFAULT '',
                            is_muted BOOLEAN NOT NULL DEFAULT FALSE,
                            is_banned BOOLEAN NOT NULL DEFAULT FALSE,
                            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                        );
                    """)
                    alter_stmts = [
                        "ALTER TABLE users DROP CONSTRAINT IF EXISTS users_transfer_code_key;",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS avatar TEXT NOT NULL DEFAULT '';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS equipped_titles_json TEXT NOT NULL DEFAULT '[]';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS privacy_json TEXT NOT NULL DEFAULT '{\"show_stats\":true,\"show_animes\":true,\"show_actors\":true}';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS friends_json TEXT NOT NULL DEFAULT '{\"friends\":[],\"in\":[],\"out\":[]}';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS pending_notifs_json TEXT NOT NULL DEFAULT '[]';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS fav_decks_json TEXT NOT NULL DEFAULT '[]';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS login_count INTEGER NOT NULL DEFAULT 0;",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS login_days INTEGER NOT NULL DEFAULT 0;",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS last_login_date TEXT NOT NULL DEFAULT '';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS first_login_at TEXT NOT NULL DEFAULT '';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS last_login_at TEXT NOT NULL DEFAULT '';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS is_muted BOOLEAN NOT NULL DEFAULT FALSE;",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS is_banned BOOLEAN NOT NULL DEFAULT FALSE;",
                    ]
                    for idx, stmt in enumerate(alter_stmts):
                        sp = f"sp_alter_{idx}"
                        try:
                            await cur.execute(f"SAVEPOINT {sp}")
                            await cur.execute(stmt)
                            await cur.execute(f"RELEASE SAVEPOINT {sp}")
                        except Exception:
                            await cur.execute(f"ROLLBACK TO SAVEPOINT {sp}")

                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS ghost_events (
                            event_id TEXT PRIMARY KEY,
                            title TEXT NOT NULL,
                            target_client_id TEXT NOT NULL,
                            boss_name TEXT NOT NULL,
                            reward_title TEXT NOT NULL,
                            expires_at TEXT NOT NULL,
                            is_active BOOLEAN NOT NULL DEFAULT TRUE,
                            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                        );
                    """)
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS gm_messages (
                            msg_id TEXT PRIMARY KEY,
                            sender_id TEXT NOT NULL,
                            sender_name TEXT NOT NULL,
                            body TEXT NOT NULL,
                            is_read BOOLEAN NOT NULL DEFAULT FALSE,
                            created_at TEXT NOT NULL
                        );
                    """)
                    await cur.execute(
                        "ALTER TABLE gm_messages ADD COLUMN IF NOT EXISTS is_read BOOLEAN NOT NULL DEFAULT FALSE;"
                    )
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS unregistered_logs (
                            log_id TEXT PRIMARY KEY,
                            actor1 TEXT NOT NULL,
                            actor2 TEXT NOT NULL,
                            anime_name TEXT NOT NULL,
                            declared_by TEXT NOT NULL,
                            created_at TEXT NOT NULL
                        );
                    """)
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS featured_decks (
                            deck_id TEXT PRIMARY KEY,
                            title TEXT NOT NULL,
                            description TEXT NOT NULL DEFAULT '',
                            deck_code TEXT NOT NULL,
                            created_at TEXT NOT NULL
                        );
                    """)
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS push_subscriptions (
                            endpoint TEXT PRIMARY KEY,
                            client_id TEXT NOT NULL,
                            subscription_json TEXT NOT NULL,
                            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                        );
                    """)
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS system_kv (
                            key TEXT PRIMARY KEY,
                            value TEXT NOT NULL
                        );
                    """)
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS lobby_chat_messages (
                            msg_id TEXT PRIMARY KEY,
                            client_id TEXT NOT NULL,
                            name TEXT NOT NULL,
                            avatar TEXT NOT NULL DEFAULT '',
                            text TEXT NOT NULL DEFAULT '',
                            images_json TEXT NOT NULL DEFAULT '[]',
                            is_system BOOLEAN NOT NULL DEFAULT FALSE,
                            reactions_json TEXT NOT NULL DEFAULT '{}',
                            reaction_names_json TEXT NOT NULL DEFAULT '{}',
                            is_deleted BOOLEAN NOT NULL DEFAULT FALSE,
                            deleted_by TEXT NOT NULL DEFAULT '',
                            deleted_at DOUBLE PRECISION,
                            created_ts DOUBLE PRECISION NOT NULL,
                            time_str TEXT NOT NULL DEFAULT ''
                        );
                    """)
                    await cur.execute("""
                        CREATE INDEX IF NOT EXISTS idx_lobby_chat_ts ON lobby_chat_messages (created_ts DESC);
                    """)
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS room_chat_archive (
                            msg_id TEXT PRIMARY KEY,
                            room_id TEXT NOT NULL,
                            room_name TEXT NOT NULL DEFAULT '',
                            client_id TEXT NOT NULL,
                            name TEXT NOT NULL,
                            avatar TEXT NOT NULL DEFAULT '',
                            text TEXT NOT NULL DEFAULT '',
                            images_json TEXT NOT NULL DEFAULT '[]',
                            to_client_id TEXT NOT NULL DEFAULT '',
                            to_name TEXT NOT NULL DEFAULT '',
                            is_system BOOLEAN NOT NULL DEFAULT FALSE,
                            created_ts DOUBLE PRECISION NOT NULL
                        );
                    """)
                    await cur.execute("""
                        CREATE INDEX IF NOT EXISTS idx_room_chat_archive_ts ON room_chat_archive (created_ts DESC);
                    """)
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS voice_call_logs (
                            log_id TEXT PRIMARY KEY,
                            room_id TEXT NOT NULL,
                            room_name TEXT NOT NULL DEFAULT '',
                            client_id TEXT NOT NULL,
                            name TEXT NOT NULL,
                            event TEXT NOT NULL,
                            created_ts DOUBLE PRECISION NOT NULL
                        );
                    """)
                    await cur.execute("""
                        CREATE INDEX IF NOT EXISTS idx_voice_call_logs_ts ON voice_call_logs (created_ts DESC);
                    """)
                    await cur.execute("""
                        CREATE TABLE IF NOT EXISTS direct_chat_messages (
                            msg_id TEXT PRIMARY KEY,
                            pair_key TEXT NOT NULL,
                            client_id TEXT NOT NULL,
                            name TEXT NOT NULL,
                            avatar TEXT NOT NULL DEFAULT '',
                            to_client_id TEXT NOT NULL,
                            to_name TEXT NOT NULL DEFAULT '',
                            text TEXT NOT NULL DEFAULT '',
                            images_json TEXT NOT NULL DEFAULT '[]',
                            reactions_json TEXT NOT NULL DEFAULT '{}',
                            reaction_names_json TEXT NOT NULL DEFAULT '{}',
                            is_deleted BOOLEAN NOT NULL DEFAULT FALSE,
                            deleted_by TEXT NOT NULL DEFAULT '',
                            deleted_at DOUBLE PRECISION,
                            created_ts DOUBLE PRECISION NOT NULL,
                            time_str TEXT NOT NULL DEFAULT '',
                            channel TEXT NOT NULL DEFAULT 'ロビー'
                        );
                    """)
                    await cur.execute("""
                        CREATE INDEX IF NOT EXISTS idx_direct_chat_pair_ts ON direct_chat_messages (pair_key, created_ts DESC);
                    """)
            print("PostgreSQL (Neon) データベースへの接続と初期化が完了しました。")
        except Exception as e:
            print(f"PostgreSQL 接続エラー: {e}")
            raise RuntimeError(f"PostgreSQLの初期化に失敗しました（データ保護のため起動を停止します）: {e}")
    else:
        if not LOCAL_DB_FILE.exists():
            _save_local_json(_load_local_json())
        print("ローカルJSONデータベースモードで起動しました。")


async def close_db():
    global pool
    if pool:
        try:
            await pool.close()
        except Exception:
            pass


def _normalize_equipped_titles(raw_eq_list: Any, single_eq: str, titles: List[Dict[str, Any]]) -> List[Dict[str, str]]:
    title_color_map = {t.get("label"): t.get("color", "gold") for t in titles if t.get("label")}
    result: List[Dict[str, str]] = []
    seen: set = set()

    if isinstance(raw_eq_list, list):
        for item in raw_eq_list:
            if isinstance(item, dict):
                lbl = str(item.get("label") or "").strip()
            else:
                lbl = str(item or "").strip()
            if lbl and lbl in title_color_map and lbl not in seen:
                seen.add(lbl)
                result.append({"label": lbl, "color": title_color_map[lbl]})
            if len(result) >= 3:
                break

    if single_eq and single_eq in title_color_map and single_eq not in seen and len(result) < 3:
        result.insert(0, {"label": single_eq, "color": title_color_map[single_eq]})

    return result[:3]


def _merge_user_defaults(row_dict: Dict[str, Any]) -> Dict[str, Any]:
    base = default_user_record(row_dict["client_id"], row_dict.get("name", ""))
    base["transfer_code"] = (row_dict.get("transfer_code") or "").strip() or _gen_default_transfer_code()
    base["avatar"] = row_dict.get("avatar") or ""
    base["bio"] = row_dict.get("bio") or ""
    base["titles"] = row_dict.get("titles") or []

    raw_priv = row_dict.get("privacy") or {}
    base["privacy"] = {
        "show_stats": bool(raw_priv.get("show_stats", True)),
        "show_animes": bool(raw_priv.get("show_animes", True)),
        "show_actors": bool(raw_priv.get("show_actors", True)),
    }

    eq_list = _normalize_equipped_titles(
        row_dict.get("equipped_titles"),
        row_dict.get("equipped_title") or "",
        base["titles"],
    )
    base["equipped_titles"] = eq_list
    base["equipped_title"] = eq_list[0]["label"] if eq_list else ""
    base["equipped_color"] = eq_list[0]["color"] if eq_list else "gold"

    base["friends"] = list(dict.fromkeys(row_dict.get("friends") or []))
    base["friend_requests_in"] = list(dict.fromkeys(row_dict.get("friend_requests_in") or []))
    base["friend_requests_out"] = list(dict.fromkeys(row_dict.get("friend_requests_out") or []))
    base["pending_notifications"] = (row_dict.get("pending_notifications") or [])[-MAX_PENDING_NOTIFICATIONS:]
    raw_fav_decks = row_dict.get("favorite_decks") or []

    base["login_count"] = int(row_dict.get("login_count") or 0)
    base["login_days"] = min(MAX_LOGIN_DAYS, int(row_dict.get("login_days") or 0))
    base["last_login_date"] = row_dict.get("last_login_date") or ""
    base["first_login_at"] = row_dict.get("first_login_at") or base["first_login_at"]
    base["last_login_at"] = row_dict.get("last_login_at") or row_dict.get("first_login_at") or base["last_login_at"]
    base["is_muted"] = bool(row_dict.get("is_muted", False))
    base["is_banned"] = bool(row_dict.get("is_banned", False))

    st = row_dict.get("stats") or {}
    for k, v in base["stats"].items():
        if k not in st:
            st[k] = v
    base["stats"] = st
    base["favorite_decks"] = raw_fav_decks[: get_max_favorite_decks(base)]
    return base


async def user_exists(client_id: str) -> bool:
    cid = (client_id or "").strip()
    if not cid or cid.startswith("ai_"):
        return False
    if USE_POSTGRES:
        if not pool:
            raise RuntimeError("DB接続プールが初期化されていません。")
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute("SELECT 1 FROM users WHERE client_id = %s", (cid,))
                row = await cur.fetchone()
                return row is not None

    db = _load_local_json()
    return cid in db.get("users", {})


async def get_or_create_user(client_id: str, name: str = "", record_login: bool = False) -> Dict[str, Any]:
    now_s = now_jst_full()
    today_s = today_jst_date()
    clean_name = (name or "").strip()

    if USE_POSTGRES:
        if not pool:
            raise RuntimeError("DB接続プールが初期化されていません。")
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    """
                    SELECT client_id, transfer_code, name, avatar, bio, equipped_title, equipped_titles_json,
                           privacy_json, friends_json, pending_notifs_json, fav_decks_json, titles_json, stats_json,
                           login_count, login_days, last_login_date, first_login_at, last_login_at,
                           is_muted, is_banned, TO_CHAR(updated_at AT TIME ZONE 'Asia/Tokyo', 'YYYY-MM-DD HH24:MI')
                    FROM users WHERE client_id = %s
                    """,
                    (client_id,),
                )
                row = await cur.fetchone()
                if row:
                    f_obj = json.loads(row[8] or "{}")
                    fallback_ts = row[20] or now_s
                    existing_name = row[2] or ""
                    resolved_name = existing_name
                    if clean_name and not clean_name.startswith("プレイヤー_"):
                        resolved_name = clean_name
                    elif not existing_name and clean_name:
                        resolved_name = clean_name

                    user = _merge_user_defaults({
                        "client_id": row[0],
                        "transfer_code": row[1],
                        "name": resolved_name,
                        "avatar": row[3] or "",
                        "bio": row[4],
                        "equipped_title": row[5],
                        "equipped_titles": json.loads(row[6] or "[]"),
                        "privacy": json.loads(row[7] or "{}"),
                        "friends": f_obj.get("friends", []),
                        "friend_requests_in": f_obj.get("in", []),
                        "friend_requests_out": f_obj.get("out", []),
                        "pending_notifications": json.loads(row[9] or "[]"),
                        "favorite_decks": json.loads(row[10] or "[]"),
                        "titles": json.loads(row[11] or "[]"),
                        "stats": json.loads(row[12] or "{}"),
                        "login_count": row[13],
                        "login_days": row[14],
                        "last_login_date": row[15] or "",
                        "first_login_at": row[16] or fallback_ts,
                        "last_login_at": row[17] or fallback_ts,
                        "is_muted": row[18],
                        "is_banned": row[19],
                    })
                    if record_login:
                        user["login_count"] += 1
                        user["last_login_at"] = now_s
                        if not row[16]:
                            user["first_login_at"] = now_s
                        if user["last_login_date"] != today_s:
                            user["last_login_date"] = today_s
                            if user["login_days"] < MAX_LOGIN_DAYS:
                                user["login_days"] += 1
                        evaluate_auto_titles(user)
                        await save_user(user)
                    elif resolved_name != existing_name:
                        await cur.execute(
                            "UPDATE users SET name = %s, updated_at = CURRENT_TIMESTAMP WHERE client_id = %s",
                            (resolved_name, client_id),
                        )
                    return user
                else:
                    user = default_user_record(client_id, clean_name)
                    if record_login:
                        user["login_count"] = 1
                        user["login_days"] = 1
                        user["last_login_date"] = today_s
                    user["first_login_at"] = now_s
                    user["last_login_at"] = now_s
                    evaluate_auto_titles(user)
                    await save_user(user)
                    return user

    db = _load_local_json()
    users = db.setdefault("users", {})
    if client_id in users:
        user = _merge_user_defaults(users[client_id])
        changed = False
        if clean_name and not clean_name.startswith("プレイヤー_") and clean_name != user["name"]:
            user["name"] = clean_name
            changed = True
        if record_login:
            user["login_count"] += 1
            user["last_login_at"] = now_s
            if user["last_login_date"] != today_s:
                user["last_login_date"] = today_s
                if user["login_days"] < MAX_LOGIN_DAYS:
                    user["login_days"] += 1
            evaluate_auto_titles(user)
            changed = True
        if changed:
            users[client_id] = user
            _save_local_json(db)
        return user

    user = default_user_record(client_id, clean_name)
    if record_login:
        user["login_count"] = 1
        user["login_days"] = 1
        user["last_login_date"] = today_s
    evaluate_auto_titles(user)
    users[client_id] = user
    _save_local_json(db)
    return user


async def save_user(user: Dict[str, Any]):
    cid = user["client_id"]
    t_code = (user.get("transfer_code") or "").strip()
    eq_list = _normalize_equipped_titles(
        user.get("equipped_titles"),
        user.get("equipped_title") or "",
        user.get("titles", []),
    )
    user["equipped_titles"] = eq_list
    user["equipped_title"] = eq_list[0]["label"] if eq_list else ""
    user["equipped_color"] = eq_list[0]["color"] if eq_list else "gold"
    user["login_days"] = min(MAX_LOGIN_DAYS, int(user.get("login_days") or 0))
    if not user.get("last_login_at"):
        user["last_login_at"] = now_jst_full()

    f_json = json.dumps(
        {
            "friends": user.get("friends", []),
            "in": user.get("friend_requests_in", []),
            "out": user.get("friend_requests_out", []),
        },
        ensure_ascii=False,
    )
    notifs_json = json.dumps(
        (user.get("pending_notifications") or [])[-MAX_PENDING_NOTIFICATIONS:],
        ensure_ascii=False,
    )

    if USE_POSTGRES:
        if not pool:
            raise RuntimeError("DB接続プールが初期化されていません。")
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    """
                    INSERT INTO users (client_id, transfer_code, name, avatar, bio, equipped_title, equipped_titles_json,
                                       privacy_json, friends_json, pending_notifs_json, fav_decks_json, titles_json, stats_json,
                                       login_count, login_days, last_login_date, first_login_at, last_login_at,
                                       is_muted, is_banned, updated_at)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                    ON CONFLICT (client_id) DO UPDATE SET
                        transfer_code = EXCLUDED.transfer_code,
                        name = EXCLUDED.name,
                        avatar = EXCLUDED.avatar,
                        bio = EXCLUDED.bio,
                        equipped_title = EXCLUDED.equipped_title,
                        equipped_titles_json = EXCLUDED.equipped_titles_json,
                        privacy_json = EXCLUDED.privacy_json,
                        friends_json = EXCLUDED.friends_json,
                        pending_notifs_json = EXCLUDED.pending_notifs_json,
                        fav_decks_json = EXCLUDED.fav_decks_json,
                        titles_json = EXCLUDED.titles_json,
                        stats_json = EXCLUDED.stats_json,
                        login_count = EXCLUDED.login_count,
                        login_days = EXCLUDED.login_days,
                        last_login_date = EXCLUDED.last_login_date,
                        first_login_at = EXCLUDED.first_login_at,
                        last_login_at = EXCLUDED.last_login_at,
                        is_muted = EXCLUDED.is_muted,
                        is_banned = EXCLUDED.is_banned,
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    (
                        cid,
                        t_code,
                        user["name"],
                        (user.get("avatar") or "")[:35000],
                        user.get("bio", "")[:120],
                        user.get("equipped_title", ""),
                        json.dumps(eq_list, ensure_ascii=False),
                        json.dumps(user.get("privacy", {}), ensure_ascii=False),
                        f_json,
                        notifs_json,
                        json.dumps(user.get("favorite_decks", [])[: get_max_favorite_decks(user)], ensure_ascii=False),
                        json.dumps(user.get("titles", []), ensure_ascii=False),
                        json.dumps(user.get("stats", {}), ensure_ascii=False),
                        int(user.get("login_count", 0)),
                        int(user.get("login_days", 0)),
                        user.get("last_login_date", ""),
                        user.get("first_login_at", ""),
                        user.get("last_login_at", ""),
                        bool(user.get("is_muted", False)),
                        bool(user.get("is_banned", False)),
                    ),
                )
        return

    db = _load_local_json()
    db.setdefault("users", {})[cid] = user
    _save_local_json(db)


async def push_offline_notification(target_cid: str, notif: Dict[str, Any]):
    """オフライン中のユーザーに通知を蓄積（次回ログイン・復帰時に配信）"""
    if not target_cid or target_cid.startswith("ai_"):
        return
    if not await user_exists(target_cid):
        return
    u = await get_or_create_user(target_cid)
    notifs = u.setdefault("pending_notifications", [])
    if notif.get("type") == "FRIEND_LOGIN" and notif.get("from_id"):
        notifs = [n for n in notifs if not (n.get("type") == "FRIEND_LOGIN" and n.get("from_id") == notif["from_id"])]
    notif["created_at"] = notif.get("created_at") or now_jst_full()
    notifs.append(notif)
    u["pending_notifications"] = notifs[-MAX_PENDING_NOTIFICATIONS:]
    await save_user(u)


async def pop_offline_notifications(client_id: str) -> List[Dict[str, Any]]:
    """蓄積された未読通知を取り出してクリアする"""
    if not client_id or client_id.startswith("ai_"):
        return []
    if not await user_exists(client_id):
        return []
    u = await get_or_create_user(client_id)
    notifs = list(u.get("pending_notifications") or [])
    if notifs:
        u["pending_notifications"] = []
        await save_user(u)
    return notifs


async def set_transfer_code(client_id: str, new_code: str) -> tuple[bool, str]:
    code = new_code.strip()
    if len(code) < 4 or len(code) > 32:
        return False, "引き継ぎコードは4〜32文字で設定してください。"
    user = await get_or_create_user(client_id)
    user["transfer_code"] = code
    await save_user(user)
    return True, f"引き継ぎコードを保存しました！（復元時は ID: {client_id} とこのコードを入力してください）"


async def find_user_by_id_and_code(target_id: str, code: str) -> Optional[Dict[str, Any]]:
    tid = target_id.strip()
    c = code.strip()
    if not tid or not c:
        return None
    if USE_POSTGRES:
        if not pool:
            raise RuntimeError("DB接続プールが初期化されていません。")
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute("SELECT client_id FROM users WHERE client_id = %s AND transfer_code = %s", (tid, c))
                row = await cur.fetchone()
                if not row:
                    return None
        return await get_or_create_user(tid)

    db = _load_local_json()
    u = db.get("users", {}).get(tid)
    if u and u.get("transfer_code") == c:
        return _merge_user_defaults(u)
    return None


async def handle_friend_action(actor_id: str, target_id: str, op: str) -> tuple[bool, str]:
    if not actor_id or not target_id or actor_id == target_id or target_id.startswith("ai_"):
        return False, "対象ユーザーが無効です。"

    if op == "REQUEST":
        if not await user_exists(target_id):
            return False, f"ID「{target_id}」のプレイヤーが見つかりません。"

    me = await get_or_create_user(actor_id)
    other = await get_or_create_user(target_id)

    my_friends = set(me.get("friends", []))
    my_in = set(me.get("friend_requests_in", []))
    my_out = set(me.get("friend_requests_out", []))

    ot_friends = set(other.get("friends", []))
    ot_in = set(other.get("friend_requests_in", []))
    ot_out = set(other.get("friend_requests_out", []))

    if op == "REQUEST":
        if target_id in my_friends:
            return False, "すでにフレンドです。"
        if len(my_friends) >= MAX_FRIENDS:
            return False, f"フレンド上限（{MAX_FRIENDS}人）に達しています。"
        if target_id in my_in:
            op = "ACCEPT"
        else:
            my_out.add(target_id)
            ot_in.add(actor_id)
            me["friend_requests_out"] = list(my_out)
            other["friend_requests_in"] = list(ot_in)
            await save_user(me)
            await save_user(other)
            return True, f"「{other['name']}」さんにフレンド申請を送りました！"

    if op == "ACCEPT":
        if len(my_friends) >= MAX_FRIENDS:
            return False, f"フレンド上限（{MAX_FRIENDS}人）に達しています。"
        if len(ot_friends) >= MAX_FRIENDS:
            return False, f"相手のフレンド数が上限（{MAX_FRIENDS}人）に達しています。"
        my_in.discard(target_id)
        my_out.discard(target_id)
        ot_in.discard(actor_id)
        ot_out.discard(actor_id)
        my_friends.add(target_id)
        ot_friends.add(actor_id)
        me["friends"] = list(my_friends)
        me["friend_requests_in"] = list(my_in)
        me["friend_requests_out"] = list(my_out)
        other["friends"] = list(ot_friends)
        other["friend_requests_in"] = list(ot_in)
        other["friend_requests_out"] = list(ot_out)
        evaluate_auto_titles(me)
        evaluate_auto_titles(other)
        await save_user(me)
        await save_user(other)
        return True, f"「{other['name']}」さんとフレンドになりました！"

    if op == "REJECT":
        my_in.discard(target_id)
        my_out.discard(target_id)
        ot_in.discard(actor_id)
        ot_out.discard(actor_id)
        me["friend_requests_in"] = list(my_in)
        me["friend_requests_out"] = list(my_out)
        other["friend_requests_in"] = list(ot_in)
        other["friend_requests_out"] = list(ot_out)
        await save_user(me)
        await save_user(other)
        return True, "フレンド申請を取り消しました。"

    if op == "REMOVE":
        my_friends.discard(target_id)
        ot_friends.discard(actor_id)
        me["friends"] = list(my_friends)
        other["friends"] = list(ot_friends)
        await save_user(me)
        await save_user(other)
        return True, f"「{other['name']}」さんをフレンドから解除しました。"

    return False, "不正な操作です。"


async def migrate_user_data(from_cid: str, to_cid: str) -> tuple[bool, str]:
    if not from_cid or not to_cid or from_cid == to_cid:
        return False, "移行元と移行先のIDが正しくありません。"
    src = await get_or_create_user(from_cid)
    dst = await get_or_create_user(to_cid)

    existing_ids = {t["id"] for t in dst["titles"]}
    for t in src["titles"]:
        if t["id"] not in existing_ids:
            dst["titles"].append(t)
            existing_ids.add(t["id"])

    s_st = src["stats"]
    d_st = dst["stats"]
    for k in ("matches", "wins", "rank_sum", "total_turns", "spectate_count", "pass_count", "keep_one_opportunities", "keep_one_count"):
        d_st[k] = d_st.get(k, 0) + s_st.get(k, 0)

    for a_name, cnt in s_st.get("anime_counts", {}).items():
        d_st["anime_counts"][a_name] = d_st["anime_counts"].get(a_name, 0) + cnt
    for va_name, cnt in s_st.get("actor_counts", {}).items():
        d_st["actor_counts"][va_name] = d_st["actor_counts"].get(va_name, 0) + cnt

    dst["login_days"] = min(MAX_LOGIN_DAYS, max(dst.get("login_days", 0), src.get("login_days", 0)))
    evaluate_auto_titles(dst)
    await save_user(dst)
    return True, f"「{src['name']} (#{from_cid[-4:]})」の戦績・称号を「{dst['name']} (#{to_cid[-4:]})」へ統合しました！"


def evaluate_auto_titles(user: Dict[str, Any]):
    st = user["stats"]
    existing_ids = {t["id"] for t in user["titles"]}

    def grant(tid: str, label: str, category: str, color: str):
        if tid not in existing_ids:
            user["titles"].append({
                "id": tid,
                "label": label,
                "category": category,
                "color": color,
            })
            existing_ids.add(tid)
            if not user.get("equipped_titles"):
                user["equipped_titles"] = [{"label": label, "color": color}]
                user["equipped_title"] = label
                user["equipped_color"] = color

    matches = st.get("matches", 0)
    for tid, label, req, color in MATCH_TIERS:
        if matches >= req:
            grant(tid, label, "match", color)

    wins = st.get("wins", 0)
    for tid, label, req, color in WIN_TIERS:
        if wins >= req:
            grant(tid, label, "win", color)

    login_days = min(MAX_LOGIN_DAYS, int(user.get("login_days", 0)))
    for tid, label, req, color in LOGIN_DAY_TIERS:
        if login_days >= req:
            grant(tid, label, "login", color)

    spec_cnt = st.get("spectate_count", 0)
    for tid, label, req, color in SPECTATE_TIERS:
        if spec_cnt >= req:
            grant(tid, label, "spectate", color)

    actor_counts = st.get("actor_counts", {}) or {}
    distinct_actor_cnt = sum(1 for v in actor_counts.values() if int(v) > 0)
    for tid, label, req, color in DISTINCT_ACTOR_TIERS:
        if distinct_actor_cnt >= req:
            grant(tid, label, "actor_div", color)

    for anime_name, cnt in st.get("anime_counts", {}).items():
        if not anime_name:
            continue
        for tier_idx, suffix, req, color in ANIME_MASTER_TIERS:
            if cnt >= req:
                tid = f"anime_{anime_name}_{tier_idx}"
                label = f"{anime_name}使い・{suffix}"
                grant(tid, label, "anime", color)

    for actor_name, cnt in actor_counts.items():
        if not actor_name:
            continue
        for tier_idx, suffix, req, color in ACTOR_FAN_TIERS:
            if cnt >= req:
                tid = f"actor_{actor_name}_{tier_idx}"
                label = f"{actor_name}ファン・{suffix}"
                grant(tid, label, "actor", color)

    max_endless = int(st.get("max_endless_turns", 0) or 0)
    for tid, label, req, color in ENDLESS_SURVIVE_TIERS:
        if max_endless >= req:
            grant(tid, label, "match", color)

    distinct_animes = sum(1 for v in (st.get("anime_counts", {}) or {}).values() if int(v) > 0)
    for tid, label, req, color in ANIME_DOCTOR_TIERS:
        if distinct_animes >= req:
            grant(tid, label, "match", color)

    friend_cnt = len(user.get("friends", []) or [])
    for tid, label, req, color in FRIEND_COUNT_TIERS:
        if friend_cnt >= req:
            grant(tid, label, "life", color)

    likes_given = int(st.get("likes_given", 0) or 0)
    for tid, label, req, color in LIKES_GIVEN_TIERS:
        if likes_given >= req:
            grant(tid, label, "life", color)

    likes_recv = int(st.get("likes_received", 0) or 0)
    for tid, label, req, color in LIKES_RECEIVED_TIERS:
        if likes_recv >= req:
            grant(tid, label, "life", color)


def build_title_progress_catalog(user: Dict[str, Any]) -> Dict[str, List[Dict[str, Any]]]:
    st = user.get("stats", {})
    owned_map = {t["id"]: t for t in user.get("titles", [])}

    match_win_list = []
    matches = st.get("matches", 0)
    for tid, label, req, color in MATCH_TIERS:
        match_win_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": matches,
            "target": req,
            "desc": f"対人戦回数 {req}回達成",
        })
    wins = st.get("wins", 0)
    for tid, label, req, color in WIN_TIERS:
        match_win_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": wins,
            "target": req,
            "desc": f"対人戦1位 {req}回達成",
        })
    scnt = st.get("spectate_count", 0)
    for tid, label, req, color in SPECTATE_TIERS:
        match_win_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": scnt,
            "target": req,
            "desc": f"観戦モード参加 {req}試合達成",
        })
    distinct_actor_cnt = sum(1 for v in (st.get("actor_counts", {}) or {}).values() if int(v) > 0)
    for tid, label, req, color in DISTINCT_ACTOR_TIERS:
        match_win_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": distinct_actor_cnt,
            "target": req,
            "desc": f"累計 {req}種類の声優カードを使用（※200枚以上の部屋のみカウント）",
        })

    max_endless = int(st.get("max_endless_turns", 0) or 0)
    for tid, label, req, color in ENDLESS_SURVIVE_TIERS:
        match_win_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": max_endless,
            "target": req,
            "desc": f"エンドレスモードで {req}ターン生存達成",
        })

    distinct_animes = sum(1 for v in (st.get("anime_counts", {}) or {}).values() if int(v) > 0)
    for tid, label, req, color in ANIME_DOCTOR_TIERS:
        match_win_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": distinct_animes,
            "target": req,
            "desc": f"累計 {req}種類のアニメを宣言（※200枚以上の部屋のみカウント）",
        })

    life_list = []
    ldays = min(MAX_LOGIN_DAYS, int(user.get("login_days", 0)))
    for tid, label, req, color in LOGIN_DAY_TIERS:
        life_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": ldays,
            "target": req,
            "desc": f"ログイン日数 {req}日達成（最大365日）",
        })
    friend_cnt = len(user.get("friends", []) or [])
    for tid, label, req, color in FRIEND_COUNT_TIERS:
        life_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": friend_cnt,
            "target": req,
            "desc": f"フレンド人数 {req}人達成",
        })
    likes_given = int(st.get("likes_given", 0) or 0)
    for tid, label, req, color in LIKES_GIVEN_TIERS:
        life_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": likes_given,
            "target": req,
            "desc": f"プレイヤーログへ累計 {req}回いいねする",
        })
    likes_recv = int(st.get("likes_received", 0) or 0)
    for tid, label, req, color in LIKES_RECEIVED_TIERS:
        life_list.append({
            "id": tid,
            "label": label,
            "color": color,
            "unlocked": tid in owned_map,
            "current": likes_recv,
            "target": req,
            "desc": f"他プレイヤーから累計 {req}回いいねされる",
        })

    anime_list = []
    sorted_animes = sorted(st.get("anime_counts", {}).items(), key=lambda x: x[1], reverse=True)
    for anime_name, cnt in sorted_animes:
        for tier_idx, suffix, req, color in ANIME_MASTER_TIERS:
            tid = f"anime_{anime_name}_{tier_idx}"
            label = f"{anime_name}使い・{suffix}"
            anime_list.append({
                "id": tid,
                "label": label,
                "color": color,
                "unlocked": (tid in owned_map),
                "current": cnt,
                "target": req,
                "desc": f"『{anime_name}』を{req}回宣言（※200枚以上の部屋のみカウント）",
            })

    actor_list = []
    sorted_actors = sorted(st.get("actor_counts", {}).items(), key=lambda x: x[1], reverse=True)
    for actor_name, cnt in sorted_actors:
        for tier_idx, suffix, req, color in ACTOR_FAN_TIERS:
            tid = f"actor_{actor_name}_{tier_idx}"
            label = f"{actor_name}ファン・{suffix}"
            actor_list.append({
                "id": tid,
                "label": label,
                "color": color,
                "unlocked": (tid in owned_map),
                "current": cnt,
                "target": req,
                "desc": f"「{actor_name}」を{req}回使用（※200枚以上の部屋のみカウント）",
            })

    special_list = []
    for t in user.get("titles", []):
        cat = t.get("category") or t.get("type") or ""
        if cat in ("gm", "event"):
            special_list.append({
                "id": t["id"],
                "label": t["label"],
                "color": t.get("color", "gold"),
                "unlocked": True,
                "current": 1,
                "target": 1,
                "desc": "大会実績 / イベント限定称号",
            })

    return {
        "matchWin": match_win_list,
        "life": life_list,
        "anime": anime_list,
        "actor": actor_list,
        "special": special_list,
    }


async def list_all_users_summary() -> List[Dict[str, Any]]:
    res = []
    if USE_POSTGRES:
        if not pool:
            return res
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        """
                        SELECT client_id, name, avatar, bio, equipped_title, equipped_titles_json, privacy_json,
                               titles_json, stats_json, login_count, login_days, first_login_at, last_login_at,
                               is_muted, is_banned
                        FROM users
                        ORDER BY last_login_at DESC, updated_at DESC
                        LIMIT 500
                        """
                    )
                    rows = await cur.fetchall()
                    for r in rows:
                        st = json.loads(r[8] or "{}")
                        titles = json.loads(r[7] or "[]")
                        eq_list = _normalize_equipped_titles(json.loads(r[5] or "[]"), r[4] or "", titles)
                        g_info = compute_ghost_level_info(st)
                        res.append({
                            "client_id": r[0],
                            "name": r[1],
                            "avatar": r[2] or "",
                            "bio": r[3],
                            "equipped_title": eq_list[0]["label"] if eq_list else "",
                            "equipped_color": eq_list[0]["color"] if eq_list else "gold",
                            "equipped_titles": eq_list,
                            "titles": titles,
                            "total_turns": st.get("total_turns", 0),
                            "matches": st.get("matches", 0),
                            "wins": st.get("wins", 0),
                            "login_count": r[9] or 0,
                            "login_days": r[10] or 0,
                            "first_login_at": r[11] or "-",
                            "last_login_at": r[12] or "-",
                            "is_muted": bool(r[13]),
                            "is_banned": bool(r[14]),
                            "ghost_level": g_info["level"],
                        })
            return res
        except Exception as e:
            print(f"DB list_all_users_summary エラー: {e}")
            return res

    db = _load_local_json()
    for cid, u in db.get("users", {}).items():
        merged = _merge_user_defaults(u)
        st = merged.get("stats", {})
        g_info = compute_ghost_level_info(st)
        res.append({
            "client_id": cid,
            "name": merged["name"],
            "avatar": merged.get("avatar", ""),
            "bio": merged["bio"],
            "equipped_title": merged["equipped_title"],
            "equipped_color": merged["equipped_color"],
            "equipped_titles": merged["equipped_titles"],
            "titles": merged["titles"],
            "total_turns": st.get("total_turns", 0),
            "matches": st.get("matches", 0),
            "wins": st.get("wins", 0),
            "login_count": merged["login_count"],
            "login_days": merged["login_days"],
            "first_login_at": merged["first_login_at"],
            "last_login_at": merged["last_login_at"],
            "is_muted": merged["is_muted"],
            "is_banned": merged["is_banned"],
            "ghost_level": g_info["level"],
        })
    res.sort(key=lambda x: x.get("last_login_at", ""), reverse=True)
    return res


# --------- @GM メールボックス管理 ---------
async def add_gm_message(sender_id: str, sender_name: str, body: str):
    now_str = now_jst_full()
    mid = f"gmmsg_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "INSERT INTO gm_messages (msg_id, sender_id, sender_name, body, is_read, created_at) VALUES (%s, %s, %s, %s, FALSE, %s)",
                        (mid, sender_id, sender_name, body[:500], now_str),
                    )
        except Exception as e:
            print(f"DB add_gm_message エラー: {e}")
        return

    db = _load_local_json()
    msgs = db.setdefault("gm_messages", [])
    msgs.append({
        "msg_id": mid,
        "sender_id": sender_id,
        "sender_name": sender_name,
        "body": body[:500],
        "is_read": False,
        "created_at": now_str,
    })
    if len(msgs) > 200:
        db["gm_messages"] = msgs[-200:]
    _save_local_json(db)


async def get_gm_messages() -> List[Dict[str, Any]]:
    if USE_POSTGRES:
        if not pool:
            return []
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT msg_id, sender_id, sender_name, body, is_read, created_at FROM gm_messages ORDER BY created_at DESC LIMIT 200"
                    )
                    rows = await cur.fetchall()
                    return [
                        {
                            "msg_id": r[0],
                            "sender_id": r[1],
                            "sender_name": r[2],
                            "body": r[3],
                            "is_read": bool(r[4]),
                            "created_at": r[5],
                        }
                        for r in rows
                    ]
        except Exception as e:
            print(f"DB get_gm_messages エラー: {e}")
            return []

    db = _load_local_json()
    return list(reversed(db.get("gm_messages", [])[-200:]))


async def mark_gm_message_read(msg_id: str, is_read: bool = True):
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    if msg_id == "ALL":
                        await cur.execute("UPDATE gm_messages SET is_read = %s", (is_read,))
                    else:
                        await cur.execute("UPDATE gm_messages SET is_read = %s WHERE msg_id = %s", (is_read, msg_id))
        except Exception as e:
            print(f"DB mark_gm_message_read エラー: {e}")
        return

    db = _load_local_json()
    for m in db.get("gm_messages", []):
        if msg_id == "ALL" or m.get("msg_id") == msg_id:
            m["is_read"] = is_read
    _save_local_json(db)


async def delete_gm_message(msg_id: str):
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute("DELETE FROM gm_messages WHERE msg_id = %s", (msg_id,))
        except Exception as e:
            print(f"DB delete_gm_message エラー: {e}")
        return

    db = _load_local_json()
    db["gm_messages"] = [m for m in db.get("gm_messages", []) if m.get("msg_id") != msg_id]
    _save_local_json(db)


# --------- 未登録作品（強制出し・宣言）ログ管理 ---------
async def add_unregistered_log(actor1: str, actor2: str, anime_name: str, declared_by: str):
    now_str = now_jst_full()
    lid = f"unreg_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "INSERT INTO unregistered_logs (log_id, actor1, actor2, anime_name, declared_by, created_at) VALUES (%s, %s, %s, %s, %s, %s)",
                        (lid, actor1[:60], actor2[:60], anime_name[:100], declared_by[:40], now_str),
                    )
        except Exception as e:
            print(f"DB add_unregistered_log エラー: {e}")
        return

    db = _load_local_json()
    logs = db.setdefault("unregistered_logs", [])
    logs.append({
        "log_id": lid,
        "actor1": actor1[:60],
        "actor2": actor2[:60],
        "anime_name": anime_name[:100],
        "declared_by": declared_by[:40],
        "created_at": now_str,
    })
    if len(logs) > 200:
        db["unregistered_logs"] = logs[-200:]
    _save_local_json(db)


async def get_unregistered_logs() -> List[Dict[str, Any]]:
    if USE_POSTGRES:
        if not pool:
            return []
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT log_id, actor1, actor2, anime_name, declared_by, created_at FROM unregistered_logs ORDER BY created_at DESC LIMIT 150"
                    )
                    rows = await cur.fetchall()
                    return [
                        {
                            "log_id": r[0],
                            "actor1": r[1],
                            "actor2": r[2],
                            "anime_name": r[3],
                            "declared_by": r[4],
                            "created_at": r[5],
                        }
                        for r in rows
                    ]
        except Exception as e:
            print(f"DB get_unregistered_logs エラー: {e}")
            return []

    db = _load_local_json()
    return list(reversed(db.get("unregistered_logs", [])[-150:]))


async def delete_unregistered_log(log_id: str):
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    if log_id == "ALL":
                        await cur.execute("DELETE FROM unregistered_logs")
                    else:
                        await cur.execute("DELETE FROM unregistered_logs WHERE log_id = %s", (log_id,))
        except Exception as e:
            print(f"DB delete_unregistered_log エラー: {e}")
        return

    db = _load_local_json()
    if log_id == "ALL":
        db["unregistered_logs"] = []
    else:
        db["unregistered_logs"] = [x for x in db.get("unregistered_logs", []) if x.get("log_id") != log_id]
    _save_local_json(db)


# --------- GM特選おすすめデッキ配信 ---------
async def get_featured_decks() -> List[Dict[str, Any]]:
    if USE_POSTGRES:
        if not pool:
            return []
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT deck_id, title, description, deck_code, created_at FROM featured_decks ORDER BY created_at DESC LIMIT 20"
                    )
                    rows = await cur.fetchall()
                    return [
                        {
                            "deck_id": r[0],
                            "title": r[1],
                            "description": r[2],
                            "deck_code": r[3],
                            "created_at": r[4],
                        }
                        for r in rows
                    ]
        except Exception as e:
            print(f"DB get_featured_decks エラー: {e}")
            return []

    db = _load_local_json()
    return list(reversed(db.get("featured_decks", [])[-20:]))


async def add_featured_deck(title: str, description: str, deck_code: str):
    now_str = now_jst_full()
    did = f"deck_{''.join(random.choices(string.ascii_lowercase + string.digits, k=6))}"
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "INSERT INTO featured_decks (deck_id, title, description, deck_code, created_at) VALUES (%s, %s, %s, %s, %s)",
                        (did, title[:40], description[:100], deck_code, now_str),
                    )
        except Exception as e:
            print(f"DB add_featured_deck エラー: {e}")
        return

    db = _load_local_json()
    decks = db.setdefault("featured_decks", [])
    decks.append({
        "deck_id": did,
        "title": title[:40],
        "description": description[:100],
        "deck_code": deck_code,
        "created_at": now_str,
    })
    _save_local_json(db)


async def delete_featured_deck(deck_id: str):
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute("DELETE FROM featured_decks WHERE deck_id = %s", (deck_id,))
        except Exception as e:
            print(f"DB delete_featured_deck エラー: {e}")
        return

    db = _load_local_json()
    db["featured_decks"] = [d for d in db.get("featured_decks", []) if d.get("deck_id") != deck_id]
    _save_local_json(db)


# --------- 期間限定ゴーストイベント管理 ---------
async def get_active_ghost_events() -> List[Dict[str, Any]]:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    now_str = datetime.datetime.now(jst).strftime("%Y-%m-%dT%H:%M")
    active = []

    if USE_POSTGRES:
        if not pool:
            return []
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT event_id, title, target_client_id, boss_name, reward_title, expires_at, is_active FROM ghost_events WHERE is_active = TRUE"
                    )
                    rows = await cur.fetchall()
                    for r in rows:
                        if r[5] > now_str:
                            active.append({
                                "event_id": r[0],
                                "title": r[1],
                                "target_client_id": r[2],
                                "boss_name": r[3],
                                "reward_title": r[4],
                                "expires_at": r[5],
                                "is_active": r[6],
                            })
            return active
        except Exception as e:
            print(f"DB get_active_ghost_events エラー: {e}")
            return []

    db = _load_local_json()
    for ev in db.get("ghost_events", []):
        if ev.get("is_active") and ev.get("expires_at", "") > now_str:
            active.append(ev)
    return active


async def upsert_ghost_event(ev: Dict[str, Any]):
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        """
                        INSERT INTO ghost_events (event_id, title, target_client_id, boss_name, reward_title, expires_at, is_active)
                        VALUES (%s, %s, %s, %s, %s, %s, %s)
                        ON CONFLICT (event_id) DO UPDATE SET
                            title = EXCLUDED.title,
                            target_client_id = EXCLUDED.target_client_id,
                            boss_name = EXCLUDED.boss_name,
                            reward_title = EXCLUDED.reward_title,
                            expires_at = EXCLUDED.expires_at,
                            is_active = EXCLUDED.is_active
                        """,
                        (
                            ev["event_id"],
                            ev["title"],
                            ev["target_client_id"],
                            ev["boss_name"],
                            ev["reward_title"],
                            ev["expires_at"],
                            bool(ev.get("is_active", True)),
                        ),
                    )
        except Exception as e:
            print(f"DB upsert_ghost_event エラー: {e}")
        return

    db = _load_local_json()
    events = db.setdefault("ghost_events", [])
    events = [x for x in events if x["event_id"] != ev["event_id"]]
    events.append(ev)
    db["ghost_events"] = events
    _save_local_json(db)


async def delete_ghost_event(event_id: str):
    if USE_POSTGRES:
        if not pool:
            return
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute("DELETE FROM ghost_events WHERE event_id = %s", (event_id,))
        except Exception as e:
            print(f"DB delete_ghost_event エラー: {e}")
        return

    db = _load_local_json()
    db["ghost_events"] = [x for x in db.get("ghost_events", []) if x["event_id"] != event_id]
    _save_local_json(db)


async def save_push_subscription(client_id: str, subscription: Dict[str, Any]):
    endpoint = str((subscription or {}).get("endpoint", "")).strip()
    if not client_id or not endpoint:
        return
    sub_json = json.dumps(subscription, ensure_ascii=False)
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    """
                    INSERT INTO push_subscriptions (endpoint, client_id, subscription_json, updated_at)
                    VALUES (%s, %s, %s, CURRENT_TIMESTAMP)
                    ON CONFLICT (endpoint) DO UPDATE SET
                        client_id = EXCLUDED.client_id,
                        subscription_json = EXCLUDED.subscription_json,
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    (endpoint, client_id, sub_json),
                )
        return

    db_data = _load_local_json()
    subs = db_data.setdefault("push_subscriptions", {})
    subs[endpoint] = {
        "client_id": client_id,
        "subscription": subscription,
        "updated_at": now_jst_full(),
    }
    _save_local_json(db_data)


async def remove_push_subscription(client_id: str, endpoint: str = ""):
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                if endpoint:
                    await cur.execute(
                        "DELETE FROM push_subscriptions WHERE endpoint = %s AND client_id = %s",
                        (endpoint, client_id),
                    )
                else:
                    await cur.execute(
                        "DELETE FROM push_subscriptions WHERE client_id = %s",
                        (client_id,),
                    )
        return

    db_data = _load_local_json()
    subs = db_data.setdefault("push_subscriptions", {})
    if endpoint:
        rec = subs.get(endpoint)
        if rec and rec.get("client_id") == client_id:
            subs.pop(endpoint, None)
    else:
        for ep in [k for k, v in subs.items() if v.get("client_id") == client_id]:
            subs.pop(ep, None)
    _save_local_json(db_data)


async def delete_push_subscription_by_endpoint(endpoint: str):
    if not endpoint:
        return
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute("DELETE FROM push_subscriptions WHERE endpoint = %s", (endpoint,))
        return

    db_data = _load_local_json()
    subs = db_data.setdefault("push_subscriptions", {})
    if endpoint in subs:
        subs.pop(endpoint, None)
        _save_local_json(db_data)


async def get_push_subscriptions_for_users(client_ids: List[str]) -> List[Dict[str, Any]]:
    ids = [str(x).strip() for x in (client_ids or []) if str(x).strip()]
    if not ids:
        return []
    if USE_POSTGRES:
        if not pool:
            return []
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    "SELECT endpoint, client_id, subscription_json FROM push_subscriptions WHERE client_id = ANY(%s)",
                    (ids,),
                )
                rows = await cur.fetchall()
                res = []
                for row in rows:
                    try:
                        res.append({
                            "endpoint": row[0],
                            "client_id": row[1],
                            "subscription": json.loads(row[2] or "{}"),
                        })
                    except Exception:
                        pass
                return res

    db_data = _load_local_json()
    subs = db_data.get("push_subscriptions", {})
    id_set = set(ids)
    return [
        {
            "endpoint": ep,
            "client_id": rec.get("client_id", ""),
            "subscription": rec.get("subscription", {}),
        }
        for ep, rec in subs.items()
        if rec.get("client_id") in id_set and isinstance(rec.get("subscription"), dict)
    ]


async def get_system_kv(key: str) -> Optional[str]:
    if USE_POSTGRES:
        if not pool:
            return None
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute("SELECT value FROM system_kv WHERE key = %s", (key,))
                row = await cur.fetchone()
                return row[0] if row else None
    db_data = _load_local_json()
    return db_data.get("system_kv", {}).get(key)


async def set_system_kv(key: str, value: str):
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    """
                    INSERT INTO system_kv (key, value) VALUES (%s, %s)
                    ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value
                    """,
                    (key, value),
                )
        return
    db_data = _load_local_json()
    db_data.setdefault("system_kv", {})[key] = value
    _save_local_json(db_data)

async def get_system_config() -> Dict[str, Any]:
    raw = await get_system_kv("system_config")
    default_cfg = {
        "point_multiplier": 1.0,
        "point_event_label": "",
        "point_event_expires_at": "",
        "ads_paused": False,
        "maintenance_mode": False,
        "double_points_mode": False,
        "turn_time_limit": 0,
    }
    if not raw:
        return default_cfg
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, dict):
            mult = float(parsed.get("point_multiplier", 1.0) or 1.0)
            mult = max(0.5, min(10.0, mult))
            tlim = max(0, min(120, int(parsed.get("turn_time_limit", 0) or 0)))
            return {
                "point_multiplier": mult,
                "point_event_label": str(parsed.get("point_event_label", "") or "")[:40],
                "point_event_expires_at": str(parsed.get("point_event_expires_at", "") or "")[:30],
                "ads_paused": bool(parsed.get("ads_paused", False)),
                "maintenance_mode": bool(parsed.get("maintenance_mode", False)),
                "double_points_mode": bool(parsed.get("double_points_mode", False)),
                "turn_time_limit": tlim,
            }
    except Exception:
        pass
    return default_cfg


async def save_system_config(cfg: Dict[str, Any]):
    await set_system_kv("system_config", json.dumps(cfg, ensure_ascii=False))


async def get_registered_gm_ids() -> List[str]:
    raw = await get_system_kv("gm_client_ids")
    if not raw:
        return []
    try:
        arr = json.loads(raw)
        return [str(x) for x in arr if x] if isinstance(arr, list) else []
    except Exception:
        return []


async def register_gm_id(client_id: str):
    if not client_id:
        return
    ids = await get_registered_gm_ids()
    if client_id not in ids:
        ids.append(client_id)
        await set_system_kv("gm_client_ids", json.dumps(ids, ensure_ascii=False))


async def get_tournament_entries() -> List[Dict[str, Any]]:
    raw = await get_system_kv("tournament_entries")
    if not raw:
        return []
    try:
        arr = json.loads(raw)
        return arr if isinstance(arr, list) else []
    except Exception:
        return []


async def add_tournament_entry(client_id: str, name: str, avatar: str, entered_at: str) -> List[Dict[str, Any]]:
    entries = await get_tournament_entries()
    if any(e.get("client_id") == client_id for e in entries):
        return entries
    entries.append({
        "client_id": client_id,
        "name": name,
        "avatar": avatar,
        "entered_at": entered_at,
    })
    await set_system_kv("tournament_entries", json.dumps(entries, ensure_ascii=False))
    return entries


async def get_anime_ad_history() -> List[Dict[str, Any]]:
    raw = await get_system_kv("anime_ad_history")
    if not raw:
        return []
    try:
        arr = json.loads(raw)
        return arr if isinstance(arr, list) else []
    except Exception:
        return []


async def save_anime_ad_history(hist: List[Dict[str, Any]]):
    await set_system_kv("anime_ad_history", json.dumps(hist[:100], ensure_ascii=False))


async def record_anime_ad_history(ad: Dict[str, Any], status: str = "active", ended_at: str = ""):
    hist = await get_anime_ad_history()
    ad_id = ad.get("adId", "")
    likes_cnt = len(ad.get("likes") or [])
    entry = {
        "adId": ad_id,
        "clientId": ad.get("clientId", ""),
        "authorName": ad.get("authorName", ""),
        "animeName": ad.get("animeName", ""),
        "comment": ad.get("comment", ""),
        "tweetUrl": ad.get("tweetUrl", ""),
        "createdAt": ad.get("createdAt", ""),
        "endedAt": ended_at,
        "status": status,
        "likesCount": likes_cnt,
    }
    replaced = False
    for i, item in enumerate(hist):
        if item.get("adId") == ad_id:
            if not entry["endedAt"] and item.get("endedAt"):
                entry["endedAt"] = item["endedAt"]
            hist[i] = entry
            replaced = True
            break
    if not replaced:
        hist.insert(0, entry)
    await save_anime_ad_history(hist[:100])


async def get_anime_ads() -> List[Dict[str, Any]]:
    raw = await get_system_kv("anime_ads")
    if not raw:
        return []
    try:
        arr = json.loads(raw)
        if not isinstance(arr, list):
            return []
        now_ts = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
        active = []
        expired = []
        for x in arr:
            if not isinstance(x, dict):
                continue
            exp = int(x.get("expiresTs", x.get("expires_ts", 0)) or 0)
            if exp > now_ts:
                active.append(x)
            else:
                expired.append(x)
        if expired:
            now_s = now_jst_full()
            for ex in expired:
                await record_anime_ad_history(ex, status="expired", ended_at=now_s)
            await save_anime_ads(active)
        return active
    except Exception:
        return []


async def save_anime_ads(ads: List[Dict[str, Any]]):
    await set_system_kv("anime_ads", json.dumps(ads, ensure_ascii=False))


# ==========================================
# 一時カード記録 / 全体使用ランキング / デイリー周期 / DBチャット
# ==========================================

CHAT_USER_TTL_SECONDS = 86400
CHAT_GM_RETENTION_SECONDS = 7 * 86400
LOBBY_PUBLIC_LIMIT = 80
DIRECT_PAIR_LIMIT = 30


async def get_temp_actor_logs() -> List[Dict[str, Any]]:
    raw = await get_system_kv("temp_actor_logs")
    if not raw:
        return []
    try:
        arr = json.loads(raw)
        return arr if isinstance(arr, list) else []
    except Exception:
        return []


async def record_temp_actors(actors: List[str], room_name: str = "", creator_name: str = ""):
    cleaned = [str(a).strip()[:40] for a in (actors or []) if str(a).strip()]
    if not cleaned:
        return
    logs = await get_temp_actor_logs()
    by_name = {str(item.get("actorName", "")): item for item in logs if isinstance(item, dict) and item.get("actorName")}
    now_s = now_jst_full()
    for actor_name in dict.fromkeys(cleaned):
        existing = by_name.get(actor_name)
        if existing:
            existing["count"] = int(existing.get("count", 1) or 1) + 1
            existing["lastUsedAt"] = now_s
            if room_name:
                existing["lastRoomName"] = room_name[:40]
            if creator_name:
                existing["lastCreatorName"] = creator_name[:30]
        else:
            by_name[actor_name] = {
                "actorName": actor_name,
                "count": 1,
                "firstUsedAt": now_s,
                "lastUsedAt": now_s,
                "lastRoomName": (room_name or "")[:40],
                "lastCreatorName": (creator_name or "")[:30],
            }
    sorted_logs = sorted(by_name.values(), key=lambda x: (x.get("lastUsedAt", ""), x.get("count", 0)), reverse=True)[:250]
    await set_system_kv("temp_actor_logs", json.dumps(sorted_logs, ensure_ascii=False))


def current_jst_period_keys() -> Dict[str, str]:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    now = datetime.datetime.now(jst)
    iso_y, iso_w, _ = now.isocalendar()
    return {
        "daily": now.strftime("%Y-%m-%d"),
        "weekly": f"{iso_y}-W{iso_w:02d}",
        "monthly": now.strftime("%Y-%m"),
    }


async def _load_global_usage_raw() -> Dict[str, Any]:
    raw = await get_system_kv("global_usage_rankings")
    base = {"daily": {}, "weekly": {}, "monthly": {}}
    if not raw:
        return base
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, dict):
            for k in ("daily", "weekly", "monthly"):
                if isinstance(parsed.get(k), dict):
                    base[k] = parsed[k]
    except Exception:
        pass
    return base


async def record_global_usage(animes_delta: Dict[str, int], actors_delta: Dict[str, int]):
    if not animes_delta and not actors_delta:
        return
    data = await _load_global_usage_raw()
    keys = current_jst_period_keys()
    max_buckets = {"daily": 14, "weekly": 8, "monthly": 12}
    for period, pkey in keys.items():
        buckets = data.setdefault(period, {})
        b = buckets.setdefault(pkey, {"animes": {}, "actors": {}})
        amap = b.setdefault("animes", {})
        vmap = b.setdefault("actors", {})
        for aname, cnt in (animes_delta or {}).items():
            if aname and cnt > 0:
                amap[aname] = int(amap.get(aname, 0) or 0) + int(cnt)
        for vname, cnt in (actors_delta or {}).items():
            if vname and cnt > 0:
                vmap[vname] = int(vmap.get(vname, 0) or 0) + int(cnt)
        # Prune old buckets
        if len(buckets) > max_buckets[period]:
            sorted_k = sorted(buckets.keys(), reverse=True)[:max_buckets[period]]
            data[period] = {k: buckets[k] for k in sorted_k}
    await set_system_kv("global_usage_rankings", json.dumps(data, ensure_ascii=False))


async def get_global_usage_rankings(limit: int = 30) -> Dict[str, Any]:
    data = await _load_global_usage_raw()
    keys = current_jst_period_keys()
    res: Dict[str, Any] = {}
    for period, pkey in keys.items():
        bucket = data.get(period, {}).get(pkey, {"animes": {}, "actors": {}})
        animes_sorted = sorted(
            ((k, int(v)) for k, v in (bucket.get("animes") or {}).items() if v),
            key=lambda x: (-x[1], x[0]),
        )[:limit]
        actors_sorted = sorted(
            ((k, int(v)) for k, v in (bucket.get("actors") or {}).items() if v),
            key=lambda x: (-x[1], x[0]),
        )[:limit]
        res[period] = {
            "periodKey": pkey,
            "animes": [{"name": k, "count": v} for k, v in animes_sorted],
            "actors": [{"name": k, "count": v} for k, v in actors_sorted],
        }
    return res


async def get_daily_pickup_state() -> Dict[str, Any]:
    raw = await get_system_kv("daily_pickup_state")
    if not raw:
        return {"date": "", "pickups": [], "remaining": []}
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, dict):
            return {
                "date": str(parsed.get("date", "") or ""),
                "pickups": list(parsed.get("pickups", []) or []),
                "remaining": list(parsed.get("remaining", []) or []),
            }
    except Exception:
        pass
    return {"date": "", "pickups": [], "remaining": []}


async def save_daily_pickup_state(state: Dict[str, Any]):
    await set_system_kv("daily_pickup_state", json.dumps(state, ensure_ascii=False))


def make_pair_key(id1: str, id2: str) -> str:
    a, b = sorted([str(id1 or "").strip(), str(id2 or "").strip()])
    return f"{a}::{b}"


async def prune_old_chats():
    import time as _time
    cutoff = _time.time() - CHAT_GM_RETENTION_SECONDS
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute("DELETE FROM lobby_chat_messages WHERE created_ts < %s", (cutoff,))
                await cur.execute("DELETE FROM direct_chat_messages WHERE created_ts < %s", (cutoff,))
                await cur.execute("DELETE FROM room_chat_archive WHERE created_ts < %s", (cutoff,))
                await cur.execute("DELETE FROM voice_call_logs WHERE created_ts < %s", (cutoff,))
        return
    db_data = _load_local_json()
    db_data["lobby_chat_messages"] = [m for m in db_data.get("lobby_chat_messages", []) if float(m.get("created_ts", 0)) >= cutoff]
    db_data["direct_chat_messages"] = [m for m in db_data.get("direct_chat_messages", []) if float(m.get("created_ts", 0)) >= cutoff]
    db_data["room_chat_archive"] = [m for m in db_data.get("room_chat_archive", []) if float(m.get("created_ts", 0)) >= cutoff]
    db_data["voice_call_logs"] = [m for m in db_data.get("voice_call_logs", []) if float(m.get("created_ts", 0)) >= cutoff]
    _save_local_json(db_data)


async def add_lobby_chat_msg(
    msg_id: str,
    client_id: str,
    name: str,
    avatar: str,
    text: str,
    images: List[str],
    is_system: bool,
    time_str: str,
    created_ts: float,
):
    imgs_json = json.dumps((images or [])[:2], ensure_ascii=False)
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    """
                    INSERT INTO lobby_chat_messages
                    (msg_id, client_id, name, avatar, text, images_json, is_system, reactions_json, reaction_names_json, is_deleted, deleted_by, created_ts, time_str)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, '{}', '{}', FALSE, '', %s, %s)
                    """,
                    (msg_id, client_id, name, avatar, text, imgs_json, is_system, created_ts, time_str),
                )
        return
    db_data = _load_local_json()
    db_data.setdefault("lobby_chat_messages", []).append({
        "msg_id": msg_id,
        "client_id": client_id,
        "name": name,
        "avatar": avatar,
        "text": text,
        "images_json": imgs_json,
        "is_system": is_system,
        "reactions_json": "{}",
        "reaction_names_json": "{}",
        "is_deleted": False,
        "deleted_by": "",
        "deleted_at": None,
        "created_ts": created_ts,
        "time_str": time_str,
    })
    _save_local_json(db_data)


async def add_direct_chat_msg(
    msg_id: str,
    client_id: str,
    name: str,
    avatar: str,
    to_client_id: str,
    to_name: str,
    text: str,
    images: List[str],
    time_str: str,
    created_ts: float,
    channel: str = "ロビー",
):
    pair_key = make_pair_key(client_id, to_client_id)
    imgs_json = json.dumps((images or [])[:2], ensure_ascii=False)
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    """
                    INSERT INTO direct_chat_messages
                    (msg_id, pair_key, client_id, name, avatar, to_client_id, to_name, text, images_json, reactions_json, reaction_names_json, is_deleted, deleted_by, created_ts, time_str, channel)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, '{}', '{}', FALSE, '', %s, %s, %s)
                    """,
                    (msg_id, pair_key, client_id, name, avatar, to_client_id, to_name, text, imgs_json, created_ts, time_str, channel),
                )
        return
    db_data = _load_local_json()
    db_data.setdefault("direct_chat_messages", []).append({
        "msg_id": msg_id,
        "pair_key": pair_key,
        "client_id": client_id,
        "name": name,
        "avatar": avatar,
        "to_client_id": to_client_id,
        "to_name": to_name,
        "text": text,
        "images_json": imgs_json,
        "reactions_json": "{}",
        "reaction_names_json": "{}",
        "is_deleted": False,
        "deleted_by": "",
        "deleted_at": None,
        "created_ts": created_ts,
        "time_str": time_str,
        "channel": channel,
    })
    _save_local_json(db_data)


def _row_to_chat_dict(row: Dict[str, Any], is_direct: bool = False) -> Dict[str, Any]:
    try:
        imgs = json.loads(row.get("images_json") or "[]")
    except Exception:
        imgs = []
    try:
        rx = json.loads(row.get("reactions_json") or "{}")
    except Exception:
        rx = {}
    try:
        rx_names = json.loads(row.get("reaction_names_json") or "{}")
    except Exception:
        rx_names = {}
    return {
        "msgId": row.get("msg_id", ""),
        "clientId": row.get("client_id", ""),
        "name": row.get("name", ""),
        "avatar": row.get("avatar", ""),
        "text": row.get("text", ""),
        "images": imgs if isinstance(imgs, list) else [],
        "isSystem": bool(row.get("is_system", False)),
        "toClientId": row.get("to_client_id", "") if is_direct else "",
        "toName": row.get("to_name", "") if is_direct else "",
        "time": row.get("time_str", ""),
        "ts": float(row.get("created_ts", 0) or 0),
        "reactions": rx if isinstance(rx, dict) else {},
        "reactionNames": rx_names if isinstance(rx_names, dict) else {},
        "isDeleted": bool(row.get("is_deleted", False)),
        "deletedBy": row.get("deleted_by", "") or "",
        "channel": row.get("channel", "ロビー") if is_direct else "ロビー",
    }


def _rows_to_dicts(cur, rows) -> List[Dict[str, Any]]:
    if not rows or not cur.description:
        return []
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, r)) for r in rows]


async def get_chat_for_user(client_id: str, is_gm: bool = False) -> List[Dict[str, Any]]:
    import time as _time
    cutoff_24h = _time.time() - CHAT_USER_TTL_SECONDS
    lobby_rows: List[Dict[str, Any]] = []
    direct_rows: List[Dict[str, Any]] = []

    if USE_POSTGRES:
        if pool:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    if is_gm:
                        await cur.execute(
                            """
                            SELECT * FROM lobby_chat_messages
                            WHERE created_ts >= %s
                            ORDER BY created_ts DESC
                            LIMIT %s
                            """,
                            (cutoff_24h, LOBBY_PUBLIC_LIMIT),
                        )
                    else:
                        await cur.execute(
                            """
                            SELECT * FROM lobby_chat_messages
                            WHERE is_deleted = FALSE AND created_ts >= %s
                            ORDER BY created_ts DESC
                            LIMIT %s
                            """,
                            (cutoff_24h, LOBBY_PUBLIC_LIMIT),
                        )
                    lobby_rows = _rows_to_dicts(cur, await cur.fetchall())

                    if is_gm:
                        await cur.execute(
                            """
                            SELECT * FROM direct_chat_messages
                            WHERE created_ts >= %s AND channel = 'ロビー'
                            ORDER BY created_ts DESC
                            LIMIT 300
                            """,
                            (cutoff_24h,),
                        )
                    else:
                        await cur.execute(
                            """
                            SELECT * FROM direct_chat_messages
                            WHERE is_deleted = FALSE AND created_ts >= %s
                              AND (client_id = %s OR to_client_id = %s)
                            ORDER BY created_ts DESC
                            """,
                            (cutoff_24h, client_id, client_id),
                        )
                    direct_rows = _rows_to_dicts(cur, await cur.fetchall())
    else:
        db_data = _load_local_json()
        all_lobby = [
            m for m in db_data.get("lobby_chat_messages", [])
            if float(m.get("created_ts", 0)) >= cutoff_24h and (is_gm or not m.get("is_deleted"))
        ]
        all_lobby.sort(key=lambda x: float(x.get("created_ts", 0)), reverse=True)
        lobby_rows = all_lobby[:LOBBY_PUBLIC_LIMIT]

        all_direct = [
            m for m in db_data.get("direct_chat_messages", [])
            if float(m.get("created_ts", 0)) >= cutoff_24h
            and (
                (is_gm and m.get("channel", "ロビー") == "ロビー")
                or (not m.get("is_deleted") and (m.get("client_id") == client_id or m.get("to_client_id") == client_id))
            )
        ]
        all_direct.sort(key=lambda x: float(x.get("created_ts", 0)), reverse=True)
        direct_rows = all_direct[:300] if is_gm else all_direct

    # Enforce per-pair 30 active message cap on direct messages (independent of 80 lobby limit!)
    pair_counts: Dict[str, int] = {}
    filtered_direct: List[Dict[str, Any]] = []
    for r in direct_rows:
        pk = r.get("pair_key") or make_pair_key(r.get("client_id", ""), r.get("to_client_id", ""))
        if not r.get("is_deleted"):
            cnt = pair_counts.get(pk, 0)
            if cnt >= DIRECT_PAIR_LIMIT:
                continue
            pair_counts[pk] = cnt + 1
        filtered_direct.append(_row_to_chat_dict(r, is_direct=True))

    merged = [_row_to_chat_dict(r, is_direct=False) for r in lobby_rows] + filtered_direct
    merged.sort(key=lambda x: x["ts"])
    return merged


async def cancel_chat_msg(msg_id: str, requester_id: str, is_gm: bool = False) -> bool:
    import time as _time
    now_ts = _time.time()
    if USE_POSTGRES:
        if not pool:
            return False
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                for tbl in ("lobby_chat_messages", "direct_chat_messages"):
                    if is_gm:
                        await cur.execute(
                            f"UPDATE {tbl} SET is_deleted = TRUE, deleted_by = %s, deleted_at = %s WHERE msg_id = %s AND is_deleted = FALSE",
                            (requester_id, now_ts, msg_id),
                        )
                    else:
                        await cur.execute(
                            f"UPDATE {tbl} SET is_deleted = TRUE, deleted_by = %s, deleted_at = %s WHERE msg_id = %s AND client_id = %s AND is_deleted = FALSE",
                            (requester_id, now_ts, msg_id, requester_id),
                        )
                    if cur.rowcount and cur.rowcount > 0:
                        return True
        return False

    db_data = _load_local_json()
    for key in ("lobby_chat_messages", "direct_chat_messages"):
        for m in db_data.get(key, []):
            if m.get("msg_id") == msg_id and not m.get("is_deleted"):
                if is_gm or m.get("client_id") == requester_id:
                    m["is_deleted"] = True
                    m["deleted_by"] = requester_id
                    m["deleted_at"] = now_ts
                    _save_local_json(db_data)
                    return True
    return False


async def toggle_chat_msg_reaction(msg_id: str, client_id: str, user_name: str, emoji: str) -> bool:
    def _apply_rx(rx_str: str, rx_names_str: str):
        try:
            rx = json.loads(rx_str or "{}")
        except Exception:
            rx = {}
        try:
            rx_names = json.loads(rx_names_str or "{}")
        except Exception:
            rx_names = {}
        users_list = list(rx.get(emoji, []) or [])
        if client_id in users_list:
            users_list.remove(client_id)
        else:
            users_list.append(client_id)
        if users_list:
            rx[emoji] = users_list
        else:
            rx.pop(emoji, None)
        rx_names[client_id] = user_name
        return json.dumps(rx, ensure_ascii=False), json.dumps(rx_names, ensure_ascii=False)

    if USE_POSTGRES:
        if not pool:
            return False
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                for tbl in ("lobby_chat_messages", "direct_chat_messages"):
                    await cur.execute(
                        f"SELECT reactions_json, reaction_names_json FROM {tbl} WHERE msg_id = %s",
                        (msg_id,),
                    )
                    row = await cur.fetchone()
                    if row:
                        new_rx, new_names = _apply_rx(row[0], row[1])
                        await cur.execute(
                            f"UPDATE {tbl} SET reactions_json = %s, reaction_names_json = %s WHERE msg_id = %s",
                            (new_rx, new_names, msg_id),
                        )
                        return True
        return False

    db_data = _load_local_json()
    for key in ("lobby_chat_messages", "direct_chat_messages"):
        for m in db_data.get(key, []):
            if m.get("msg_id") == msg_id:
                new_rx, new_names = _apply_rx(m.get("reactions_json", "{}"), m.get("reaction_names_json", "{}"))
                m["reactions_json"] = new_rx
                m["reaction_names_json"] = new_names
                _save_local_json(db_data)
                return True
    return False


async def get_gm_chat_archive_7d(limit: int = 300) -> Dict[str, List[Dict[str, Any]]]:
    import time as _time
    now_ts = _time.time()
    cutoff_7d = now_ts - CHAT_GM_RETENTION_SECONDS
    cutoff_24h = now_ts - CHAT_USER_TTL_SECONDS
    lobby_rows: List[Dict[str, Any]] = []
    direct_rows: List[Dict[str, Any]] = []

    if USE_POSTGRES:
        if pool:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT * FROM lobby_chat_messages WHERE created_ts >= %s ORDER BY created_ts DESC LIMIT %s",
                        (cutoff_7d, limit),
                    )
                    lobby_rows = _rows_to_dicts(cur, await cur.fetchall())
                    await cur.execute(
                        "SELECT * FROM direct_chat_messages WHERE created_ts >= %s ORDER BY created_ts DESC LIMIT %s",
                        (cutoff_7d, limit),
                    )
                    direct_rows = _rows_to_dicts(cur, await cur.fetchall())
    else:
        db_data = _load_local_json()
        lobby_rows = sorted(
            [m for m in db_data.get("lobby_chat_messages", []) if float(m.get("created_ts", 0)) >= cutoff_7d],
            key=lambda x: float(x.get("created_ts", 0)),
            reverse=True,
        )[:limit]
        direct_rows = sorted(
            [m for m in db_data.get("direct_chat_messages", []) if float(m.get("created_ts", 0)) >= cutoff_7d],
            key=lambda x: float(x.get("created_ts", 0)),
            reverse=True,
        )[:limit]

    def _fmt(r: Dict[str, Any], is_d: bool) -> Dict[str, Any]:
        d = _row_to_chat_dict(r, is_direct=is_d)
        d["isExpired24h"] = (d["ts"] < cutoff_24h)
        jst = datetime.timezone(datetime.timedelta(hours=9))
        dt = datetime.datetime.fromtimestamp(d["ts"], jst)
        d["fullTime"] = dt.strftime("%Y-%m-%d %H:%M:%S")
        return d

    room_rows: List[Dict[str, Any]] = []
    voice_rows: List[Dict[str, Any]] = []
    if USE_POSTGRES:
        if pool:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT msg_id, room_id, room_name, client_id, name, avatar, text, images_json, to_client_id, to_name, is_system, created_ts "
                        "FROM room_chat_archive WHERE created_ts >= %s ORDER BY created_ts DESC LIMIT %s",
                        (cutoff_7d, limit),
                    )
                    room_rows = _rows_to_dicts(cur, await cur.fetchall())
                    await cur.execute(
                        "SELECT log_id, room_id, room_name, client_id, name, event, created_ts "
                        "FROM voice_call_logs WHERE created_ts >= %s ORDER BY created_ts DESC LIMIT %s",
                        (cutoff_7d, limit),
                    )
                    voice_rows = _rows_to_dicts(cur, await cur.fetchall())
    else:
        db_data = _load_local_json()
        room_rows = sorted(
            [m for m in db_data.get("room_chat_archive", []) if float(m.get("created_ts", 0)) >= cutoff_7d],
            key=lambda x: float(x.get("created_ts", 0)),
            reverse=True,
        )[:limit]
        voice_rows = sorted(
            [v for v in db_data.get("voice_call_logs", []) if float(v.get("created_ts", 0)) >= cutoff_7d],
            key=lambda x: float(x.get("created_ts", 0)),
            reverse=True,
        )[:limit]

    jst = datetime.timezone(datetime.timedelta(hours=9))
    def _fmt_room(r: Dict[str, Any]) -> Dict[str, Any]:
        ts = float(r.get("created_ts", 0) or 0)
        dt = datetime.datetime.fromtimestamp(ts, jst) if ts else datetime.datetime.now(jst)
        try:
            imgs = json.loads(r.get("images_json") or "[]")
        except Exception:
            imgs = []
        return {
            "msgId": r.get("msg_id", ""),
            "roomId": r.get("room_id", ""),
            "roomName": r.get("room_name", ""),
            "clientId": r.get("client_id", ""),
            "name": r.get("name", ""),
            "text": r.get("text", ""),
            "images": imgs if isinstance(imgs, list) else [],
            "toClientId": r.get("to_client_id", ""),
            "toName": r.get("to_name", ""),
            "isSystem": bool(r.get("is_system", False)),
            "ts": ts,
            "fullTime": dt.strftime("%Y-%m-%d %H:%M:%S"),
        }

    def _fmt_voice(v: Dict[str, Any]) -> Dict[str, Any]:
        ts = float(v.get("created_ts", 0) or 0)
        dt = datetime.datetime.fromtimestamp(ts, jst) if ts else datetime.datetime.now(jst)
        return {
            "logId": v.get("log_id", ""),
            "roomId": v.get("room_id", ""),
            "roomName": v.get("room_name", ""),
            "clientId": v.get("client_id", ""),
            "name": v.get("name", ""),
            "event": v.get("event", ""),
            "ts": ts,
            "fullTime": dt.strftime("%Y-%m-%d %H:%M:%S"),
        }

    return {
        "lobby": [_fmt(r, False) for r in lobby_rows],
        "direct": [_fmt(r, True) for r in direct_rows],
        "room": [_fmt_room(r) for r in room_rows],
        "voiceLogs": [_fmt_voice(v) for v in voice_rows],
    }


async def save_room_chat_msg(
    msg_id: str,
    room_id: str,
    room_name: str,
    client_id: str,
    name: str,
    avatar: str,
    text: str,
    images: Optional[List[str]] = None,
    to_client_id: str = "",
    to_name: str = "",
    is_system: bool = False,
):
    import time as _time
    ts = _time.time()
    imgs_json = json.dumps((images or [])[:2], ensure_ascii=False)
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    """
                    INSERT INTO room_chat_archive
                    (msg_id, room_id, room_name, client_id, name, avatar, text, images_json, to_client_id, to_name, is_system, created_ts)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    ON CONFLICT (msg_id) DO NOTHING
                    """,
                    (msg_id, room_id, room_name, client_id, name, avatar or "", text or "", imgs_json, to_client_id or "", to_name or "", bool(is_system), ts),
                )
        return
    db_data = _load_local_json()
    arr = db_data.setdefault("room_chat_archive", [])
    arr.append({
        "msg_id": msg_id,
        "room_id": room_id,
        "room_name": room_name,
        "client_id": client_id,
        "name": name,
        "avatar": avatar or "",
        "text": text or "",
        "images_json": imgs_json,
        "to_client_id": to_client_id or "",
        "to_name": to_name or "",
        "is_system": bool(is_system),
        "created_ts": ts,
    })
    cutoff = ts - CHAT_GM_RETENTION_SECONDS
    db_data["room_chat_archive"] = [x for x in arr if float(x.get("created_ts", 0)) >= cutoff][-1000:]
    _save_local_json(db_data)


async def save_voice_call_log(room_id: str, room_name: str, client_id: str, name: str, event: str):
    import time as _time, random as _random, string as _string
    ts = _time.time()
    log_id = f"vlog_{int(ts*1000)}_{''.join(_random.choices(_string.ascii_lowercase + _string.digits, k=5))}"
    if USE_POSTGRES:
        if not pool:
            return
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute(
                    """
                    INSERT INTO voice_call_logs (log_id, room_id, room_name, client_id, name, event, created_ts)
                    VALUES (%s, %s, %s, %s, %s, %s, %s)
                    """,
                    (log_id, room_id, room_name, client_id, name, event, ts),
                )
        return
    db_data = _load_local_json()
    arr = db_data.setdefault("voice_call_logs", [])
    arr.append({
        "log_id": log_id,
        "room_id": room_id,
        "room_name": room_name,
        "client_id": client_id,
        "name": name,
        "event": event,
        "created_ts": ts,
    })
    cutoff = ts - CHAT_GM_RETENTION_SECONDS
    db_data["voice_call_logs"] = [x for x in arr if float(x.get("created_ts", 0)) >= cutoff][-1000:]
    _save_local_json(db_data)