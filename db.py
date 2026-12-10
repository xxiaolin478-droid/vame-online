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


def default_user_record(client_id: str, name: str = "") -> Dict[str, Any]:
    return {
        "client_id": client_id,
        "transfer_code": "",
        "name": name or f"プレイヤー_{client_id[-4:]}",
        "bio": "",
        "equipped_title": "",
        "equipped_color": "gold",
        "titles": [],
        "stats": {
            "matches": 0,
            "wins": 0,
            "rank_sum": 0,
            "total_turns": 0,
            "pass_count": 0,
            "keep_one_opportunities": 0,
            "keep_one_count": 0,
            "anime_counts": {},
            "actor_counts": {},
        },
    }


def _load_local_json() -> Dict[str, Any]:
    if not LOCAL_DB_FILE.exists():
        return {"users": {}, "ghost_events": [], "gm_messages": []}
    try:
        data = json.loads(LOCAL_DB_FILE.read_text(encoding="utf-8"))
        data.setdefault("users", {})
        data.setdefault("ghost_events", [])
        data.setdefault("gm_messages", [])
        return data
    except Exception:
        return {"users": {}, "ghost_events": [], "gm_messages": []}


def _save_local_json(data: Dict[str, Any]):
    try:
        LOCAL_DB_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception as e:
        print(f"ローカルJSON保存エラー: {e}")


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
                            transfer_code TEXT UNIQUE,
                            name TEXT NOT NULL,
                            bio TEXT NOT NULL DEFAULT '',
                            equipped_title TEXT NOT NULL DEFAULT '',
                            titles_json TEXT NOT NULL DEFAULT '[]',
                            stats_json TEXT NOT NULL DEFAULT '{}',
                            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                        );
                    """)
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
                            created_at TEXT NOT NULL
                        );
                    """)
            print("PostgreSQL (Neon) データベースへの接続と初期化が完了しました。")
        except Exception as e:
            print(f"PostgreSQL 接続エラー（ローカルJSONにフォールバックします）: {e}")
            USE_POSTGRES = False
            pool = None
    if not USE_POSTGRES:
        if not LOCAL_DB_FILE.exists():
            _save_local_json({"users": {}, "ghost_events": [], "gm_messages": []})
        print("ローカルJSONデータベースモードで起動しました。")


async def close_db():
    global pool
    if pool:
        try:
            await pool.close()
        except Exception:
            pass


def _merge_user_defaults(row_dict: Dict[str, Any]) -> Dict[str, Any]:
    base = default_user_record(row_dict["client_id"], row_dict.get("name", ""))
    base["transfer_code"] = row_dict.get("transfer_code") or ""
    base["bio"] = row_dict.get("bio") or ""
    base["equipped_title"] = row_dict.get("equipped_title") or ""
    base["titles"] = row_dict.get("titles") or []

    eq = base["equipped_title"]
    found_color = "gold"
    for t in base["titles"]:
        if t.get("label") == eq:
            found_color = t.get("color", "gold")
            break
    base["equipped_color"] = found_color

    st = row_dict.get("stats") or {}
    for k, v in base["stats"].items():
        if k not in st:
            st[k] = v
    base["stats"] = st
    return base


async def get_or_create_user(client_id: str, name: str = "") -> Dict[str, Any]:
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json FROM users WHERE client_id = %s",
                        (client_id,),
                    )
                    row = await cur.fetchone()
                    if row:
                        user = _merge_user_defaults({
                            "client_id": row[0],
                            "transfer_code": row[1],
                            "name": name or row[2],
                            "bio": row[3],
                            "equipped_title": row[4],
                            "titles": json.loads(row[5] or "[]"),
                            "stats": json.loads(row[6] or "{}"),
                        })
                        if name and name != row[2]:
                            await cur.execute(
                                "UPDATE users SET name = %s, updated_at = CURRENT_TIMESTAMP WHERE client_id = %s",
                                (name, client_id),
                            )
                        return user
                    else:
                        user = default_user_record(client_id, name)
                        await cur.execute(
                            """
                            INSERT INTO users (client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json)
                            VALUES (%s, NULL, %s, %s, %s, %s, %s)
                            ON CONFLICT (client_id) DO NOTHING
                            """,
                            (
                                user["client_id"],
                                user["name"],
                                user["bio"],
                                user["equipped_title"],
                                json.dumps(user["titles"], ensure_ascii=False),
                                json.dumps(user["stats"], ensure_ascii=False),
                            ),
                        )
                        return user
        except Exception as e:
            print(f"DB get_or_create_user エラー（フォールバック）: {e}")

    db = _load_local_json()
    users = db.setdefault("users", {})
    if client_id in users:
        user = _merge_user_defaults(users[client_id])
        if name and name != user["name"]:
            user["name"] = name
            users[client_id] = user
            _save_local_json(db)
        return user
    user = default_user_record(client_id, name)
    users[client_id] = user
    _save_local_json(db)
    return user


async def save_user(user: Dict[str, Any]):
    cid = user["client_id"]
    t_code = (user.get("transfer_code") or "").strip() or None
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        """
                        INSERT INTO users (client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json, updated_at)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                        ON CONFLICT (client_id) DO UPDATE SET
                            transfer_code = EXCLUDED.transfer_code,
                            name = EXCLUDED.name,
                            bio = EXCLUDED.bio,
                            equipped_title = EXCLUDED.equipped_title,
                            titles_json = EXCLUDED.titles_json,
                            stats_json = EXCLUDED.stats_json,
                            updated_at = CURRENT_TIMESTAMP
                        """,
                        (
                            cid,
                            t_code,
                            user["name"],
                            user.get("bio", "")[:100],
                            user.get("equipped_title", ""),
                            json.dumps(user.get("titles", []), ensure_ascii=False),
                            json.dumps(user.get("stats", {}), ensure_ascii=False),
                        ),
                    )
            return
        except Exception as e:
            print(f"DB save_user エラー: {e}")

    db = _load_local_json()
    db.setdefault("users", {})[cid] = user
    _save_local_json(db)


async def set_transfer_code(client_id: str, new_code: str) -> tuple[bool, str]:
    code = new_code.strip()
    if len(code) < 4 or len(code) > 32:
        return False, "引き継ぎコードは4〜32文字で設定してください。"
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute("SELECT client_id FROM users WHERE transfer_code = %s AND client_id != %s", (code, client_id))
                    if await cur.fetchone():
                        return False, "その引き継ぎコードはすでに使用されています。別の文字列にしてください。"
                    await cur.execute("UPDATE users SET transfer_code = %s WHERE client_id = %s", (code, client_id))
                    return True, "引き継ぎコードを保存しました！"
        except Exception as e:
            print(f"DB set_transfer_code エラー: {e}")

    db = _load_local_json()
    users = db.setdefault("users", {})
    for cid, u in users.items():
        if cid != client_id and u.get("transfer_code") == code:
            return False, "その引き継ぎコードはすでに使用されています。"
    if client_id in users:
        users[client_id]["transfer_code"] = code
        _save_local_json(db)
    return True, "引き継ぎコードを保存しました！"


async def find_user_by_transfer_code(code: str) -> Optional[Dict[str, Any]]:
    code = code.strip()
    if not code:
        return None
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json FROM users WHERE transfer_code = %s",
                        (code,),
                    )
                    row = await cur.fetchone()
                    if not row:
                        return None
                    return _merge_user_defaults({
                        "client_id": row[0],
                        "transfer_code": row[1],
                        "name": row[2],
                        "bio": row[3],
                        "equipped_title": row[4],
                        "titles": json.loads(row[5] or "[]"),
                        "stats": json.loads(row[6] or "{}"),
                    })
        except Exception as e:
            print(f"DB find_user_by_transfer_code エラー: {e}")

    db = _load_local_json()
    for u in db.get("users", {}).values():
        if u.get("transfer_code") == code:
            return _merge_user_defaults(u)
    return None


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
            if not user.get("equipped_title"):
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

    for anime_name, cnt in st.get("anime_counts", {}).items():
        if not anime_name:
            continue
        for tier_idx, suffix, req, color in ANIME_MASTER_TIERS:
            if cnt >= req:
                tid = f"anime_{anime_name}_{tier_idx}"
                label = f"{anime_name}使い・{suffix}"
                grant(tid, label, "anime", color)

    for actor_name, cnt in st.get("actor_counts", {}).items():
        if not actor_name:
            continue
        for tier_idx, suffix, req, color in ACTOR_FAN_TIERS:
            if cnt >= req:
                tid = f"actor_{actor_name}_{tier_idx}"
                label = f"{actor_name}ファン・{suffix}"
                grant(tid, label, "actor", color)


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
                "unlocked": (tid in owned_map) or (cnt >= req),
                "current": cnt,
                "target": req,
                "desc": f"『{anime_name}』を{req}回宣言",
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
                "unlocked": (tid in owned_map) or (cnt >= req),
                "current": cnt,
                "target": req,
                "desc": f"「{actor_name}」を{req}回使用",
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
        "anime": anime_list,
        "actor": actor_list,
        "special": special_list,
    }


async def list_all_users_summary() -> List[Dict[str, Any]]:
    res = []
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT client_id, name, bio, equipped_title, titles_json, stats_json FROM users ORDER BY updated_at DESC LIMIT 200"
                    )
                    rows = await cur.fetchall()
                    for r in rows:
                        st = json.loads(r[5] or "{}")
                        res.append({
                            "client_id": r[0],
                            "name": r[1],
                            "bio": r[2],
                            "equipped_title": r[3],
                            "titles": json.loads(r[4] or "[]"),
                            "total_turns": st.get("total_turns", 0),
                            "matches": st.get("matches", 0),
                            "wins": st.get("wins", 0),
                        })
            return res
        except Exception as e:
            print(f"DB list_all_users_summary エラー: {e}")

    db = _load_local_json()
    for cid, u in db.get("users", {}).items():
        st = u.get("stats", {})
        res.append({
            "client_id": cid,
            "name": u.get("name", ""),
            "bio": u.get("bio", ""),
            "equipped_title": u.get("equipped_title", ""),
            "titles": u.get("titles", []),
            "total_turns": st.get("total_turns", 0),
            "matches": st.get("matches", 0),
            "wins": st.get("wins", 0),
        })
    return res


async def add_gm_message(sender_id: str, sender_name: str, body: str):
    jst = datetime.timezone(datetime.timedelta(hours=9))
    now_str = datetime.datetime.now(jst).strftime("%Y-%m-%d %H:%M")
    mid = f"gmmsg_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"

    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "INSERT INTO gm_messages (msg_id, sender_id, sender_name, body, created_at) VALUES (%s, %s, %s, %s, %s)",
                        (mid, sender_id, sender_name, body[:500], now_str),
                    )
            return
        except Exception as e:
            print(f"DB add_gm_message エラー: {e}")

    db = _load_local_json()
    msgs = db.setdefault("gm_messages", [])
    msgs.append({
        "msg_id": mid,
        "sender_id": sender_id,
        "sender_name": sender_name,
        "body": body[:500],
        "created_at": now_str,
    })
    if len(msgs) > 100:
        db["gm_messages"] = msgs[-100:]
    _save_local_json(db)


async def get_gm_messages() -> List[Dict[str, Any]]:
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "SELECT msg_id, sender_id, sender_name, body, created_at FROM gm_messages ORDER BY created_at DESC LIMIT 80"
                    )
                    rows = await cur.fetchall()
                    return [
                        {
                            "msg_id": r[0],
                            "sender_id": r[1],
                            "sender_name": r[2],
                            "body": r[3],
                            "created_at": r[4],
                        }
                        for r in rows
                    ]
        except Exception as e:
            print(f"DB get_gm_messages エラー: {e}")

    db = _load_local_json()
    return list(reversed(db.get("gm_messages", [])[-80:]))


async def delete_gm_message(msg_id: str):
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute("DELETE FROM gm_messages WHERE msg_id = %s", (msg_id,))
            return
        except Exception as e:
            print(f"DB delete_gm_message エラー: {e}")

    db = _load_local_json()
    db["gm_messages"] = [m for m in db.get("gm_messages", []) if m.get("msg_id") != msg_id]
    _save_local_json(db)


async def get_active_ghost_events() -> List[Dict[str, Any]]:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    now_str = datetime.datetime.now(jst).strftime("%Y-%m-%dT%H:%M")
    active = []

    if USE_POSTGRES and pool:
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

    db = _load_local_json()
    for ev in db.get("ghost_events", []):
        if ev.get("is_active") and ev.get("expires_at", "") > now_str:
            active.append(ev)
    return active


async def upsert_ghost_event(ev: Dict[str, Any]):
    if USE_POSTGRES and pool:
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
            return
        except Exception as e:
            print(f"DB upsert_ghost_event エラー: {e}")

    db = _load_local_json()
    events = db.setdefault("ghost_events", [])
    events = [x for x in events if x["event_id"] != ev["event_id"]]
    events.append(ev)
    db["ghost_events"] = events
    _save_local_json(db)


async def delete_ghost_event(event_id: str):
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute("DELETE FROM ghost_events WHERE event_id = %s", (event_id,))
            return
        except Exception as e:
            print(f"DB delete_ghost_event エラー: {e}")

    db = _load_local_json()
    db["ghost_events"] = [x for x in db.get("ghost_events", []) if x["event_id"] != event_id]
    _save_local_json(db)