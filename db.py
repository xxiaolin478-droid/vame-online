import datetime
import json
import os
from pathlib import Path
from typing import Any, Dict, List, Optional

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
LOCAL_DB_FILE = Path(__file__).resolve().parent / "local_db.json"

# psycopg_pool がインストールされており、かつ DATABASE_URL が設定されていれば PostgreSQL を使用
USE_POSTGRES = False
pool = None

if DATABASE_URL:
    try:
        from psycopg_pool import AsyncConnectionPool

        USE_POSTGRES = True
    except ImportError:
        print("警告: psycopg_pool が見つからないためローカルJSON保存にフォールバックします。")


def default_user_record(client_id: str, name: str = "") -> Dict[str, Any]:
    return {
        "client_id": client_id,
        "transfer_code": "",
        "name": name or f"プレイヤー_{client_id[-4:]}",
        "bio": "",
        "equipped_title": "",
        "titles": [],  # [{"id": str, "label": str, "type": "auto"|"gm"|"event", "color": "gold"|"silver"|"blue"|"green"}]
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
        return {"users": {}, "ghost_events": []}
    try:
        return json.loads(LOCAL_DB_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {"users": {}, "ghost_events": []}


def _save_local_json(data: Dict[str, Any]):
    LOCAL_DB_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


async def init_db():
    """アプリ起動時にDB接続プールとテーブルを初期化"""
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
            print("PostgreSQL (Neon) データベースへの接続と初期化が完了しました。")
        except Exception as e:
            print(f"PostgreSQL 接続エラー（ローカルJSONにフォールバックします）: {e}")
            USE_POSTGRES = False
            pool = None
    else:
        if not LOCAL_DB_FILE.exists():
            _save_local_json({"users": {}, "ghost_events": []})
        print("ローカルJSONデータベースモードで起動しました。")


async def close_db():
    global pool
    if pool:
        await pool.close()


def _merge_user_defaults(row_dict: Dict[str, Any]) -> Dict[str, Any]:
    base = default_user_record(row_dict["client_id"], row_dict.get("name", ""))
    base["transfer_code"] = row_dict.get("transfer_code") or ""
    base["bio"] = row_dict.get("bio") or ""
    base["equipped_title"] = row_dict.get("equipped_title") or ""
    base["titles"] = row_dict.get("titles") or []
    st = row_dict.get("stats") or {}
    for k, v in base["stats"].items():
        if k not in st:
            st[k] = v
    base["stats"] = st
    return base


async def get_or_create_user(client_id: str, name: str = "") -> Dict[str, Any]:
    if USE_POSTGRES and pool:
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
                        await cur.execute("UPDATE users SET name = %s, updated_at = CURRENT_TIMESTAMP WHERE client_id = %s", (name, client_id))
                    return user
                else:
                    user = default_user_record(client_id, name)
                    await cur.execute(
                        """
                        INSERT INTO users (client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json)
                        VALUES (%s, NULL, %s, %s, %s, %s, %s)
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
    else:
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
    else:
        db = _load_local_json()
        db.setdefault("users", {})[cid] = user
        _save_local_json(db)


async def set_transfer_code(client_id: str, new_code: str) -> tuple[bool, str]:
    """引き継ぎコードを登録（重複チェック付き）"""
    code = new_code.strip()
    if len(code) < 4 or len(code) > 32:
        return False, "引き継ぎコードは4〜32文字で設定してください。"
    if USE_POSTGRES and pool:
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute("SELECT client_id FROM users WHERE transfer_code = %s AND client_id != %s", (code, client_id))
                if await cur.fetchone():
                    return False, "その引き継ぎコードはすでに使用されています。別の文字列にしてください。"
                await cur.execute("UPDATE users SET transfer_code = %s WHERE client_id = %s", (code, client_id))
                return True, "引き継ぎコードを保存しました！"
    else:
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
    else:
        db = _load_local_json()
        for u in db.get("users", {}).values():
            if u.get("transfer_code") == code:
                return _merge_user_defaults(u)
        return None


def evaluate_auto_titles(user: Dict[str, Any]):
    """戦績条件に基づく自動解放称号の判定"""
    st = user["stats"]
    existing_ids = {t["id"] for t in user["titles"]}

    def grant(tid: str, label: str, color: str):
        if tid not in existing_ids:
            user["titles"].append({"id": tid, "label": label, "type": "auto", "color": color})
            existing_ids.add(tid)
            if not user.get("equipped_title"):
                user["equipped_title"] = label

    if st["matches"] >= 1:
        grant("auto_first_play", "初陣プレイヤー", "green")
    if st["matches"] >= 10:
        grant("auto_10_plays", "常連バトラー", "blue")
    if st["matches"] >= 50:
        grant("auto_50_plays", "歴戦の声優通", "silver")
    if st["wins"] >= 1:
        grant("auto_first_win", "初優勝", "blue")
    if st["wins"] >= 5:
        grant("auto_5_wins", "5勝達成", "silver")
    if st["wins"] >= 20:
        grant("auto_20_wins", "20勝マスター", "gold")

    total_animes_declared = sum(st.get("anime_counts", {}).values())
    unique_animes_declared = len(st.get("anime_counts", {}))
    if total_animes_declared >= 30:
        grant("auto_30_decls", "共演ソムリエ", "blue")
    if unique_animes_declared >= 25:
        grant("auto_25_unique", "博識オタク", "gold")


async def list_all_users_summary() -> List[Dict[str, Any]]:
    """GMのゴーストイベント作成や称号管理用に全登録ユーザー概要を取得"""
    res = []
    if USE_POSTGRES and pool:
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
    else:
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


# --------- 期間限定ゴーストイベント管理 ---------
async def get_active_ghost_events() -> List[Dict[str, Any]]:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    now_str = datetime.datetime.now(jst).strftime("%Y-%m-%dT%H:%M")
    active = []

    if USE_POSTGRES and pool:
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
    else:
        db = _load_local_json()
        for ev in db.get("ghost_events", []):
            if ev.get("is_active") and ev.get("expires_at", "") > now_str:
                active.append(ev)
    return active


async def upsert_ghost_event(ev: Dict[str, Any]):
    if USE_POSTGRES and pool:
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
    else:
        db = _load_local_json()
        events = db.setdefault("ghost_events", [])
        events = [x for x in events if x["event_id"] != ev["event_id"]]
        events.append(ev)
        db["ghost_events"] = events
        _save_local_json(db)


async def delete_ghost_event(event_id: str):
    if USE_POSTGRES and pool:
        async with pool.connection() as conn:
            async with conn.cursor() as cur:
                await cur.execute("DELETE FROM ghost_events WHERE event_id = %s", (event_id,))
    else:
        db = _load_local_json()
        db["ghost_events"] = [x for x in db.get("ghost_events", []) if x["event_id"] != event_id]
        _save_local_json(db)