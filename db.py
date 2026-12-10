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


def now_jst_full() -> str:
    jst = datetime.timezone(datetime.timedelta(hours=9))
    return datetime.datetime.now(jst).strftime("%Y-%m-%d %H:%M")


def default_user_record(client_id: str, name: str = "") -> Dict[str, Any]:
    now_s = now_jst_full()
    return {
        "client_id": client_id,
        "transfer_code": "",
        "name": name or f"プレイヤー_{client_id[-4:]}",
        "bio": "",
        "equipped_title": "",
        "equipped_color": "gold",
        "titles": [],
        "login_count": 0,
        "first_login_at": now_s,
        "last_login_at": now_s,
        "is_muted": False,
        "is_banned": False,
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
        return {
            "users": {},
            "ghost_events": [],
            "gm_messages": [],
            "unregistered_logs": [],
            "featured_decks": [],
        }
    try:
        data = json.loads(LOCAL_DB_FILE.read_text(encoding="utf-8"))
        data.setdefault("users", {})
        data.setdefault("ghost_events", [])
        data.setdefault("gm_messages", [])
        data.setdefault("unregistered_logs", [])
        data.setdefault("featured_decks", [])
        return data
    except Exception:
        return {
            "users": {},
            "ghost_events": [],
            "gm_messages": [],
            "unregistered_logs": [],
            "featured_decks": [],
        }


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
                            login_count INTEGER NOT NULL DEFAULT 0,
                            first_login_at TEXT NOT NULL DEFAULT '',
                            last_login_at TEXT NOT NULL DEFAULT '',
                            is_muted BOOLEAN NOT NULL DEFAULT FALSE,
                            is_banned BOOLEAN NOT NULL DEFAULT FALSE,
                            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                        );
                    """)
                    # 既存テーブルへのカラム自動追加マイグレーション
                    alter_stmts = [
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS login_count INTEGER NOT NULL DEFAULT 0;",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS first_login_at TEXT NOT NULL DEFAULT '';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS last_login_at TEXT NOT NULL DEFAULT '';",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS is_muted BOOLEAN NOT NULL DEFAULT FALSE;",
                        "ALTER TABLE users ADD COLUMN IF NOT EXISTS is_banned BOOLEAN NOT NULL DEFAULT FALSE;",
                    ]
                    for stmt in alter_stmts:
                        await cur.execute(stmt)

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
            print("PostgreSQL (Neon) データベースへの接続と初期化が完了しました。")
        except Exception as e:
            print(f"PostgreSQL 接続エラー（ローカルJSONにフォールバックします）: {e}")
            USE_POSTGRES = False
            pool = None
    if not USE_POSTGRES:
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


def _merge_user_defaults(row_dict: Dict[str, Any]) -> Dict[str, Any]:
    base = default_user_record(row_dict["client_id"], row_dict.get("name", ""))
    base["transfer_code"] = row_dict.get("transfer_code") or ""
    base["bio"] = row_dict.get("bio") or ""
    base["equipped_title"] = row_dict.get("equipped_title") or ""
    base["titles"] = row_dict.get("titles") or []
    base["login_count"] = int(row_dict.get("login_count") or 0)
    base["first_login_at"] = row_dict.get("first_login_at") or base["first_login_at"]
    base["last_login_at"] = row_dict.get("last_login_at") or base["last_login_at"]
    base["is_muted"] = bool(row_dict.get("is_muted", False))
    base["is_banned"] = bool(row_dict.get("is_banned", False))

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


async def get_or_create_user(client_id: str, name: str = "", record_login: bool = False) -> Dict[str, Any]:
    now_s = now_jst_full()
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        """
                        SELECT client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json,
                               login_count, first_login_at, last_login_at, is_muted, is_banned
                        FROM users WHERE client_id = %s
                        """,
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
                            "login_count": row[7],
                            "first_login_at": row[8] or now_s,
                            "last_login_at": row[9] or now_s,
                            "is_muted": row[10],
                            "is_banned": row[11],
                        })
                        if record_login:
                            user["login_count"] += 1
                            user["last_login_at"] = now_s
                            if not row[8]:
                                user["first_login_at"] = now_s
                            await cur.execute(
                                """
                                UPDATE users
                                SET name = %s, login_count = %s, first_login_at = %s, last_login_at = %s, updated_at = CURRENT_TIMESTAMP
                                WHERE client_id = %s
                                """,
                                (user["name"], user["login_count"], user["first_login_at"], user["last_login_at"], client_id),
                            )
                        elif name and name != row[2]:
                            await cur.execute(
                                "UPDATE users SET name = %s, updated_at = CURRENT_TIMESTAMP WHERE client_id = %s",
                                (name, client_id),
                            )
                        return user
                    else:
                        user = default_user_record(client_id, name)
                        user["login_count"] = 1 if record_login else 0
                        user["first_login_at"] = now_s
                        user["last_login_at"] = now_s
                        await cur.execute(
                            """
                            INSERT INTO users (client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json,
                                               login_count, first_login_at, last_login_at, is_muted, is_banned)
                            VALUES (%s, NULL, %s, %s, %s, %s, %s, %s, %s, %s, FALSE, FALSE)
                            ON CONFLICT (client_id) DO NOTHING
                            """,
                            (
                                user["client_id"],
                                user["name"],
                                user["bio"],
                                user["equipped_title"],
                                json.dumps(user["titles"], ensure_ascii=False),
                                json.dumps(user["stats"], ensure_ascii=False),
                                user["login_count"],
                                user["first_login_at"],
                                user["last_login_at"],
                            ),
                        )
                        return user
        except Exception as e:
            print(f"DB get_or_create_user エラー（フォールバック）: {e}")

    db = _load_local_json()
    users = db.setdefault("users", {})
    if client_id in users:
        user = _merge_user_defaults(users[client_id])
        changed = False
        if name and name != user["name"]:
            user["name"] = name
            changed = True
        if record_login:
            user["login_count"] += 1
            user["last_login_at"] = now_s
            changed = True
        if changed:
            users[client_id] = user
            _save_local_json(db)
        return user

    user = default_user_record(client_id, name)
    user["login_count"] = 1 if record_login else 0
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
                        INSERT INTO users (client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json,
                                           login_count, first_login_at, last_login_at, is_muted, is_banned, updated_at)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                        ON CONFLICT (client_id) DO UPDATE SET
                            transfer_code = EXCLUDED.transfer_code,
                            name = EXCLUDED.name,
                            bio = EXCLUDED.bio,
                            equipped_title = EXCLUDED.equipped_title,
                            titles_json = EXCLUDED.titles_json,
                            stats_json = EXCLUDED.stats_json,
                            login_count = EXCLUDED.login_count,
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
                            user.get("bio", "")[:100],
                            user.get("equipped_title", ""),
                            json.dumps(user.get("titles", []), ensure_ascii=False),
                            json.dumps(user.get("stats", {}), ensure_ascii=False),
                            int(user.get("login_count", 0)),
                            user.get("first_login_at", ""),
                            user.get("last_login_at", ""),
                            bool(user.get("is_muted", False)),
                            bool(user.get("is_banned", False)),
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
                        """
                        SELECT client_id, transfer_code, name, bio, equipped_title, titles_json, stats_json,
                               login_count, first_login_at, last_login_at, is_muted, is_banned
                        FROM users WHERE transfer_code = %s
                        """,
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
                        "login_count": row[7],
                        "first_login_at": row[8],
                        "last_login_at": row[9],
                        "is_muted": row[10],
                        "is_banned": row[11],
                    })
        except Exception as e:
            print(f"DB find_user_by_transfer_code エラー: {e}")

    db = _load_local_json()
    for u in db.get("users", {}).values():
        if u.get("transfer_code") == code:
            return _merge_user_defaults(u)
    return None


async def migrate_user_data(from_cid: str, to_cid: str) -> tuple[bool, str]:
    """GM代理サポート：旧IDの戦績・称号を新IDへ統合・移行する"""
    if not from_cid or not to_cid or from_cid == to_cid:
        return False, "移行元と移行先のIDが正しくありません。"
    src = await get_or_create_user(from_cid)
    dst = await get_or_create_user(to_cid)

    # 称号を統合
    existing_ids = {t["id"] for t in dst["titles"]}
    for t in src["titles"]:
        if t["id"] not in existing_ids:
            dst["titles"].append(t)
            existing_ids.add(t["id"])
    if not dst.get("equipped_title") and src.get("equipped_title"):
        dst["equipped_title"] = src["equipped_title"]
        dst["equipped_color"] = src.get("equipped_color", "gold")

    # 戦績・学習履歴を合算
    s_st = src["stats"]
    d_st = dst["stats"]
    for k in ("matches", "wins", "rank_sum", "total_turns", "pass_count", "keep_one_opportunities", "keep_one_count"):
        d_st[k] = d_st.get(k, 0) + s_st.get(k, 0)

    for a_name, cnt in s_st.get("anime_counts", {}).items():
        d_st["anime_counts"][a_name] = d_st["anime_counts"].get(a_name, 0) + cnt
    for va_name, cnt in s_st.get("actor_counts", {}).items():
        d_st["actor_counts"][va_name] = d_st["actor_counts"].get(va_name, 0) + cnt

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
    """全ログイン履歴ユーザーのプロフィール・称号・ログイン回数・最終ログイン時刻一覧"""
    res = []
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        """
                        SELECT client_id, name, bio, equipped_title, titles_json, stats_json,
                               login_count, first_login_at, last_login_at, is_muted, is_banned
                        FROM users
                        ORDER BY last_login_at DESC, updated_at DESC
                        LIMIT 500
                        """
                    )
                    rows = await cur.fetchall()
                    for r in rows:
                        st = json.loads(r[5] or "{}")
                        titles = json.loads(r[4] or "[]")
                        eq = r[3] or ""
                        eq_color = "gold"
                        for t in titles:
                            if t.get("label") == eq:
                                eq_color = t.get("color", "gold")
                                break
                        top_animes = sorted(st.get("anime_counts", {}).items(), key=lambda x: x[1], reverse=True)[:5]
                        res.append({
                            "client_id": r[0],
                            "name": r[1],
                            "bio": r[2],
                            "equipped_title": eq,
                            "equipped_color": eq_color,
                            "titles": titles,
                            "total_turns": st.get("total_turns", 0),
                            "matches": st.get("matches", 0),
                            "wins": st.get("wins", 0),
                            "login_count": r[6] or 0,
                            "first_login_at": r[7] or "-",
                            "last_login_at": r[8] or "-",
                            "is_muted": bool(r[9]),
                            "is_banned": bool(r[10]),
                            "top_animes": [{"name": k, "count": v} for k, v in top_animes],
                        })
            return res
        except Exception as e:
            print(f"DB list_all_users_summary エラー: {e}")

    db = _load_local_json()
    for cid, u in db.get("users", {}).items():
        merged = _merge_user_defaults(u)
        st = merged.get("stats", {})
        top_animes = sorted(st.get("anime_counts", {}).items(), key=lambda x: x[1], reverse=True)[:5]
        res.append({
            "client_id": cid,
            "name": merged["name"],
            "bio": merged["bio"],
            "equipped_title": merged["equipped_title"],
            "equipped_color": merged["equipped_color"],
            "titles": merged["titles"],
            "total_turns": st.get("total_turns", 0),
            "matches": st.get("matches", 0),
            "wins": st.get("wins", 0),
            "login_count": merged["login_count"],
            "first_login_at": merged["first_login_at"],
            "last_login_at": merged["last_login_at"],
            "is_muted": merged["is_muted"],
            "is_banned": merged["is_banned"],
            "top_animes": [{"name": k, "count": v} for k, v in top_animes],
        })
    res.sort(key=lambda x: x.get("last_login_at", ""), reverse=True)
    return res


# --------- @GM メールボックス管理 ---------
async def add_gm_message(sender_id: str, sender_name: str, body: str):
    now_str = now_jst_full()
    mid = f"gmmsg_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"

    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "INSERT INTO gm_messages (msg_id, sender_id, sender_name, body, is_read, created_at) VALUES (%s, %s, %s, %s, FALSE, %s)",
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
        "is_read": False,
        "created_at": now_str,
    })
    if len(msgs) > 200:
        db["gm_messages"] = msgs[-200:]
    _save_local_json(db)


async def get_gm_messages() -> List[Dict[str, Any]]:
    if USE_POSTGRES and pool:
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

    db = _load_local_json()
    return list(reversed(db.get("gm_messages", [])[-200:]))


async def mark_gm_message_read(msg_id: str, is_read: bool = True):
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    if msg_id == "ALL":
                        await cur.execute("UPDATE gm_messages SET is_read = %s", (is_read,))
                    else:
                        await cur.execute("UPDATE gm_messages SET is_read = %s WHERE msg_id = %s", (is_read, msg_id))
            return
        except Exception as e:
            print(f"DB mark_gm_message_read エラー: {e}")

    db = _load_local_json()
    for m in db.get("gm_messages", []):
        if msg_id == "ALL" or m.get("msg_id") == msg_id:
            m["is_read"] = is_read
    _save_local_json(db)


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


# --------- 未登録作品（強制出し・宣言）ログ管理 ---------
async def add_unregistered_log(actor1: str, actor2: str, anime_name: str, declared_by: str):
    now_str = now_jst_full()
    lid = f"unreg_{''.join(random.choices(string.ascii_lowercase + string.digits, k=8))}"
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "INSERT INTO unregistered_logs (log_id, actor1, actor2, anime_name, declared_by, created_at) VALUES (%s, %s, %s, %s, %s, %s)",
                        (lid, actor1[:60], actor2[:60], anime_name[:100], declared_by[:40], now_str),
                    )
            return
        except Exception as e:
            print(f"DB add_unregistered_log エラー: {e}")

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
    if USE_POSTGRES and pool:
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

    db = _load_local_json()
    return list(reversed(db.get("unregistered_logs", [])[-150:]))


async def delete_unregistered_log(log_id: str):
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    if log_id == "ALL":
                        await cur.execute("DELETE FROM unregistered_logs")
                    else:
                        await cur.execute("DELETE FROM unregistered_logs WHERE log_id = %s", (log_id,))
            return
        except Exception as e:
            print(f"DB delete_unregistered_log エラー: {e}")

    db = _load_local_json()
    if log_id == "ALL":
        db["unregistered_logs"] = []
    else:
        db["unregistered_logs"] = [x for x in db.get("unregistered_logs", []) if x.get("log_id") != log_id]
    _save_local_json(db)


# --------- GM特選おすすめデッキ配信 ---------
async def get_featured_decks() -> List[Dict[str, Any]]:
    if USE_POSTGRES and pool:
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

    db = _load_local_json()
    return list(reversed(db.get("featured_decks", [])[-20:]))


async def add_featured_deck(title: str, description: str, deck_code: str):
    now_str = now_jst_full()
    did = f"deck_{''.join(random.choices(string.ascii_lowercase + string.digits, k=6))}"
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute(
                        "INSERT INTO featured_decks (deck_id, title, description, deck_code, created_at) VALUES (%s, %s, %s, %s, %s)",
                        (did, title[:40], description[:100], deck_code, now_str),
                    )
            return
        except Exception as e:
            print(f"DB add_featured_deck エラー: {e}")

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
    if USE_POSTGRES and pool:
        try:
            async with pool.connection() as conn:
                async with conn.cursor() as cur:
                    await cur.execute("DELETE FROM featured_decks WHERE deck_id = %s", (deck_id,))
            return
        except Exception as e:
            print(f"DB delete_featured_deck エラー: {e}")

    db = _load_local_json()
    db["featured_decks"] = [d for d in db.get("featured_decks", []) if d.get("deck_id") != deck_id]
    _save_local_json(db)


# --------- 期間限定ゴーストイベント管理 ---------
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