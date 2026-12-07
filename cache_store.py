"""Local disk cache for vSRO Admin Tool reference data, accounts, characters, items, and searches."""

from __future__ import annotations

import json
import os
import time
from pathlib import Path
from typing import Any

from db import DbConfig

CACHE_SCHEMA_VERSION = 1
MAX_SEARCH_CACHE_ENTRIES = 60


class AdminCacheStore:
    """Persists DB snapshots and recent search results next to the Admin Tool."""

    def __init__(self, cache_path: Path, config: DbConfig) -> None:
        self.cache_path = cache_path
        self.db_key = self.make_db_key(config)
        self.data: dict[str, Any] = self._empty_data()

    @staticmethod
    def make_db_key(config: DbConfig) -> str:
        return f"{config.sql_server}|{config.db_account}|{config.db_shard}"

    def _empty_data(self) -> dict[str, Any]:
        return {
            "schema_version": CACHE_SCHEMA_VERSION,
            "db_key": self.db_key,
            "updated_at": "",
            "catalog": [],
            "magic_opts": [],
            "accounts_all": [],
            "characters_all": [],
            "account_searches": {},
            "character_searches": {},
            "storage_items": {},
        }

    def load(self) -> bool:
        """Load cache from disk if it matches the current SQL Server & DB key."""
        if not self.cache_path.is_file():
            return False
        try:
            raw = json.loads(self.cache_path.read_text(encoding="utf-8"))
        except Exception:
            return False
        if (
            not isinstance(raw, dict)
            or raw.get("schema_version") != CACHE_SCHEMA_VERSION
            or raw.get("db_key") != self.db_key
        ):
            return False
        base = self._empty_data()
        base.update(raw)
        self.data = base
        return True

    def save(self) -> None:
        """Atomically persist the cache to disk."""
        self.cache_path.parent.mkdir(parents=True, exist_ok=True)
        self.data["schema_version"] = CACHE_SCHEMA_VERSION
        self.data["db_key"] = self.db_key
        self.data["updated_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
        tmp_path = self.cache_path.with_suffix(".tmp")
        tmp_path.write_text(json.dumps(self.data, ensure_ascii=True), encoding="utf-8")
        os.replace(tmp_path, self.cache_path)

    def reset_for_config(self, config: DbConfig) -> None:
        self.db_key = self.make_db_key(config)
        self.data = self._empty_data()

    def clear_all(self) -> None:
        self.data = self._empty_data()
        if self.cache_path.is_file():
            try:
                self.cache_path.unlink()
            except OSError:
                pass

    # ------------------------------------------------------------------
    # Search & Snapshot Helpers
    # ------------------------------------------------------------------
    def _trim_dict(self, d: dict[str, Any]) -> None:
        while len(d) > MAX_SEARCH_CACHE_ENTRIES:
            oldest_key = next(iter(d))
            del d[oldest_key]

    def get_account_search(self, term: str) -> list[dict[str, Any]] | None:
        norm = term.strip().lower()
        searches = self.data.get("account_searches", {})
        if norm in searches:
            return searches[norm]
        # Fallback: filter cached full accounts snapshot in-memory
        all_accs = self.data.get("accounts_all")
        if all_accs:
            if not norm:
                return list(all_accs)
            return [
                a
                for a in all_accs
                if norm in str(a.get("StrUserID", "")).lower() or norm == str(a.get("JID", ""))
            ]
        return None

    def put_account_search(self, term: str, rows: list[dict[str, Any]]) -> None:
        norm = term.strip().lower()
        if norm == "":
            self.data["accounts_all"] = rows
        searches = self.data.setdefault("account_searches", {})
        searches[norm] = rows
        self._trim_dict(searches)

    def get_character_search(self, term: str) -> list[dict[str, Any]] | None:
        norm = term.strip().lower()
        searches = self.data.get("character_searches", {})
        if norm in searches:
            return searches[norm]
        all_chars = self.data.get("characters_all")
        if all_chars:
            if not norm:
                return list(all_chars)
            return [
                c
                for c in all_chars
                if norm in str(c.get("CharName16", "")).lower()
                or norm in str(c.get("AccountID", "")).lower()
                or norm == str(c.get("CharID", ""))
            ]
        return None

    def put_character_search(self, term: str, rows: list[dict[str, Any]]) -> None:
        norm = term.strip().lower()
        if norm == "":
            self.data["characters_all"] = rows
        searches = self.data.setdefault("character_searches", {})
        searches[norm] = rows
        self._trim_dict(searches)

    def invalidate_dynamic_searches(self) -> None:
        """Clear cached account/character search slices after a DB write."""
        self.data["account_searches"] = {}
        self.data["character_searches"] = {}

    def get_storage_items(self, storage_type: int, char_id: int, user_jid: int) -> list[dict[str, Any]] | None:
        key = f"{storage_type}:{char_id}:{user_jid}"
        return self.data.get("storage_items", {}).get(key)

    def put_storage_items(
        self, storage_type: int, char_id: int, user_jid: int, rows: list[dict[str, Any]]
    ) -> None:
        key = f"{storage_type}:{char_id}:{user_jid}"
        st = self.data.setdefault("storage_items", {})
        st[key] = rows
        self._trim_dict(st)
