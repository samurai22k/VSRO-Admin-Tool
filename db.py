"""ADODB SQL Server database access layer for the vSRO Admin Tool."""

from __future__ import annotations

import hashlib
import json
import re
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

import win32com.client

from item_names import load_textdata_names

# ADODB DataTypeEnum constants
AD_INTEGER = 3
AD_DOUBLE = 5
AD_TINYINT = 16
AD_BIGINT = 20
AD_VARCHAR = 200
AD_VARWCHAR = 202
AD_PARAM_INPUT = 1

SECURITY_RANKS = {
    3: "Player (Normal Account)",
    6: "Game Master (GM)",
    7: "Head Game Master (GM Leader)",
    2: "Content Administrator",
    1: "Developer / Super Admin (Full GM)",
    5: "Game Monitor",
    4: "Content Marketer",
    10: "Test Account",
}


def md5_hex(text: str) -> str:
    """Return lowercase 32-char MD5 hex digest matching vSRO TB_User.password."""
    return hashlib.md5(text.encode("utf-8")).hexdigest().lower()


def is_valid_md5(value: str) -> bool:
    """Return True if value is a 32-character hex string."""
    return bool(re.fullmatch(r"[0-9a-fA-F]{32}", value.strip()))


def _escape_like(text: str) -> str:
    """Escape SQL Server LIKE wildcard characters using backslash."""
    return (
        text.replace("\\", "\\\\")
        .replace("%", "\\%")
        .replace("_", "\\_")
        .replace("[", "\\[")
    )


def _to_python(val: Any) -> Any:
    """Normalize COM/Decimal values returned by ADODB."""
    if val is None:
        return None
    if isinstance(val, Decimal):
        return int(val)
    return val


@dataclass
class DbConfig:
    """SQL Server and server folder configuration."""

    sql_server: str = r".\VSRO_TESTIN"
    sql_user: str = ""
    sql_password: str = ""
    db_account: str = "SRO_VT_ACCOUNT"
    db_shard: str = "SRO_VT_SHARD"
    db_log: str = "SRO_VT_LOG"
    db_cert: str = "SRO_CERTIFICATION"
    server_dir: str = r"D:\Vsro server test\VSRO_TestIn(EPVP)\VSRO_TestIn"
    textdata_dir: str = r"D:\Vsro server test\VSRO_TestIn(EPVP)\VSRO_TestIn\SMC\SR_GameRefData"
    gm_bridge_enabled: bool = True
    gm_bridge_host: str = "127.0.0.1"
    gm_bridge_port: int = 15779
    gm_bridge_locale: int = 22
    gm_bridge_version: int = 188
    gm_bridge_user: str = ""
    gm_bridge_password: str = ""
    gm_bridge_char: str = "AdminBridge"

    @classmethod
    def load(cls, path: Path) -> "DbConfig":
        """Load config from JSON file, falling back to defaults for missing keys."""
        if not path.is_file():
            cfg = cls()
            cfg.save(path)
            return cfg
        data = json.loads(path.read_text(encoding="utf-8"))
        defaults = cls()
        return cls(
            sql_server=data.get("sql_server", defaults.sql_server),
            sql_user=data.get("sql_user", defaults.sql_user),
            sql_password=data.get("sql_password", defaults.sql_password),
            db_account=data.get("db_account", defaults.db_account),
            db_shard=data.get("db_shard", defaults.db_shard),
            db_log=data.get("db_log", defaults.db_log),
            db_cert=data.get("db_cert", defaults.db_cert),
            server_dir=data.get("server_dir", defaults.server_dir),
            textdata_dir=data.get("textdata_dir", defaults.textdata_dir),
            gm_bridge_enabled=bool(data.get("gm_bridge_enabled", defaults.gm_bridge_enabled)),
            gm_bridge_host=str(data.get("gm_bridge_host", defaults.gm_bridge_host)),
            gm_bridge_port=int(data.get("gm_bridge_port", defaults.gm_bridge_port)),
            gm_bridge_locale=int(data.get("gm_bridge_locale", defaults.gm_bridge_locale)),
            gm_bridge_version=int(data.get("gm_bridge_version", defaults.gm_bridge_version)),
            gm_bridge_user=str(data.get("gm_bridge_user", defaults.gm_bridge_user)),
            gm_bridge_password=str(data.get("gm_bridge_password", defaults.gm_bridge_password)),
            gm_bridge_char=str(data.get("gm_bridge_char", defaults.gm_bridge_char)),
        )

    def save(self, path: Path) -> None:
        """Persist config to JSON file."""
        path.write_text(json.dumps(self.__dict__, indent=2), encoding="utf-8")


class VsroDatabase:
    """Handles all read/write operations against vSRO SQL Server databases."""

    def __init__(self, config: DbConfig) -> None:
        self.config = config
        self._item_names: dict[str, str] | None = None

    def _conn_str(self, database: str) -> str:
        return (
            f"Provider=SQLOLEDB;Data Source={self.config.sql_server};"
            f"Initial Catalog={database};User ID={self.config.sql_user};"
            f"Password={self.config.sql_password};"
        )

    def _open(self, database: str):
        conn = win32com.client.Dispatch("ADODB.Connection")
        conn.CommandTimeout = 30
        conn.ConnectionTimeout = 10
        conn.Open(self._conn_str(database))
        return conn

    def _bind_params(self, cmd, params: list[tuple[Any, int, int | None]]) -> None:
        for idx, (value, ad_type, size) in enumerate(params):
            if ad_type in (AD_VARCHAR, AD_VARWCHAR):
                text = "" if value is None else str(value)
                param_size = max(len(text), size or 1, 1)
                p = cmd.CreateParameter(f"p{idx}", ad_type, AD_PARAM_INPUT, param_size, text)
            elif ad_type == AD_BIGINT:
                # Pass bigint via string representation if >32-bit to avoid COM Variant overflow
                val = 0 if value is None else int(value)
                p = cmd.CreateParameter(f"p{idx}", ad_type, AD_PARAM_INPUT, 8, str(val))
            elif ad_type == AD_DOUBLE:
                val = 0.0 if value is None else float(value)
                p = cmd.CreateParameter(f"p{idx}", ad_type, AD_PARAM_INPUT, 8, val)
            else:
                val = 0 if value is None else int(value)
                p = cmd.CreateParameter(f"p{idx}", ad_type, AD_PARAM_INPUT, 4, val)
            cmd.Parameters.Append(p)

    def query(
        self,
        database: str,
        sql: str,
        params: list[tuple[Any, int, int | None]] | None = None,
    ) -> list[dict[str, Any]]:
        """Execute a SELECT or result-returning query and return a list of dicts."""
        conn = self._open(database)
        try:
            cmd = win32com.client.Dispatch("ADODB.Command")
            cmd.ActiveConnection = conn
            cmd.CommandText = sql
            if params:
                self._bind_params(cmd, params)
            rs = cmd.Execute()[0]
            rows: list[dict[str, Any]] = []
            while rs is not None and rs.State == 0:
                # Advance past non-rowset statements (e.g. SET NOCOUNT / INSERT / UPDATE)
                try:
                    nxt = rs.NextRecordset()
                    rs = nxt[0] if isinstance(nxt, tuple) else nxt
                except Exception:
                    rs = None
            while rs is not None and rs.State == 1:
                field_names = [rs.Fields.Item(i).Name for i in range(rs.Fields.Count)]
                if not rs.EOF:
                    raw = rs.GetRows()
                    if raw and len(raw) > 0:
                        num_rows = len(raw[0])
                        for r in range(num_rows):
                            rows.append(
                                {
                                    name: _to_python(raw[c][r])
                                    for c, name in enumerate(field_names)
                                }
                            )
                if rows:
                    break
                try:
                    nxt = rs.NextRecordset()
                    rs = nxt[0] if isinstance(nxt, tuple) else nxt
                except Exception:
                    break
            return rows
        finally:
            conn.Close()

    def execute(
        self,
        database: str,
        sql: str,
        params: list[tuple[Any, int, int | None]] | None = None,
    ) -> None:
        """Execute a non-query statement (INSERT/UPDATE/DELETE) inside an implicit/explicit batch."""
        conn = self._open(database)
        try:
            cmd = win32com.client.Dispatch("ADODB.Command")
            cmd.ActiveConnection = conn
            cmd.CommandText = sql
            if params:
                self._bind_params(cmd, params)
            cmd.Execute()
        finally:
            conn.Close()

    def test_connection(self) -> str:
        """Verify SQL Server connectivity and return SQL Server version string."""
        rows = self.query(self.config.db_account, "SELECT @@VERSION AS v")
        return str(rows[0]["v"]).splitlines()[0] if rows else "Connected"

    # ------------------------------------------------------------------
    # Accounts (TB_User, SK_Silk, _BlockedUser, _AccountJID)
    # ------------------------------------------------------------------
    def list_accounts(self, search: str = "") -> list[dict[str, Any]]:
        """Fetch accounts joined with Silk, Storage Gold, Character count, and Block state."""
        acc = self.config.db_account
        shd = self.config.db_shard
        term = search.strip()
        like = f"%{_escape_like(term)}%"
        sql = f"""
        SELECT
            u.JID,
            u.StrUserID,
            u.password,
            u.sec_primary,
            u.sec_content,
            ISNULL(u.GMrank, 0) AS GMrank,
            ISNULL(u.Status, 0) AS Status,
            ISNULL(u.Name, N'') AS Name,
            ISNULL(u.Email, '') AS Email,
            ISNULL(s.silk_own, 0) AS silk_own,
            ISNULL(s.silk_gift, 0) AS silk_gift,
            ISNULL(s.silk_point, 0) AS silk_point,
            ISNULL(aj.Gold, 0) AS StorageGold,
            (SELECT COUNT(*) FROM [{shd}].dbo._User su
             JOIN [{shd}].dbo._Char c ON su.CharID = c.CharID
             WHERE su.UserJID = u.JID AND c.Deleted = 0) AS CharCount,
            CASE WHEN EXISTS (
                SELECT 1 FROM [{acc}].dbo._BlockedUser b
                WHERE b.UserJID = u.JID AND b.Type = 1 AND GETDATE() BETWEEN b.timeBegin AND b.timeEnd
            ) THEN 1 ELSE 0 END AS IsBlocked
        FROM [{acc}].dbo.TB_User u
        LEFT JOIN [{acc}].dbo.SK_Silk s ON u.JID = s.JID
        LEFT JOIN [{shd}].dbo._AccountJID aj ON u.JID = aj.JID
        WHERE (? = '' OR u.StrUserID LIKE ? ESCAPE '\\' OR CAST(u.JID AS varchar(20)) = ?)
        ORDER BY u.JID ASC
        """
        return self.query(
            acc,
            sql,
            [
                (term, AD_VARCHAR, 64),
                (like, AD_VARCHAR, 64),
                (term, AD_VARCHAR, 20),
            ],
        )

    def create_account(
        self,
        login: str,
        password_input: str,
        sec_primary: int = 3,
        sec_content: int = 3,
        name: str = "",
        email: str = "",
        silk_own: int = 0,
        silk_gift: int = 0,
        silk_point: int = 0,
        raw_md5: bool = False,
    ) -> int:
        """Create a new vSRO account in TB_User, SK_Silk, and _AccountJID."""
        login = login.strip()
        if not login or len(login) > 25:
            raise ValueError("Login ID must be 1 to 25 characters.")
        if not password_input:
            raise ValueError("Password cannot be empty.")

        if raw_md5:
            if not is_valid_md5(password_input):
                raise ValueError("Raw MD5 password must be 32 hexadecimal characters.")
            pwd_hash = password_input.strip().lower()
        else:
            pwd_hash = md5_hex(password_input)

        acc = self.config.db_account
        shd = self.config.db_shard

        existing = self.query(
            acc,
            f"SELECT JID FROM [{acc}].dbo.TB_User WHERE StrUserID = ?",
            [(login, AD_VARCHAR, 25)],
        )
        if existing:
            raise ValueError(f"Login '{login}' already exists (JID {existing[0]['JID']}).")

        sql = f"""
        SET NOCOUNT ON;
        BEGIN TRANSACTION;
        INSERT INTO [{acc}].dbo.TB_User
            (StrUserID, password, Name, Email, sec_primary, sec_content, AccPlayTime, LatestUpdateTime_ToPlayTime, regtime, reg_ip, freetime)
        VALUES
            (?, ?, ?, ?, ?, ?, 0, 0, GETDATE(), '127.0.0.1', 0);
        DECLARE @NewJID int = SCOPE_IDENTITY();
        INSERT INTO [{acc}].dbo.SK_Silk (JID, silk_own, silk_gift, silk_point)
        VALUES (@NewJID, ?, ?, ?);
        IF NOT EXISTS (SELECT 1 FROM [{shd}].dbo._AccountJID WHERE JID = @NewJID)
            INSERT INTO [{shd}].dbo._AccountJID (AccountID, JID, Gold) VALUES (?, @NewJID, 0);
        COMMIT TRANSACTION;
        SELECT @NewJID AS NewJID;
        """
        rows = self.query(
            acc,
            sql,
            [
                (login, AD_VARCHAR, 25),
                (pwd_hash, AD_VARCHAR, 50),
                (name.strip()[:50], AD_VARWCHAR, 50),
                (email.strip()[:50], AD_VARCHAR, 50),
                (sec_primary, AD_TINYINT, None),
                (sec_content, AD_TINYINT, None),
                (silk_own, AD_INTEGER, None),
                (silk_gift, AD_INTEGER, None),
                (silk_point, AD_INTEGER, None),
                (login, AD_VARCHAR, 25),
            ],
        )
        return int(rows[0]["NewJID"])

    def update_account(
        self,
        jid: int,
        new_login: str,
        new_password_input: str = "",
        sec_primary: int = 3,
        sec_content: int = 3,
        gm_rank: int = 0,
        name: str = "",
        email: str = "",
        silk_own: int = 0,
        silk_gift: int = 0,
        silk_point: int = 0,
        raw_md5: bool = False,
    ) -> None:
        """Update account login, password (if provided), security level, and Silk."""
        new_login = new_login.strip()
        if not new_login or len(new_login) > 25:
            raise ValueError("Login ID must be 1 to 25 characters.")

        acc = self.config.db_account
        shd = self.config.db_shard

        conflict = self.query(
            acc,
            f"SELECT JID FROM [{acc}].dbo.TB_User WHERE StrUserID = ? AND JID <> ?",
            [(new_login, AD_VARCHAR, 25), (jid, AD_INTEGER, None)],
        )
        if conflict:
            raise ValueError(f"Login '{new_login}' is already used by JID {conflict[0]['JID']}.")

        pwd_hash = None
        if new_password_input:
            if raw_md5:
                if not is_valid_md5(new_password_input):
                    raise ValueError("Raw MD5 password must be 32 hexadecimal characters.")
                pwd_hash = new_password_input.strip().lower()
            else:
                pwd_hash = md5_hex(new_password_input)

        conn = self._open(acc)
        try:
            conn.BeginTrans()
            try:
                cmd = win32com.client.Dispatch("ADODB.Command")
                cmd.ActiveConnection = conn
                if pwd_hash is not None:
                    cmd.CommandText = f"""
                    UPDATE [{acc}].dbo.TB_User
                    SET StrUserID = ?, password = ?, sec_primary = ?, sec_content = ?, GMrank = ?, Name = ?, Email = ?
                    WHERE JID = ?;
                    IF EXISTS (SELECT 1 FROM [{acc}].dbo.TB_Net2e WHERE JID = ?)
                        UPDATE [{acc}].dbo.TB_Net2e SET StrUserID = ?, Password = ?, sec_primary = ?, sec_content = ? WHERE JID = ?;
                    """
                    self._bind_params(
                        cmd,
                        [
                            (new_login, AD_VARCHAR, 25),
                            (pwd_hash, AD_VARCHAR, 50),
                            (sec_primary, AD_TINYINT, None),
                            (sec_content, AD_TINYINT, None),
                            (gm_rank, AD_TINYINT, None),
                            (name.strip()[:50], AD_VARWCHAR, 50),
                            (email.strip()[:50], AD_VARCHAR, 50),
                            (jid, AD_INTEGER, None),
                            (jid, AD_INTEGER, None),
                            (new_login, AD_VARCHAR, 25),
                            (pwd_hash, AD_VARCHAR, 50),
                            (sec_primary, AD_TINYINT, None),
                            (sec_content, AD_TINYINT, None),
                            (jid, AD_INTEGER, None),
                        ],
                    )
                else:
                    cmd.CommandText = f"""
                    UPDATE [{acc}].dbo.TB_User
                    SET StrUserID = ?, sec_primary = ?, sec_content = ?, GMrank = ?, Name = ?, Email = ?
                    WHERE JID = ?;
                    IF EXISTS (SELECT 1 FROM [{acc}].dbo.TB_Net2e WHERE JID = ?)
                        UPDATE [{acc}].dbo.TB_Net2e SET StrUserID = ?, sec_primary = ?, sec_content = ? WHERE JID = ?;
                    """
                    self._bind_params(
                        cmd,
                        [
                            (new_login, AD_VARCHAR, 25),
                            (sec_primary, AD_TINYINT, None),
                            (sec_content, AD_TINYINT, None),
                            (gm_rank, AD_TINYINT, None),
                            (name.strip()[:50], AD_VARWCHAR, 50),
                            (email.strip()[:50], AD_VARCHAR, 50),
                            (jid, AD_INTEGER, None),
                            (jid, AD_INTEGER, None),
                            (new_login, AD_VARCHAR, 25),
                            (sec_primary, AD_TINYINT, None),
                            (sec_content, AD_TINYINT, None),
                            (jid, AD_INTEGER, None),
                        ],
                    )
                cmd.Execute()

                cmd2 = win32com.client.Dispatch("ADODB.Command")
                cmd2.ActiveConnection = conn
                cmd2.CommandText = f"""
                IF EXISTS (SELECT 1 FROM [{acc}].dbo.SK_Silk WHERE JID = ?)
                    UPDATE [{acc}].dbo.SK_Silk SET silk_own = ?, silk_gift = ?, silk_point = ? WHERE JID = ?;
                ELSE
                    INSERT INTO [{acc}].dbo.SK_Silk (JID, silk_own, silk_gift, silk_point) VALUES (?, ?, ?, ?);

                IF EXISTS (SELECT 1 FROM [{shd}].dbo._AccountJID WHERE JID = ?)
                    UPDATE [{shd}].dbo._AccountJID SET AccountID = ? WHERE JID = ?;
                """
                self._bind_params(
                    cmd2,
                    [
                        (jid, AD_INTEGER, None),
                        (silk_own, AD_INTEGER, None),
                        (silk_gift, AD_INTEGER, None),
                        (silk_point, AD_INTEGER, None),
                        (jid, AD_INTEGER, None),
                        (jid, AD_INTEGER, None),
                        (silk_own, AD_INTEGER, None),
                        (silk_gift, AD_INTEGER, None),
                        (silk_point, AD_INTEGER, None),
                        (jid, AD_INTEGER, None),
                        (new_login, AD_VARCHAR, 25),
                        (jid, AD_INTEGER, None),
                    ],
                )
                cmd2.Execute()
                conn.CommitTrans()
            except Exception:
                conn.RollbackTrans()
                raise
        finally:
            conn.Close()

    def set_account_block(self, jid: int, login: str, blocked: bool, days: int = 3650) -> None:
        """Block or unblock a user account in _BlockedUser."""
        acc = self.config.db_account
        if blocked:
            sql = f"""
            DELETE FROM [{acc}].dbo._BlockedUser WHERE UserJID = ? AND Type = 1;
            INSERT INTO [{acc}].dbo._BlockedUser (UserJID, UserID, Type, SerialNo, timeBegin, timeEnd)
            VALUES (?, ?, 1, 0, GETDATE(), DATEADD(day, ?, GETDATE()));
            """
            self.execute(
                acc,
                sql,
                [
                    (jid, AD_INTEGER, None),
                    (jid, AD_INTEGER, None),
                    (login, AD_VARCHAR, 25),
                    (days, AD_INTEGER, None),
                ],
            )
        else:
            self.execute(
                acc,
                f"DELETE FROM [{acc}].dbo._BlockedUser WHERE UserJID = ? AND Type = 1",
                [(jid, AD_INTEGER, None)],
            )

    # ------------------------------------------------------------------
    # Characters & Gold
    # ------------------------------------------------------------------
    def list_characters(self, search: str = "") -> list[dict[str, Any]]:
        """Fetch characters with account login, character gold, storage gold, and stats."""
        acc = self.config.db_account
        shd = self.config.db_shard
        term = search.strip()
        like = f"%{_escape_like(term)}%"
        sql = f"""
        SELECT
            c.CharID,
            c.CharName16,
            ISNULL(c.NickName16, '') AS NickName16,
            c.CurLevel,
            c.MaxLevel,
            c.RemainGold,
            c.RemainSkillPoint,
            c.RemainStatPoint,
            c.Strength,
            c.Intellect,
            c.HwanLevel,
            c.InventorySize,
            c.Deleted,
            ISNULL(u.UserJID, 0) AS UserJID,
            ISNULL(tb.StrUserID, ISNULL(aj.AccountID, '')) AS AccountID,
            ISNULL(aj.Gold, 0) AS StorageGold,
            ISNULL(ci.ChestSize, 0) AS ChestSize
        FROM [{shd}].dbo._Char c
        LEFT JOIN [{shd}].dbo._User u ON c.CharID = u.CharID
        LEFT JOIN [{acc}].dbo.TB_User tb ON u.UserJID = tb.JID
        LEFT JOIN [{shd}].dbo._AccountJID aj ON u.UserJID = aj.JID
        LEFT JOIN [{shd}].dbo._ChestInfo ci ON u.UserJID = ci.JID
        WHERE c.CharID > 0
          AND (? = '' OR c.CharName16 LIKE ? ESCAPE '\\' OR tb.StrUserID LIKE ? ESCAPE '\\' OR CAST(c.CharID AS varchar(20)) = ?)
        ORDER BY c.CharID ASC
        """
        return self.query(
            shd,
            sql,
            [
                (term, AD_VARCHAR, 64),
                (like, AD_VARCHAR, 64),
                (like, AD_VARCHAR, 64),
                (term, AD_VARCHAR, 20),
            ],
        )

    def rename_character(self, char_id: int, new_name: str) -> str:
        """Rename a character safely across _Char, _CharNameList, friends, guild, memos, COS, and market."""
        clean_name = new_name.strip()
        if len(clean_name) < 2 or len(clean_name) > 16:
            raise ValueError("Character name must be 2 to 16 characters.")
        if not re.fullmatch(r"[A-Za-z0-9_\[\]@.\-]+", clean_name):
            raise ValueError("Character name may only use letters, numbers, and _ - . [ ] @ (no spaces).")

        shd = self.config.db_shard
        cur_rows = self.query(
            shd,
            f"SELECT CharName16 FROM [{shd}].dbo._Char WHERE CharID = ?",
            [(char_id, AD_INTEGER, None)],
        )
        if not cur_rows:
            raise ValueError(f"Character ID {char_id} was not found.")
        old_name = str(cur_rows[0]["CharName16"])
        if old_name == clean_name:
            return clean_name

        conflict = self.query(
            shd,
            f"SELECT CharID FROM [{shd}].dbo._Char WHERE CharName16 = ? AND CharID <> ?",
            [(clean_name, AD_VARCHAR, 64), (char_id, AD_INTEGER, None)],
        )
        if conflict:
            raise ValueError(
                f"Character name '{clean_name}' is already in use (CharID {conflict[0]['CharID']})."
            )

        name_list_conflict = self.query(
            shd,
            f"SELECT CharID FROM [{shd}].dbo._CharNameList WHERE CharName16 = ? AND CharID > 0 AND CharID <> ?",
            [(clean_name, AD_VARCHAR, 17), (char_id, AD_INTEGER, None)],
        )
        if name_list_conflict:
            raise ValueError(
                f"Character name '{clean_name}' is reserved in _CharNameList (CharID {name_list_conflict[0]['CharID']})."
            )

        # Allow reusing previously retired names (CharID=0) during admin renames
        self.execute(
            shd,
            f"DELETE FROM [{shd}].dbo._CharNameList WHERE CharName16 = ? AND CharID = 0",
            [(clean_name, AD_VARCHAR, 17)],
        )

        rows = self.query(
            shd,
            f"""
            SET NOCOUNT ON;
            DECLARE @ret int = -10000;
            EXEC @ret = [{shd}].dbo._RenameCharNameByID ?, ?;
            SELECT @ret AS RetCode;
            """,
            [(char_id, AD_INTEGER, None), (clean_name, AD_VARCHAR, 64)],
        )
        code = int(rows[0]["RetCode"]) if rows else -10000
        if code != 1:
            reasons = {
                -1: "Character ID not found.",
                -3: "Character name already exists in _CharNameList.",
                -4: "Failed to update _Char.",
                -5: "Failed updating trade cart item creator names.",
                -6: "Failed updating pet item creator names.",
                -7: "Rename log conflict for this character name.",
            }
            raise RuntimeError(f"Character rename failed (code {code}): {reasons.get(code, 'Unknown SQL error')}")

        # Sync extra tables not covered by the default vSRO stored proc
        self.execute(
            shd,
            f"""
            IF OBJECT_ID('[{shd}].dbo._OpenMarket', 'U') IS NOT NULL
                UPDATE [{shd}].dbo._OpenMarket SET CharName16 = ? WHERE CharName16 = ?;
            IF OBJECT_ID('[{shd}].dbo._GPHistory', 'U') IS NOT NULL
                UPDATE [{shd}].dbo._GPHistory SET CharName = ? WHERE CharName = ?;
            """,
            [
                (clean_name, AD_VARCHAR, 64),
                (old_name, AD_VARCHAR, 64),
                (clean_name, AD_VARCHAR, 64),
                (old_name, AD_VARCHAR, 64),
            ],
        )
        return clean_name

    def update_character_and_gold(
        self,
        char_id: int,
        user_jid: int,
        account_id: str,
        remain_gold: int,
        storage_gold: int,
        level: int,
        skill_points: int,
        stat_points: int,
        strength: int,
        intellect: int,
        hwan_level: int,
        new_char_name: str | None = None,
    ) -> str:
        """Apply character rename, gold, and stat updates directly to _Char and _AccountJID."""
        if remain_gold < 0 or storage_gold < 0:
            raise ValueError("Gold cannot be negative.")

        final_name = ""
        if new_char_name is not None:
            final_name = self.rename_character(char_id, new_char_name)

        shd = self.config.db_shard
        sql = f"""
        UPDATE [{shd}].dbo._Char
        SET RemainGold = ?,
            CurLevel = ?,
            MaxLevel = CASE WHEN MaxLevel < ? THEN ? ELSE MaxLevel END,
            RemainSkillPoint = ?,
            RemainStatPoint = ?,
            Strength = ?,
            Intellect = ?,
            HwanLevel = ?
        WHERE CharID = ?;
        """
        self.execute(
            shd,
            sql,
            [
                (remain_gold, AD_BIGINT, None),
                (level, AD_TINYINT, None),
                (level, AD_TINYINT, None),
                (level, AD_TINYINT, None),
                (skill_points, AD_INTEGER, None),
                (stat_points, AD_INTEGER, None),
                (strength, AD_INTEGER, None),
                (intellect, AD_INTEGER, None),
                (hwan_level, AD_TINYINT, None),
                (char_id, AD_INTEGER, None),
            ],
        )

        if user_jid > 0:
            self.update_storage_gold(user_jid, account_id, storage_gold)
        return final_name

    def update_storage_gold(self, user_jid: int, account_id: str, gold: int) -> None:
        """Update account storage gold in _AccountJID."""
        if gold < 0:
            raise ValueError("Storage gold cannot be negative.")
        shd = self.config.db_shard
        sql = f"""
        IF EXISTS (SELECT 1 FROM [{shd}].dbo._AccountJID WHERE JID = ?)
            UPDATE [{shd}].dbo._AccountJID SET Gold = ? WHERE JID = ?;
        ELSE IF ? <> ''
            INSERT INTO [{shd}].dbo._AccountJID (AccountID, JID, Gold) VALUES (?, ?, ?);
        """
        self.execute(
            shd,
            sql,
            [
                (user_jid, AD_INTEGER, None),
                (gold, AD_BIGINT, None),
                (user_jid, AD_INTEGER, None),
                (account_id, AD_VARCHAR, 25),
                (account_id, AD_VARCHAR, 25),
                (user_jid, AD_INTEGER, None),
                (gold, AD_BIGINT, None),
            ],
        )

    # ------------------------------------------------------------------
    # Item Catalog & Inventory / Chest / Avatar Items
    # ------------------------------------------------------------------
    def get_item_names(self) -> dict[str, str]:
        """Lazy-load English item name dictionary from TextData files."""
        if self._item_names is None:
            self._item_names = load_textdata_names(self.config.textdata_dir)
        return self._item_names

    def load_magic_options(self) -> list[dict[str, Any]]:
        """Fetch all magic/blue option definitions from _RefMagicOpt."""
        shd = self.config.db_shard
        sql = f"""
        SELECT ID, Service, MOptName128, AttrType, MLevel, Param2, Param3, Param4
        FROM [{shd}].dbo._RefMagicOpt
        ORDER BY MOptName128 ASC, MLevel ASC, ID ASC
        """
        return self.query(shd, sql)

    def load_item_catalog(self) -> list[dict[str, Any]]:
        """Fetch all item templates (_RefObjCommon TypeID1=3) joined with _RefObjItem."""
        shd = self.config.db_shard
        sql = f"""
        SELECT
            rc.ID,
            rc.Service,
            rc.CodeName128,
            rc.ObjName128,
            rc.NameStrID128,
            ISNULL(rc.Rarity, 0) AS Rarity,
            rc.TypeID1,
            rc.TypeID2,
            rc.TypeID3,
            rc.TypeID4,
            rc.ReqLevel1,
            ISNULL(ri.MaxStack, 1) AS MaxStack,
            ISNULL(ri.Dur_L, 0) AS Dur_L,
            ISNULL(ri.ItemClass, 0) AS ItemClass
        FROM [{shd}].dbo._RefObjCommon rc
        LEFT JOIN [{shd}].dbo._RefObjItem ri ON rc.Link = ri.ID
        WHERE rc.TypeID1 = 3
        ORDER BY rc.ID ASC
        """
        rows = self.query(shd, sql)
        names = self.get_item_names()
        for r in rows:
            str_id = (r.get("NameStrID128") or "").strip()
            r["DisplayName"] = names.get(str_id) or r.get("ObjName128") or r["CodeName128"]
        return rows

    def get_storage_items(
        self, storage_type: int, char_id: int, user_jid: int
    ) -> list[dict[str, Any]]:
        """Fetch items in Character Inventory (0), Account Chest (1), or Avatar Inventory (3)."""
        shd = self.config.db_shard
        if storage_type == 0:
            table_sql = f"FROM [{shd}].dbo._Inventory st WHERE st.CharID = ? AND st.ItemID > 0"
            owner_param = (char_id, AD_INTEGER, None)
        elif storage_type == 1:
            table_sql = f"FROM [{shd}].dbo._Chest st WHERE st.UserJID = ? AND st.ItemID > 0"
            owner_param = (user_jid, AD_INTEGER, None)
        elif storage_type == 3:
            table_sql = f"FROM [{shd}].dbo._InventoryForAvatar st WHERE st.CharID = ? AND st.ItemID > 0"
            owner_param = (char_id, AD_INTEGER, None)
        else:
            raise ValueError(f"Unsupported storage_type: {storage_type}")

        sql = f"""
        SELECT
            st.Slot,
            i.ID64,
            i.RefItemID,
            rc.CodeName128,
            rc.NameStrID128,
            ISNULL(rc.Rarity, 0) AS Rarity,
            rc.ReqLevel1,
            rc.TypeID2,
            rc.TypeID3,
            rc.TypeID4,
            ISNULL(ri.MaxStack, 1) AS MaxStack,
            ISNULL(ri.Dur_L, 0) AS Dur_L,
            ISNULL(ri.ItemClass, 0) AS ItemClass,
            i.OptLevel,
            i.Variance,
            i.Data,
            ISNULL(i.CreaterName, '') AS CreaterName,
            i.MagParamNum,
            ISNULL(i.MagParam1, 0) AS MagParam1,
            ISNULL(i.MagParam2, 0) AS MagParam2,
            ISNULL(i.MagParam3, 0) AS MagParam3,
            ISNULL(i.MagParam4, 0) AS MagParam4,
            ISNULL(i.MagParam5, 0) AS MagParam5,
            ISNULL(i.MagParam6, 0) AS MagParam6,
            ISNULL(i.MagParam7, 0) AS MagParam7,
            ISNULL(i.MagParam8, 0) AS MagParam8,
            ISNULL(i.MagParam9, 0) AS MagParam9,
            ISNULL(i.MagParam10, 0) AS MagParam10,
            ISNULL(i.MagParam11, 0) AS MagParam11,
            ISNULL(i.MagParam12, 0) AS MagParam12,
            i.Serial64
        FROM (SELECT Slot, ItemID {table_sql}) st
        JOIN [{shd}].dbo._Items i ON st.ItemID = i.ID64
        LEFT JOIN [{shd}].dbo._RefObjCommon rc ON i.RefItemID = rc.ID
        LEFT JOIN [{shd}].dbo._RefObjItem ri ON rc.Link = ri.ID
        ORDER BY st.Slot ASC
        """
        rows = self.query(shd, sql, [owner_param])
        names = self.get_item_names()
        for r in rows:
            str_id = (r.get("NameStrID128") or "").strip()
            r["DisplayName"] = names.get(str_id) or r.get("CodeName128") or f"Ref#{r['RefItemID']}"
        return rows

    def add_item(
        self,
        storage_type: int,
        char_id: int,
        user_jid: int,
        ref_item_id: int,
        opt_level: int = 0,
        data_val: int = 1,
        variance: int = 0,
        creater_name: str = "",
        mag_params: list[int] | None = None,
    ) -> dict[str, int]:
        """Allocate and insert an item into Inventory (0), Chest (1), or Avatar Inventory (3)."""
        shd = self.config.db_shard
        mag_list = list(mag_params or [])[:12]
        mag_num = len([m for m in mag_list if m != 0]) if mag_list else 0
        padded_mags = (mag_list + [0] * 12)[:12]

        ref_rows = self.query(
            shd,
            f"""
            SELECT rc.ID, rc.TypeID1, rc.TypeID2, rc.TypeID3, rc.TypeID4,
                   ISNULL(ri.MaxStack, 1) AS MaxStack,
                   CAST(ISNULL(ri.Dur_L, 0) AS int) AS Dur_L
            FROM [{shd}].dbo._RefObjCommon rc
            LEFT JOIN [{shd}].dbo._RefObjItem ri ON rc.Link = ri.ID
            WHERE rc.ID = ?
            """,
            [(ref_item_id, AD_INTEGER, None)],
        )
        if not ref_rows:
            raise ValueError(f"Item RefID {ref_item_id} not found in _RefObjCommon.")
        ref = ref_rows[0]
        if ref["TypeID1"] != 3:
            raise ValueError(f"RefID {ref_item_id} is not an item (TypeID1={ref['TypeID1']}).")

        is_equip = ref["TypeID2"] == 1
        is_pet = ref["TypeID2"] == 2 and ref["TypeID3"] == 1 and ref["TypeID4"] in (1, 2)

        if is_equip:
            final_data = data_val if data_val > 0 else max(int(ref["Dur_L"]), 1)
            final_opt = max(0, min(255, int(opt_level)))
        else:
            final_opt = 0
            mag_num = 0
            padded_mags = [0] * 12
            if is_pet:
                final_data = 0
            else:
                max_stack = max(1, int(ref["MaxStack"]))
                final_data = max_stack if (data_val <= 0 or data_val > max_stack) else int(data_val)

        conn = self._open(shd)
        try:
            conn.BeginTrans()
            try:
                # Find free slot
                slot_cmd = win32com.client.Dispatch("ADODB.Command")
                slot_cmd.ActiveConnection = conn
                if storage_type == 0:
                    slot_cmd.CommandText = f"""
                    SELECT TOP 1 inv.Slot
                    FROM [{shd}].dbo._Inventory inv
                    JOIN [{shd}].dbo._Char c ON inv.CharID = c.CharID
                    WHERE inv.CharID = ? AND inv.Slot >= 13 AND inv.Slot < c.InventorySize AND inv.ItemID = 0
                    ORDER BY inv.Slot ASC
                    """
                    self._bind_params(slot_cmd, [(char_id, AD_INTEGER, None)])
                elif storage_type == 1:
                    slot_cmd.CommandText = f"""
                    SELECT TOP 1 Slot
                    FROM [{shd}].dbo._Chest
                    WHERE UserJID = ? AND (ItemID = 0 OR ItemID IS NULL)
                    ORDER BY Slot ASC
                    """
                    self._bind_params(slot_cmd, [(user_jid, AD_INTEGER, None)])
                elif storage_type == 3:
                    slot_cmd.CommandText = f"""
                    SELECT TOP 1 Slot
                    FROM [{shd}].dbo._InventoryForAvatar
                    WHERE CharID = ? AND ItemID = 0 AND Slot < 4
                    ORDER BY Slot ASC
                    """
                    self._bind_params(slot_cmd, [(char_id, AD_INTEGER, None)])
                else:
                    raise ValueError(f"Invalid storage_type {storage_type}")

                rs_slot = slot_cmd.Execute()[0]
                if rs_slot.EOF:
                    raise ValueError("Target storage has no empty slots available.")
                empty_slot = int(rs_slot.Fields.Item(0).Value)

                # Allocate item via _STRG_ALLOC_ITEM_NoTX
                alloc_cmd = win32com.client.Dispatch("ADODB.Command")
                alloc_cmd.ActiveConnection = conn
                alloc_cmd.CommandText = f"""
                SET NOCOUNT ON;
                DECLARE @NewItemID bigint = 0;
                DECLARE @Serial64 bigint = 0;
                EXEC @NewItemID = [{shd}].dbo._STRG_ALLOC_ITEM_NoTX @Serial64 OUTPUT;
                SELECT @NewItemID AS NewItemID, @Serial64 AS Serial64;
                """
                rs_alloc = alloc_cmd.Execute()[0]
                new_item_id = _to_python(rs_alloc.Fields("NewItemID").Value)
                serial64 = _to_python(rs_alloc.Fields("Serial64").Value)
                if not new_item_id or new_item_id <= 0:
                    raise RuntimeError("Failed to allocate item ID via _STRG_ALLOC_ITEM_NoTX.")

                creater_val = creater_name.strip()[:64]
                upd_cmd = win32com.client.Dispatch("ADODB.Command")
                upd_cmd.ActiveConnection = conn
                upd_cmd.CommandText = f"""
                UPDATE [{shd}].dbo._Items
                SET RefItemID = ?,
                    OptLevel = ?,
                    Variance = ?,
                    Data = ?,
                    CreaterName = NULLIF(?, ''),
                    MagParamNum = ?,
                    MagParam1 = ?, MagParam2 = ?, MagParam3 = ?, MagParam4 = ?,
                    MagParam5 = ?, MagParam6 = ?, MagParam7 = ?, MagParam8 = ?,
                    MagParam9 = ?, MagParam10 = ?, MagParam11 = ?, MagParam12 = ?
                WHERE ID64 = ?;
                """
                upd_params: list[tuple[Any, int, int | None]] = [
                    (ref_item_id, AD_INTEGER, None),
                    (final_opt, AD_TINYINT, None),
                    (variance, AD_BIGINT, None),
                    (final_data, AD_INTEGER, None),
                    (creater_val, AD_VARCHAR, 64),
                    (mag_num, AD_TINYINT, None),
                ]
                for m in padded_mags:
                    upd_params.append((m, AD_BIGINT, None))
                upd_params.append((new_item_id, AD_BIGINT, None))
                self._bind_params(upd_cmd, upd_params)
                upd_cmd.Execute()

                st_cmd = win32com.client.Dispatch("ADODB.Command")
                st_cmd.ActiveConnection = conn
                if storage_type == 0:
                    st_cmd.CommandText = f"UPDATE [{shd}].dbo._Inventory SET ItemID = ? WHERE CharID = ? AND Slot = ?"
                    self._bind_params(
                        st_cmd,
                        [
                            (new_item_id, AD_BIGINT, None),
                            (char_id, AD_INTEGER, None),
                            (empty_slot, AD_TINYINT, None),
                        ],
                    )
                elif storage_type == 1:
                    st_cmd.CommandText = f"UPDATE [{shd}].dbo._Chest SET ItemID = ? WHERE UserJID = ? AND Slot = ?"
                    self._bind_params(
                        st_cmd,
                        [
                            (new_item_id, AD_BIGINT, None),
                            (user_jid, AD_INTEGER, None),
                            (empty_slot, AD_TINYINT, None),
                        ],
                    )
                else:
                    st_cmd.CommandText = f"UPDATE [{shd}].dbo._InventoryForAvatar SET ItemID = ? WHERE CharID = ? AND Slot = ?"
                    self._bind_params(
                        st_cmd,
                        [
                            (new_item_id, AD_BIGINT, None),
                            (char_id, AD_INTEGER, None),
                            (empty_slot, AD_TINYINT, None),
                        ],
                    )
                st_cmd.Execute()
                conn.CommitTrans()
                return {"slot": empty_slot, "item_id": new_item_id, "serial64": serial64}
            except Exception:
                conn.RollbackTrans()
                raise
        finally:
            conn.Close()

    def edit_item(
        self,
        storage_type: int,
        char_id: int,
        user_jid: int,
        slot: int,
        item_id64: int,
        ref_item_id: int,
        opt_level: int,
        variance: int,
        data_val: int,
        creater_name: str,
        mag_params: list[int],
    ) -> None:
        """Edit an existing item in _Items after verifying it is still in the expected slot."""
        shd = self.config.db_shard
        if storage_type == 0:
            check_sql = f"SELECT ItemID FROM [{shd}].dbo._Inventory WHERE CharID = ? AND Slot = ?"
            owner_id = char_id
        elif storage_type == 1:
            check_sql = f"SELECT ItemID FROM [{shd}].dbo._Chest WHERE UserJID = ? AND Slot = ?"
            owner_id = user_jid
        elif storage_type == 3:
            check_sql = f"SELECT ItemID FROM [{shd}].dbo._InventoryForAvatar WHERE CharID = ? AND Slot = ?"
            owner_id = char_id
        else:
            raise ValueError(f"Invalid storage_type {storage_type}")

        rows = self.query(
            shd,
            check_sql,
            [(owner_id, AD_INTEGER, None), (slot, AD_TINYINT, None)],
        )
        if not rows or int(rows[0]["ItemID"] or 0) != int(item_id64):
            raise ValueError("Item in that slot changed or no longer exists. Refresh and try again.")

        ref_rows = self.query(
            shd,
            f"SELECT TypeID1, TypeID2 FROM [{shd}].dbo._RefObjCommon WHERE ID = ?",
            [(ref_item_id, AD_INTEGER, None)],
        )
        if not ref_rows or ref_rows[0]["TypeID1"] != 3:
            raise ValueError(f"Invalid item RefID {ref_item_id}.")

        padded_mags = (list(mag_params) + [0] * 12)[:12]
        mag_num = len([m for m in padded_mags if m != 0])
        if ref_rows[0]["TypeID2"] != 1:
            opt_level = 0
            mag_num = 0
            padded_mags = [0] * 12
        else:
            opt_level = max(0, min(255, int(opt_level)))

        sql = f"""
        UPDATE [{shd}].dbo._Items
        SET RefItemID = ?,
            OptLevel = ?,
            Variance = ?,
            Data = ?,
            CreaterName = NULLIF(?, ''),
            MagParamNum = ?,
            MagParam1 = ?, MagParam2 = ?, MagParam3 = ?, MagParam4 = ?,
            MagParam5 = ?, MagParam6 = ?, MagParam7 = ?, MagParam8 = ?,
            MagParam9 = ?, MagParam10 = ?, MagParam11 = ?, MagParam12 = ?
        WHERE ID64 = ?
        """
        params: list[tuple[Any, int, int | None]] = [
            (ref_item_id, AD_INTEGER, None),
            (opt_level, AD_TINYINT, None),
            (variance, AD_BIGINT, None),
            (data_val, AD_INTEGER, None),
            (creater_name.strip()[:64], AD_VARCHAR, 64),
            (mag_num, AD_TINYINT, None),
        ]
        for m in padded_mags:
            params.append((m, AD_BIGINT, None))
        params.append((item_id64, AD_BIGINT, None))
        self.execute(shd, sql, params)

    def delete_item(self, storage_type: int, owner_name: str, slot: int) -> int:
        """Delete an item cleanly using vSRO's _SMC_DEL_ITEM stored procedure."""
        shd = self.config.db_shard
        rows = self.query(
            shd,
            f"EXEC [{shd}].dbo._SMC_DEL_ITEM ?, ?, ?",
            [
                (storage_type, AD_INTEGER, None),
                (owner_name, AD_VARCHAR, 128),
                (slot, AD_INTEGER, None),
            ],
        )
        if not rows:
            raise RuntimeError("_SMC_DEL_ITEM returned no status.")
        code = int(list(rows[0].values())[0])
        if code != 1:
            raise RuntimeError(f"_SMC_DEL_ITEM failed with error code {code}.")
        return code
