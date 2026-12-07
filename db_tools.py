"""Extended vSRO database tools: Skills/Masteries, Gender & Appearance, Teleport, Sets, Job, Guild, Schedule, Logs."""

from __future__ import annotations

from datetime import datetime
import json
from pathlib import Path
import re
import shutil
import socket
import subprocess
from typing import Any, Callable

import win32com.client

from db import (
    AD_BIGINT,
    AD_DOUBLE,
    AD_INTEGER,
    AD_TINYINT,
    AD_VARCHAR,
    AD_VARWCHAR,
    VsroDatabase,
    _escape_like,
)
from game_translator import TOWN_TELEPORTS, encode_variance, get_item_degree, get_magic_option_range


class VsroAdminTools:
    """High-level game administration helpers backed by VsroDatabase."""

    def __init__(self, db: VsroDatabase) -> None:
        self.db = db

    # ------------------------------------------------------------------
    # Extended Character Profile, Berserk Orbs, Teleport, Build Resets
    # ------------------------------------------------------------------
    def list_char_models(self) -> list[dict[str, Any]]:
        """Return all playable Chinese/European Male/Female character models from _RefObjCommon."""
        shd = self.db.config.db_shard
        sql = f"""
        SELECT ID, CodeName128
        FROM [{shd}].dbo._RefObjCommon
        WHERE TypeID1 = 1 AND TypeID2 = 1
          AND (CodeName128 LIKE 'CHAR_CH_%' OR CodeName128 LIKE 'CHAR_EU_%')
        ORDER BY ID ASC
        """
        return self.db.query(shd, sql)

    def get_char_extended(self, char_id: int) -> dict[str, Any] | None:
        """Fetch appearance, position, berserk orbs, bag/chest sizes, PK, and job info."""
        shd = self.db.config.db_shard
        sql = f"""
        SELECT
            c.CharID, c.RefObjID, c.CharName16, ISNULL(c.NickName16, '') AS NickName16,
            c.Scale, c.CurLevel, c.Strength, c.Intellect, c.RemainStatPoint, c.RemainSkillPoint,
            c.RemainHwanCount, c.HwanLevel, c.InventorySize,
            c.LatestRegion, c.PosX, c.PosY, c.PosZ, c.WorldID,
            c.DailyPK, c.TotalPK, c.PKPenaltyPoint, c.JobPenaltyTime,
            c.JobLvl_Trader, c.JobLvl_Hunter, c.JobLvl_Robber,
            ISNULL(rc.CodeName128, '') AS ModelCodeName,
            ISNULL(r.AreaName, '') AS AreaName,
            ISNULL(r.ContinentName, '') AS ContinentName,
            ISNULL(u.UserJID, 0) AS UserJID,
            ISNULL(ci.ChestSize, 150) AS ChestSize,
            ISNULL(tj.JobType, 0) AS JobType,
            ISNULL(tj.[Level], 1) AS JobLevel,
            ISNULL(tj.[Exp], 0) AS JobExp,
            ISNULL(tj.Contribution, 0) AS JobContribution,
            ISNULL(tj.Reward, 0) AS JobReward
        FROM [{shd}].dbo._Char c
        LEFT JOIN [{shd}].dbo._RefObjCommon rc ON c.RefObjID = rc.ID
        LEFT JOIN [{shd}].dbo._RefRegion r ON c.LatestRegion = r.wRegionID
        LEFT JOIN [{shd}].dbo._User u ON c.CharID = u.CharID
        LEFT JOIN [{shd}].dbo._ChestInfo ci ON u.UserJID = ci.JID
        LEFT JOIN [{shd}].dbo._CharTrijob tj ON c.CharID = tj.CharID
        WHERE c.CharID = ?
        """
        rows = self.db.query(shd, sql, [(char_id, AD_INTEGER, None)])
        return rows[0] if rows else None

    def set_hwan_and_orbs(self, char_id: int, hwan_level: int, orbs: int) -> None:
        """Update Berserk/Knighthood title level and Berserk orb count (0..5)."""
        shd = self.db.config.db_shard
        lvl = max(0, min(255, int(hwan_level)))
        orb_val = max(0, min(5, int(orbs)))
        self.db.execute(
            shd,
            f"UPDATE [{shd}].dbo._Char SET HwanLevel = ?, RemainHwanCount = ? WHERE CharID = ?",
            [(lvl, AD_TINYINT, None), (orb_val, AD_TINYINT, None), (char_id, AD_INTEGER, None)],
        )

    def change_char_gender_or_model(
        self,
        char_id: int,
        new_ref_obj_id: int,
        scale: int | None = None,
        convert_equipped_gender: bool = True,
    ) -> dict[str, Any]:
        """Change character model/gender and optionally auto-convert equipped _M_ <-> _W_ gear & avatars."""
        shd = self.db.config.db_shard
        cur = self.db.query(
            shd,
            f"""
            SELECT c.RefObjID, rc.CodeName128
            FROM [{shd}].dbo._Char c
            LEFT JOIN [{shd}].dbo._RefObjCommon rc ON c.RefObjID = rc.ID
            WHERE c.CharID = ?
            """,
            [(char_id, AD_INTEGER, None)],
        )
        if not cur:
            raise ValueError(f"Character ID {char_id} not found.")
        tgt = self.db.query(
            shd,
            f"SELECT ID, CodeName128 FROM [{shd}].dbo._RefObjCommon WHERE ID = ? AND TypeID1 = 1 AND TypeID2 = 1",
            [(new_ref_obj_id, AD_INTEGER, None)],
        )
        if not tgt:
            raise ValueError(f"Invalid character model ID {new_ref_obj_id}.")

        old_code = str(cur[0]["CodeName128"] or "").upper()
        new_code = str(tgt[0]["CodeName128"] or "").upper()
        old_is_female = "_WOMAN_" in old_code
        new_is_female = "_WOMAN_" in new_code
        gender_changed = old_is_female != new_is_female

        if scale is not None:
            sc = max(0, min(255, int(scale)))
            self.db.execute(
                shd,
                f"UPDATE [{shd}].dbo._Char SET RefObjID = ?, Scale = ? WHERE CharID = ?",
                [(new_ref_obj_id, AD_INTEGER, None), (sc, AD_TINYINT, None), (char_id, AD_INTEGER, None)],
            )
        else:
            self.db.execute(
                shd,
                f"UPDATE [{shd}].dbo._Char SET RefObjID = ? WHERE CharID = ?",
                [(new_ref_obj_id, AD_INTEGER, None), (char_id, AD_INTEGER, None)],
            )

        self.db.execute(
            shd,
            f"UPDATE [{shd}].dbo._GuildMember SET RefObjID = ? WHERE CharID = ?",
            [(new_ref_obj_id, AD_INTEGER, None), (char_id, AD_INTEGER, None)],
        )

        converted: list[str] = []
        skipped: list[str] = []
        if convert_equipped_gender and gender_changed:
            from_tag = "_W_" if new_is_female is False else "_M_"
            to_tag = "_M_" if new_is_female is False else "_W_"

            # Inspect equipped slots (0..12) and Avatar inventory slots
            eq_rows = self.db.query(
                shd,
                f"""
                SELECT 'Inv' AS Src, inv.Slot, i.ID64, i.RefItemID, rc.CodeName128
                FROM [{shd}].dbo._Inventory inv
                JOIN [{shd}].dbo._Items i ON inv.ItemID = i.ID64
                JOIN [{shd}].dbo._RefObjCommon rc ON i.RefItemID = rc.ID
                WHERE inv.CharID = ? AND inv.Slot BETWEEN 0 AND 12 AND inv.ItemID > 0
                UNION ALL
                SELECT 'Avatar' AS Src, av.Slot, i.ID64, i.RefItemID, rc.CodeName128
                FROM [{shd}].dbo._InventoryForAvatar av
                JOIN [{shd}].dbo._Items i ON av.ItemID = i.ID64
                JOIN [{shd}].dbo._RefObjCommon rc ON i.RefItemID = rc.ID
                WHERE av.CharID = ? AND av.ItemID > 0
                """,
                [(char_id, AD_INTEGER, None), (char_id, AD_INTEGER, None)],
            )
            for row in eq_rows:
                code = str(row["CodeName128"] or "")
                if from_tag not in code:
                    continue
                target_code = code.replace(from_tag, to_tag, 1)
                match = self.db.query(
                    shd,
                    f"SELECT TOP 1 ID FROM [{shd}].dbo._RefObjCommon WHERE CodeName128 = ? AND TypeID1 = 3",
                    [(target_code, AD_VARCHAR, 128)],
                )
                if match:
                    new_item_ref = int(match[0]["ID"])
                    self.db.execute(
                        shd,
                        f"UPDATE [{shd}].dbo._Items SET RefItemID = ? WHERE ID64 = ?",
                        [(new_item_ref, AD_INTEGER, None), (int(row["ID64"]), AD_BIGINT, None)],
                    )
                    converted.append(f"{row['Src']} Slot {row['Slot']}: {code} -> {target_code}")
                else:
                    skipped.append(f"{row['Src']} Slot {row['Slot']}: {code}")

        return {
            "gender_changed": gender_changed,
            "new_model": new_code,
            "converted": converted,
            "skipped": skipped,
        }

    def teleport_character(
        self, char_id: int, region_id: int, pos_x: float, pos_y: float, pos_z: float, world_id: int = 1
    ) -> None:
        """Move character's world coordinates in _Char (safe when logged out)."""
        shd = self.db.config.db_shard
        # Handle signed smallint conversion if unsigned region_id >= 32768
        signed_reg = region_id - 65536 if region_id > 32767 else region_id
        self.db.execute(
            shd,
            f"""
            UPDATE [{shd}].dbo._Char
            SET LatestRegion = ?, PosX = {float(pos_x)}, PosY = {float(pos_y)}, PosZ = {float(pos_z)},
                WorldID = ?,
                DiedRegion = CASE WHEN DiedRegion <> 0 THEN ? ELSE 0 END
            WHERE CharID = ?
            """,
            [
                (signed_reg, AD_INTEGER, None),
                (world_id, AD_INTEGER, None),
                (signed_reg, AD_INTEGER, None),
                (char_id, AD_INTEGER, None),
            ],
        )

    def ensure_gm_bridge_ready(
        self,
        login: str,
        password: str,
        char_name: str,
    ) -> dict[str, Any]:
        """Ensure a dedicated sec_primary=1 account and bridge character exist in DB."""
        acc = self.db.config.db_account
        shd = self.db.config.db_shard
        login = login.strip()
        char_name = char_name.strip()
        if not login or not password or not char_name:
            raise ValueError("GM Bridge username, password, and character name are required.")

        created_account = False
        created_char = False
        rows = self.db.query(
            acc,
            f"SELECT JID, sec_primary, sec_content FROM [{acc}].dbo.TB_User WHERE StrUserID = ?",
            [(login, AD_VARCHAR, 25)],
        )
        if not rows:
            jid = self.db.create_account(
                login=login,
                password_input=password,
                sec_primary=1,
                sec_content=1,
                name="Admin Tool GM Bridge",
                email="bridge@localhost",
            )
            created_account = True
        else:
            jid = int(rows[0]["JID"])
            if int(rows[0]["sec_primary"] or 3) != 1 or int(rows[0]["sec_content"] or 3) != 1:
                self.db.execute(
                    acc,
                    f"UPDATE [{acc}].dbo.TB_User SET sec_primary = 1, sec_content = 1 WHERE JID = ?",
                    [(jid, AD_INTEGER, None)],
                )

        char_rows = self.db.query(
            shd,
            f"""
            SELECT c.CharID, c.CharName16, u.UserJID
            FROM [{shd}].dbo._Char c
            INNER JOIN [{shd}].dbo._User u ON u.CharID = c.CharID
            WHERE c.CharName16 = ?
            """,
            [(char_name, AD_VARCHAR, 64)],
        )
        if not char_rows:
            sp_res = self.db.query(
                shd,
                f"""
                DECLARE @rc INT;
                EXEC @rc = [{shd}].dbo._AddNewChar
                    @UserJID = ?,
                    @RefCharID = 1907,
                    @CharName = ?,
                    @CharScale = 34,
                    @StartRegionID = 25000,
                    @StartPos_X = 969.0,
                    @StartPos_Y = 0.0,
                    @StartPos_Z = 1369.0,
                    @DefaultTeleport = 1,
                    @RefMailID = 3637,
                    @RefPantsID = 3638,
                    @RefBootsID = 3639,
                    @RefWeaponID = 3632,
                    @RefShield = 10886,
                    @DurMail = 100,
                    @DurPants = 100,
                    @DurBoots = 100,
                    @DurWeapon = 100,
                    @DurShield = 100,
                    @DefaultArrow = 0;
                SELECT @rc AS ReturnCode;
                """,
                [(jid, AD_INTEGER, None), (char_name, AD_VARCHAR, 64)],
            )
            rc = int(sp_res[0]["ReturnCode"]) if sp_res else -99
            if rc <= 0:
                raise RuntimeError(
                    f"Failed to create GM bridge character '{char_name}' via _AddNewChar (code={rc})."
                )
            char_id = rc
            created_char = True
        else:
            if int(char_rows[0]["UserJID"]) != jid:
                raise ValueError(
                    f"Character '{char_name}' already exists on another account (JID {char_rows[0]['UserJID']})."
                )
            char_id = int(char_rows[0]["CharID"])

        return {
            "jid": jid,
            "char_id": char_id,
            "created_account": created_account,
            "created_char": created_char,
        }

    def set_inventory_and_chest_size(
        self, char_id: int, user_jid: int, inv_size: int, chest_size: int
    ) -> None:
        """Expand or set character InventorySize (45/77/109) and account ChestSize (150..240)."""
        shd = self.db.config.db_shard
        inv_sz = max(45, min(109, int(inv_size)))
        ch_sz = max(150, min(240, int(chest_size)))

        # Ensure _Inventory has rows 0..inv_sz-1
        self.db.execute(
            shd,
            f"""
            INSERT INTO [{shd}].dbo._Inventory (CharID, Slot, ItemID)
            SELECT ?, d.Cnt, 0
            FROM [{shd}].dbo._RefDummySlot d
            WHERE d.Cnt < ?
              AND NOT EXISTS (
                  SELECT 1 FROM [{shd}].dbo._Inventory inv WHERE inv.CharID = ? AND inv.Slot = d.Cnt
              );
            UPDATE [{shd}].dbo._Char SET InventorySize = ? WHERE CharID = ?;
            """,
            [
                (char_id, AD_INTEGER, None),
                (inv_sz, AD_INTEGER, None),
                (char_id, AD_INTEGER, None),
                (inv_sz, AD_TINYINT, None),
                (char_id, AD_INTEGER, None),
            ],
        )

        if user_jid > 0:
            self.db.execute(
                shd,
                f"""
                INSERT INTO [{shd}].dbo._Chest (UserJID, Slot, ItemID)
                SELECT ?, d.Cnt, NULL
                FROM [{shd}].dbo._RefDummySlot d
                WHERE d.Cnt < ?
                  AND NOT EXISTS (
                      SELECT 1 FROM [{shd}].dbo._Chest ch WHERE ch.UserJID = ? AND ch.Slot = d.Cnt
                  );
                IF EXISTS (SELECT 1 FROM [{shd}].dbo._ChestInfo WHERE JID = ?)
                    UPDATE [{shd}].dbo._ChestInfo SET ChestSize = ? WHERE JID = ?;
                ELSE
                    INSERT INTO [{shd}].dbo._ChestInfo (JID, ChestSize) VALUES (?, ?);
                """,
                [
                    (user_jid, AD_INTEGER, None),
                    (ch_sz, AD_INTEGER, None),
                    (user_jid, AD_INTEGER, None),
                    (user_jid, AD_INTEGER, None),
                    (ch_sz, AD_TINYINT, None),
                    (user_jid, AD_INTEGER, None),
                    (user_jid, AD_INTEGER, None),
                    (ch_sz, AD_TINYINT, None),
                ],
            )

    def reset_char_stats(self, char_id: int) -> dict[str, int]:
        """Reset STR & INT to exact base values for level and refund points to RemainStatPoint."""
        shd = self.db.config.db_shard
        rows = self.db.query(
            shd, f"SELECT CurLevel FROM [{shd}].dbo._Char WHERE CharID = ?", [(char_id, AD_INTEGER, None)]
        )
        if not rows:
            raise ValueError(f"Character ID {char_id} not found.")
        lvl = max(1, int(rows[0]["CurLevel"]))
        base_stat = 20 + (lvl - 1)
        free_pts = (lvl - 1) * 3
        self.db.execute(
            shd,
            f"UPDATE [{shd}].dbo._Char SET Strength = ?, Intellect = ?, RemainStatPoint = ? WHERE CharID = ?",
            [
                (base_stat, AD_INTEGER, None),
                (base_stat, AD_INTEGER, None),
                (free_pts, AD_INTEGER, None),
                (char_id, AD_INTEGER, None),
            ],
        )
        return {"strength": base_stat, "intellect": base_stat, "stat_points": free_pts}

    def clear_pk_and_job_penalties(self, char_id: int) -> None:
        """Clear PK counts/points and job leave cooldown timer."""
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"""
            UPDATE [{shd}].dbo._Char
            SET DailyPK = 0, TotalPK = 0, PKPenaltyPoint = 0, JobPenaltyTime = 0
            WHERE CharID = ?
            """,
            [(char_id, AD_INTEGER, None)],
        )

    # ------------------------------------------------------------------
    # Skills & Masteries
    # ------------------------------------------------------------------
    def get_char_masteries(self, char_id: int) -> list[dict[str, Any]]:
        """Fetch character mastery levels joined with _RefSkillMastery."""
        shd = self.db.config.db_shard
        return self.db.query(
            shd,
            f"""
            SELECT m.CharID, m.MasteryID, m.[Level], RTRIM(rm.Code) AS Code, rm.Weapon
            FROM [{shd}].dbo._CharSkillMastery m
            LEFT JOIN [{shd}].dbo._RefSkillMastery rm ON m.MasteryID = rm.ID
            WHERE m.CharID = ?
            ORDER BY m.MasteryID ASC
            """,
            [(char_id, AD_INTEGER, None)],
        )

    def get_char_skills(self, char_id: int) -> list[dict[str, Any]]:
        """Fetch learned skills for a character."""
        shd = self.db.config.db_shard
        return self.db.query(
            shd,
            f"""
            SELECT cs.SkillID, cs.Enable, s.GroupID, s.Basic_Code, s.Basic_Name,
                   s.Basic_Level, s.ReqCommon_Mastery1, s.ReqCommon_MasteryLevel1
            FROM [{shd}].dbo._CharSkill cs
            JOIN [{shd}].dbo._RefSkill s ON cs.SkillID = s.ID
            WHERE cs.CharID = ?
            ORDER BY s.ReqCommon_Mastery1 ASC, s.GroupID ASC, s.Basic_Level DESC
            """,
            [(char_id, AD_INTEGER, None)],
        )

    def get_char_timed_jobs(self, char_id: int) -> list[dict[str, Any]]:
        """Fetch active buffs, timed scrolls, and tickets from _TimedJob with English game names."""
        shd = self.db.config.db_shard
        rows = self.db.query(
            shd,
            f"""
            SELECT
                tj.ID, tj.CharID, tj.Category, tj.JobID, tj.TimeToKeep,
                tj.Data1, tj.Data2, tj.Data3, tj.Serial64,
                ISNULL(s.Basic_Code, '') AS SkillCode,
                ISNULL(s.Basic_Name, '') AS SkillName,
                ISNULL(s.UI_SkillName, '') AS SkillStrID,
                ISNULL(o1.CodeName128, '') AS ObjCode,
                ISNULL(o1.ObjName128, '') AS ObjName,
                ISNULL(o1.NameStrID128, '') AS ObjStrID,
                ISNULL(o2.CodeName128, '') AS D1ObjCode,
                ISNULL(o2.ObjName128, '') AS D1ObjName,
                ISNULL(o2.NameStrID128, '') AS D1ObjStrID
            FROM [{shd}].dbo._TimedJob tj
            LEFT JOIN [{shd}].dbo._RefSkill s ON tj.JobID = s.ID
            LEFT JOIN [{shd}].dbo._RefObjCommon o1 ON tj.JobID = o1.ID
            LEFT JOIN [{shd}].dbo._RefObjCommon o2 ON tj.Data1 = o2.ID
            WHERE tj.CharID = ?
            ORDER BY tj.Category ASC, tj.ID ASC
            """,
            [(char_id, AD_INTEGER, None)],
        )
        names = self.db.get_item_names()

        def fmt_sec(sec: int) -> str:
            if sec <= 0:
                return "0s"
            hrs, rem = divmod(sec, 3600)
            mins, secs = divmod(rem, 60)
            if hrs > 0:
                return f"{hrs}h {mins:02d}m {secs:02d}s"
            return f"{mins}m {secs:02d}s"

        def fmt_time(val: int, data2: int = 0, data3: int = 0) -> str:
            if val >= 1_000_000_000:
                try:
                    return "Until " + datetime.fromtimestamp(val).strftime("%Y-%m-%d %H:%M:%S")
                except Exception:
                    return str(val)
            if val <= 5 and data2 >= 1_000_000_000:
                try:
                    dt_str = datetime.fromtimestamp(data2).strftime("%Y-%m-%d %H:%M")
                    dur = f" ({fmt_sec(data3 // 1000)})" if data3 >= 1000 else ""
                    return f"Until {dt_str}{dur}"
                except Exception:
                    pass
            return f"Remaining: {fmt_sec(val)}"

        for r in rows:
            cat = int(r["Category"] or 0)
            if cat in (0, 5):
                sid = str(r["SkillStrID"] or "").strip()
                r["DisplayName"] = names.get(sid) or r["SkillName"] or r["SkillCode"] or f"Skill #{r['JobID']}"
                r["TypeLabel"] = "Active Buff / Scroll Skill"
                r["DBCode"] = r["SkillCode"] or f"SkillID {r['JobID']}"
            elif cat == 6 and r["D1ObjCode"]:
                sid = str(r["D1ObjStrID"] or "").strip()
                r["DisplayName"] = names.get(sid) or r["D1ObjName"] or r["D1ObjCode"]
                r["TypeLabel"] = "Timed Scroll / Premium Item"
                r["DBCode"] = r["D1ObjCode"]
            else:
                sid = str(r["ObjStrID"] or "").strip()
                r["DisplayName"] = names.get(sid) or r["ObjName"] or r["ObjCode"] or r["SkillName"] or f"Job #{r['JobID']}"
                r["TypeLabel"] = {
                    3: "Timed Helper / Ticket",
                    10: "EXP / SP Boost Scroll",
                }.get(cat, f"Timed Effect (Cat {cat})")
                r["DBCode"] = r["ObjCode"] or r["SkillCode"] or f"ID {r['JobID']}"
            r["TimeDisplay"] = fmt_time(
                int(r["TimeToKeep"] or 0),
                int(r["Data2"] or 0),
                int(r["Data3"] or 0),
            )
        return rows

    def remove_timed_job(self, char_id: int, timed_job_id: int) -> None:
        """Delete a single active buff/scroll entry from _TimedJob."""
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"DELETE FROM [{shd}].dbo._TimedJob WHERE ID = ? AND CharID = ?",
            [(int(timed_job_id), AD_INTEGER, None), (int(char_id), AD_INTEGER, None)],
        )

    def clear_all_timed_jobs(self, char_id: int) -> int:
        """Remove all active buffs and timed scrolls from _TimedJob for a character."""
        shd = self.db.config.db_shard
        before = len(self.get_char_timed_jobs(char_id))
        self.db.execute(
            shd,
            f"DELETE FROM [{shd}].dbo._TimedJob WHERE CharID = ?",
            [(int(char_id), AD_INTEGER, None)],
        )
        return before

    def set_char_masteries(self, char_id: int, updates: dict[int, int]) -> None:
        """Update mastery levels in _CharSkillMastery (inserting if absent)."""
        shd = self.db.config.db_shard
        for mastery_id, level in updates.items():
            lvl = max(0, min(255, int(level)))
            self.db.execute(
                shd,
                f"""
                IF EXISTS (SELECT 1 FROM [{shd}].dbo._CharSkillMastery WHERE CharID = ? AND MasteryID = ?)
                    UPDATE [{shd}].dbo._CharSkillMastery SET [Level] = ? WHERE CharID = ? AND MasteryID = ?;
                ELSE
                    INSERT INTO [{shd}].dbo._CharSkillMastery (CharID, MasteryID, [Level]) VALUES (?, ?, ?);
                """,
                [
                    (char_id, AD_INTEGER, None),
                    (mastery_id, AD_INTEGER, None),
                    (lvl, AD_TINYINT, None),
                    (char_id, AD_INTEGER, None),
                    (mastery_id, AD_INTEGER, None),
                    (char_id, AD_INTEGER, None),
                    (mastery_id, AD_INTEGER, None),
                    (lvl, AD_TINYINT, None),
                ],
            )

    def max_all_skills_for_masteries(self, char_id: int) -> dict[str, int]:
        """Learn/upgrade the max unlocked rank of every player skill in the character's active masteries."""
        shd = self.db.config.db_shard
        masteries = self.get_char_masteries(char_id)
        active = {int(m["MasteryID"]): int(m["Level"]) for m in masteries if int(m["Level"]) > 0}
        if not active:
            return {"learned_or_upgraded": 0, "total_skills": len(self.get_char_skills(char_id))}

        clauses = " OR ".join(
            f"(s.ReqCommon_Mastery1 = {mid} AND s.ReqCommon_MasteryLevel1 <= {lvl})"
            for mid, lvl in active.items()
        )
        candidates = self.db.query(
            shd,
            f"""
            SELECT s.ID, s.GroupID, s.Basic_Level, s.Basic_Code
            FROM [{shd}].dbo._RefSkill s
            WHERE s.Service = 1
              AND ((s.UI_SkillTab < 255 AND s.ReqLearn_SP > 0) OR s.Basic_Code LIKE 'SKILL_%_BASE_01')
              AND (s.Basic_Code LIKE 'SKILL_CH_%' OR s.Basic_Code LIKE 'SKILL_EU_%')
              AND ({clauses})
            ORDER BY s.GroupID ASC, s.Basic_Level DESC, s.ID DESC
            """,
        )

        # Pick highest unlocked rank per GroupID
        best_by_group: dict[int, int] = {}
        for c in candidates:
            gid = int(c["GroupID"])
            if gid not in best_by_group:
                best_by_group[gid] = int(c["ID"])

        existing = self.get_char_skills(char_id)
        existing_by_group = {int(r["GroupID"]): int(r["SkillID"]) for r in existing}
        existing_ids = {int(r["SkillID"]) for r in existing}

        conn = self.db._open(shd)
        changed = 0
        try:
            conn.BeginTrans()
            try:
                for gid, best_id in best_by_group.items():
                    old_id = existing_by_group.get(gid)
                    if old_id == best_id and best_id in existing_ids:
                        continue
                    if old_id is not None:
                        del_cmd = win32com.client.Dispatch("ADODB.Command")
                        del_cmd.ActiveConnection = conn
                        del_cmd.CommandText = (
                            f"DELETE cs FROM [{shd}].dbo._CharSkill cs "
                            f"JOIN [{shd}].dbo._RefSkill s ON cs.SkillID = s.ID "
                            f"WHERE cs.CharID = ? AND s.GroupID = ?"
                        )
                        self.db._bind_params(del_cmd, [(char_id, AD_INTEGER, None), (gid, AD_INTEGER, None)])
                        del_cmd.Execute()
                    ins_cmd = win32com.client.Dispatch("ADODB.Command")
                    ins_cmd.ActiveConnection = conn
                    ins_cmd.CommandText = f"INSERT INTO [{shd}].dbo._CharSkill (CharID, SkillID, Enable) VALUES (?, ?, 1)"
                    self.db._bind_params(ins_cmd, [(char_id, AD_INTEGER, None), (best_id, AD_INTEGER, None)])
                    ins_cmd.Execute()
                    changed += 1
                conn.CommitTrans()
            except Exception:
                conn.RollbackTrans()
                raise
        finally:
            conn.Close()

        total = len(self.get_char_skills(char_id))
        return {"learned_or_upgraded": changed, "total_skills": total}

    def reset_char_skills_and_masteries(self, char_id: int, refund_sp: int = 0) -> int:
        """Remove learned skills (keeping Punch and BASE_01 starter skills) and reset masteries to 0."""
        shd = self.db.config.db_shard
        before = len(self.get_char_skills(char_id))
        self.db.execute(
            shd,
            f"""
            DELETE cs
            FROM [{shd}].dbo._CharSkill cs
            JOIN [{shd}].dbo._RefSkill s ON cs.SkillID = s.ID
            WHERE cs.CharID = ?
              AND s.Basic_Code <> 'SKILL_PUNCH_01'
              AND s.Basic_Code NOT LIKE 'SKILL_%_BASE_01';
            UPDATE [{shd}].dbo._CharSkillMastery SET [Level] = 0 WHERE CharID = ?;
            """,
            [(char_id, AD_INTEGER, None), (char_id, AD_INTEGER, None)],
        )
        if refund_sp > 0:
            self.db.execute(
                shd,
                f"UPDATE [{shd}].dbo._Char SET RemainSkillPoint = RemainSkillPoint + ? WHERE CharID = ?",
                [(int(refund_sp), AD_INTEGER, None), (char_id, AD_INTEGER, None)],
            )
        after = len(self.get_char_skills(char_id))
        return max(0, before - after)

    # ------------------------------------------------------------------
    # Starter / Full Equipment Set Builder
    # ------------------------------------------------------------------
    def build_full_blues_for_item(
        self,
        item_row: dict[str, Any],
        magic_opt_by_name: dict[str, list[dict[str, Any]]],
    ) -> list[int]:
        """Generate optimal max-value Blue Options list matching the item type & degree."""
        t2 = int(item_row.get("TypeID2") or 0)
        t3 = int(item_row.get("TypeID3") or 0)
        if t2 != 1:
            return []
        deg = max(1, get_item_degree(item_row))

        def pick_opt(name: str) -> int:
            cands = magic_opt_by_name.get(name) or []
            active = [c for c in cands if int(c.get("Service") or 0) == 1] or cands
            if not active:
                return 0
            row = next((c for c in active if int(c.get("MLevel") or 0) == deg), None)
            if not row:
                le = [c for c in active if int(c.get("MLevel") or 0) <= deg]
                row = max(le, key=lambda c: int(c.get("MLevel") or 0)) if le else active[0]
            _mn, mx = get_magic_option_range(row)
            return (int(mx) << 32) | int(row["ID"])

        if t3 == 6:  # Weapon
            names = ["MATTR_STR", "MATTR_INT", "MATTR_DUR", "MATTR_HR", "MATTR_CRITICAL", "MATTR_ATHANASIA", "MATTR_ASTRAL", "MATTR_LUCK", "MATTR_SOLID"]
        elif t3 == 4:  # Shield
            names = ["MATTR_STR", "MATTR_INT", "MATTR_DUR", "MATTR_BLOCKRATE", "MATTR_ATHANASIA", "MATTR_ASTRAL", "MATTR_LUCK", "MATTR_SOLID"]
        elif t3 in (1, 2, 3, 9, 10, 11):  # Armor
            names = ["MATTR_STR", "MATTR_INT", "MATTR_DUR", "MATTR_ER", "MATTR_HP", "MATTR_MP", "MATTR_ATHANASIA", "MATTR_ASTRAL", "MATTR_LUCK", "MATTR_SOLID"]
        elif t3 in (5, 12):  # Accessory
            t4 = int(item_row.get("TypeID4") or 0)
            names = ["MATTR_STR", "MATTR_INT", "MATTR_RESIST_BURN", "MATTR_RESIST_FROSTBITE", "MATTR_RESIST_ESHOCK", "MATTR_RESIST_POISON", "MATTR_RESIST_ZOMBIE", "MATTR_ATHANASIA", "MATTR_LUCK"]
            if t4 == 1:
                names.append("MATTR_RESIST_SLEEP")
            elif t4 == 2:
                names.append("MATTR_RESIST_STUN")
            elif t4 == 3:
                names.append("MATTR_RESIST_FEAR")
        else:
            return []

        return [val for val in (pick_opt(n) for n in names) if val != 0][:12]

    def give_equipment_set(
        self,
        storage_type: int,
        char_id: int,
        user_jid: int,
        race: str,
        gender: str,
        degree: int,
        rarity: str,
        armor_type: str,
        weapon_code: str,
        include_shield: bool,
        include_acc: bool,
        opt_level: int,
        white_pct: int,
        add_full_blues: bool,
        magic_opt_by_name: dict[str, list[dict[str, Any]]],
    ) -> dict[str, Any]:
        """Find matching armor 6pc + weapon + shield + accessories and insert them."""
        shd = self.db.config.db_shard
        deg_str = f"{degree:02d}"
        rare_suffix = {
            "Normal": "_%",
            "Seal of Star": "%_A_RARE",
            "Seal of Moon": "%_B_RARE",
            "Seal of Sun": "%_C_RARE",
            "Seal of Nova": "%_A_RARE",
        }.get(rarity, "_%")

        def find_item(pattern: str, exclude_rare: bool = False) -> dict[str, Any] | None:
            extra = "AND rc.CodeName128 NOT LIKE '%_RARE%'" if exclude_rare else ""
            rows = self.db.query(
                shd,
                f"""
                SELECT TOP 1 rc.ID, rc.CodeName128, rc.TypeID2, rc.TypeID3, rc.TypeID4,
                       ISNULL(ri.Dur_L, 100) AS Dur_L, ISNULL(ri.ItemClass, 0) AS ItemClass
                FROM [{shd}].dbo._RefObjCommon rc
                LEFT JOIN [{shd}].dbo._RefObjItem ri ON rc.Link = ri.ID
                WHERE rc.Service = 1 AND rc.TypeID1 = 3 AND rc.TypeID2 = 1
                  AND rc.CodeName128 LIKE ? {extra}
                ORDER BY rc.ID ASC
                """,
                [(pattern, AD_VARCHAR, 128)],
            )
            return rows[0] if rows else None

        is_norm = rarity == "Normal"
        g_tag = "M" if gender.upper() == "M" else "W"
        targets: list[tuple[str, dict[str, Any] | None]] = []

        # 6 armor pieces: HA/CA, SA, BA, LA, AA, FA
        for part in ("CA", "HA", "SA", "BA", "LA", "AA", "FA"):
            if part == "CA" and race == "EU":
                continue
            if part == "HA" and armor_type == "CLOTHES" and race == "CH":
                # CH clothes cap uses CA or HA depending on degree
                pass
            pat = f"ITEM_{race}_{g_tag}_{armor_type}_{deg_str}_{part}_{'_' if is_norm else ''}"
            if is_norm:
                found = find_item(f"ITEM_{race}_{g_tag}_{armor_type}_{deg_str}_{part}_%", exclude_rare=True)
            else:
                found = find_item(f"ITEM_{race}_{g_tag}_{armor_type}_{deg_str}_{part}{rare_suffix}")
            if found:
                # Avoid duplicate Head piece if both CA and HA exist
                if part in ("CA", "HA") and any(k in ("Head_CA", "Head_HA") for k, _ in targets):
                    continue
                targets.append((f"Head_{part}" if part in ("CA", "HA") else part, found))

        # Weapon
        if weapon_code and weapon_code != "NONE":
            if is_norm:
                w = find_item(f"ITEM_{race}_{weapon_code}_{deg_str}_%", exclude_rare=True)
            else:
                w = find_item(f"ITEM_{race}_{weapon_code}_{deg_str}{rare_suffix}")
            targets.append(("Weapon", w))

        # Shield
        if include_shield:
            if is_norm:
                sh = find_item(f"ITEM_{race}_SHIELD_{deg_str}_%", exclude_rare=True)
            else:
                sh = find_item(f"ITEM_{race}_SHIELD_{deg_str}{rare_suffix}")
            targets.append(("Shield", sh))

        # Accessories (Earring, Necklace, 2x Ring)
        if include_acc:
            for acc_kind, count in (("EARRING", 1), ("NECKLACE", 1), ("RING", 2)):
                if is_norm:
                    ac = find_item(f"ITEM_{race}_{acc_kind}_{deg_str}_%", exclude_rare=True)
                else:
                    ac = find_item(f"ITEM_{race}_{acc_kind}_{deg_str}{rare_suffix}")
                for idx in range(count):
                    targets.append((f"{acc_kind}_{idx+1}", ac))

        added: list[str] = []
        missing: list[str] = []
        for label, item in targets:
            if not item:
                missing.append(label)
                continue
            var_val = encode_variance([white_pct] * 8, int(item["TypeID2"]), int(item["TypeID3"]), 0) if white_pct > 0 else 0
            mags = self.build_full_blues_for_item(item, magic_opt_by_name) if add_full_blues else []
            res = self.db.add_item(
                storage_type=storage_type,
                char_id=char_id,
                user_jid=user_jid,
                ref_item_id=int(item["ID"]),
                opt_level=opt_level,
                data_val=max(1, int(item["Dur_L"] or 100)),
                variance=var_val,
                mag_params=mags,
            )
            added.append(f"{item['CodeName128']} -> Slot {res['slot']}")

        return {"added": added, "missing": missing}

    # ------------------------------------------------------------------
    # Job System (_CharTrijob + _Char.NickName16)
    # ------------------------------------------------------------------
    def update_trijob(
        self,
        char_id: int,
        job_type: int,
        job_level: int,
        job_exp: int,
        contribution: int,
        reward: int,
        nickname: str,
    ) -> None:
        """Update character's Trader/Thief/Hunter profile in _CharTrijob and NickName16 in _Char."""
        shd = self.db.config.db_shard
        nick = nickname.strip()[:16]
        jt = max(0, min(3, int(job_type)))
        jl = max(1, min(255, int(job_level)))
        self.db.execute(
            shd,
            f"""
            UPDATE [{shd}].dbo._Char SET NickName16 = ? WHERE CharID = ?;
            IF EXISTS (SELECT 1 FROM [{shd}].dbo._CharTrijob WHERE CharID = ?)
                UPDATE [{shd}].dbo._CharTrijob
                SET JobType = ?, [Level] = ?, [Exp] = ?, Contribution = ?, Reward = ?
                WHERE CharID = ?;
            ELSE
                INSERT INTO [{shd}].dbo._CharTrijob (CharID, JobType, [Level], [Exp], Contribution, Reward)
                VALUES (?, ?, ?, ?, ?, ?);
            """,
            [
                (nick, AD_VARCHAR, 64),
                (char_id, AD_INTEGER, None),
                (char_id, AD_INTEGER, None),
                (jt, AD_TINYINT, None),
                (jl, AD_TINYINT, None),
                (int(job_exp), AD_INTEGER, None),
                (int(contribution), AD_INTEGER, None),
                (int(reward), AD_INTEGER, None),
                (char_id, AD_INTEGER, None),
                (char_id, AD_INTEGER, None),
                (jt, AD_TINYINT, None),
                (jl, AD_TINYINT, None),
                (int(job_exp), AD_INTEGER, None),
                (int(contribution), AD_INTEGER, None),
                (int(reward), AD_INTEGER, None),
            ],
        )

    # ------------------------------------------------------------------
    # Guilds & Fortresses
    # ------------------------------------------------------------------
    def list_guilds(self) -> list[dict[str, Any]]:
        """List all guilds (ID > 0) with member count and master name."""
        shd = self.db.config.db_shard
        return self.db.query(
            shd,
            f"""
            SELECT g.ID, g.Name, g.Lvl, g.GatheredSP, g.Gold, g.FoundationDate,
                   ISNULL(g.MasterCommentTitle, '') AS MasterCommentTitle,
                   (SELECT COUNT(*) FROM [{shd}].dbo._GuildMember gm WHERE gm.GuildID = g.ID) AS MemberCount,
                   ISNULL((SELECT TOP 1 gm.CharName FROM [{shd}].dbo._GuildMember gm WHERE gm.GuildID = g.ID AND gm.MemberClass = 0), '') AS MasterName
            FROM [{shd}].dbo._Guild g
            WHERE g.ID > 0
            ORDER BY g.ID ASC
            """,
        )

    def get_guild_members(self, guild_id: int) -> list[dict[str, Any]]:
        shd = self.db.config.db_shard
        return self.db.query(
            shd,
            f"""
            SELECT GuildID, CharID, CharName, MemberClass, CharLevel, GP_Donation, Contribution, ISNULL(Nickname, '') AS Nickname
            FROM [{shd}].dbo._GuildMember
            WHERE GuildID = ?
            ORDER BY MemberClass ASC, CharLevel DESC
            """,
            [(guild_id, AD_INTEGER, None)],
        )

    def update_guild(self, guild_id: int, new_name: str, lvl: int, sp: int, gold: int) -> None:
        shd = self.db.config.db_shard
        clean = new_name.strip()
        if len(clean) < 2 or len(clean) > 16:
            raise ValueError("Guild name must be 2 to 16 characters.")
        cur = self.db.query(shd, f"SELECT Name FROM [{shd}].dbo._Guild WHERE ID = ?", [(guild_id, AD_INTEGER, None)])
        if not cur:
            raise ValueError(f"Guild ID {guild_id} not found.")
        old_name = str(cur[0]["Name"])
        if clean != old_name:
            rows = self.db.query(
                shd,
                f"EXEC [{shd}].dbo._RenameGuildName ?, ?",
                [(old_name, AD_VARCHAR, 64), (clean, AD_VARCHAR, 64)],
            )
            code = int(list(rows[0].values())[0]) if rows else -99
            if code != 1:
                raise RuntimeError(f"Guild rename failed (code {code}; name may already exist).")
        self.db.execute(
            shd,
            f"UPDATE [{shd}].dbo._Guild SET Lvl = ?, GatheredSP = ?, Gold = ? WHERE ID = ?",
            [
                (max(1, min(5, int(lvl))), AD_TINYINT, None),
                (max(0, int(sp)), AD_INTEGER, None),
                (max(0, int(gold)), AD_BIGINT, None),
                (guild_id, AD_INTEGER, None),
            ],
        )

    def delegate_guild_master(self, guild_id: int, new_master_char_id: int) -> None:
        """Promote a guild member to Guild Master (MemberClass=0) and demote previous master."""
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"""
            UPDATE [{shd}].dbo._GuildMember SET MemberClass = 10 WHERE GuildID = ? AND MemberClass = 0;
            UPDATE [{shd}].dbo._GuildMember SET MemberClass = 0 WHERE GuildID = ? AND CharID = ?;
            """,
            [(guild_id, AD_INTEGER, None), (guild_id, AD_INTEGER, None), (new_master_char_id, AD_INTEGER, None)],
        )

    def list_fortresses(self) -> list[dict[str, Any]]:
        shd = self.db.config.db_shard
        return self.db.query(
            shd,
            f"""
            SELECT sf.FortressID, sf.GuildID, sf.TaxRatio, sf.Tax,
                   rf.CodeName128, rf.Name AS FortressName,
                   ISNULL(g.Name, '(Unclaimed)') AS GuildName
            FROM [{shd}].dbo._SiegeFortress sf
            JOIN [{shd}].dbo._RefSiegeFortress rf ON sf.FortressID = rf.FortressID
            LEFT JOIN [{shd}].dbo._Guild g ON sf.GuildID = g.ID AND g.ID > 0
            ORDER BY sf.FortressID ASC
            """,
        )

    def update_fortress(self, fortress_id: int, guild_id: int, tax_ratio: int) -> None:
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"UPDATE [{shd}].dbo._SiegeFortress SET GuildID = ?, TaxRatio = ? WHERE FortressID = ?",
            [
                (max(0, int(guild_id)), AD_INTEGER, None),
                (max(0, min(20, int(tax_ratio))), AD_TINYINT, None),
                (fortress_id, AD_INTEGER, None),
            ],
        )

    # ------------------------------------------------------------------
    # Event Schedules & Server Rates Config
    # ------------------------------------------------------------------
    def list_schedules(self) -> list[dict[str, Any]]:
        shd = self.db.config.db_shard
        return self.db.query(
            shd,
            f"""
            SELECT s.ScheduleIdx, s.ScheduleDefineIdx, d.ScheduleName,
                   ISNULL(NULLIF(s.Description, ''), d.Description) AS Description,
                   CONVERT(varchar(19), s.DateStart, 120) AS DateStart,
                   CONVERT(varchar(19), s.DateEnd, 120) AS DateEnd,
                   s.MainInterval_Type, s.SubInterval_DayOfWeek,
                   s.SubInterval_StartTimeHour, s.SubInterval_StartTimeMinute,
                   s.SubInterval_DurationSecond
            FROM [{shd}].dbo._Schedule s
            JOIN [{shd}].dbo._RefScheduleDefine d ON s.ScheduleDefineIdx = d.ScheduleDefineIdx
            ORDER BY s.ScheduleIdx ASC
            """,
        )

    def update_schedule_window(
        self,
        schedule_idx: int,
        hour: int,
        minute: int,
        duration_sec: int,
        date_end: str,
        description: str,
    ) -> None:
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"""
            UPDATE [{shd}].dbo._Schedule
            SET SubInterval_StartTimeHour = ?,
                SubInterval_StartTimeMinute = ?,
                SubInterval_DurationSecond = ?,
                DateEnd = CAST(? AS datetime),
                Description = ?
            WHERE ScheduleIdx = ?
            """,
            [
                (max(0, min(23, int(hour))), AD_TINYINT, None),
                (max(0, min(59, int(minute))), AD_TINYINT, None),
                (max(1, int(duration_sec)), AD_INTEGER, None),
                (date_end.strip(), AD_VARCHAR, 32),
                (description.strip()[:1000], AD_VARCHAR, 2000),
                (schedule_idx, AD_INTEGER, None),
            ],
        )

    def list_shard_config(self) -> list[dict[str, Any]]:
        shd = self.db.config.db_shard
        return self.db.query(
            shd,
            f"SELECT ID, Service, CodeName128, CodeDesc128, Value, Type FROM [{shd}].dbo._RefShardContentConfig ORDER BY ID ASC",
        )

    def update_shard_config(self, cfg_id: int, value: str) -> None:
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"UPDATE [{shd}].dbo._RefShardContentConfig SET Value = ? WHERE ID = ?",
            [(value.strip()[:128], AD_VARCHAR, 128), (cfg_id, AD_INTEGER, None)],
        )

    # ------------------------------------------------------------------
    # Logs Viewer (SRO_VT_LOG)
    # ------------------------------------------------------------------
    def query_char_logs(self, search: str = "", limit: int = 200) -> list[dict[str, Any]]:
        logdb = self.db.config.db_log
        shd = self.db.config.db_shard
        term = search.strip()
        like = f"%{_escape_like(term)}%"
        n = max(10, min(1000, int(limit)))
        return self.db.query(
            logdb,
            f"""
            SELECT TOP {n}
                l.CharID,
                ISNULL(c.CharName16, CAST(l.CharID AS varchar(20))) AS CharName,
                CONVERT(varchar(19), l.EventTime, 120) AS EventTime,
                l.EventID,
                ISNULL(l.EventPos, '') AS EventPos,
                ISNULL(l.strDesc, '') AS strDesc
            FROM [{logdb}].dbo._LogEventChar l
            LEFT JOIN [{shd}].dbo._Char c ON l.CharID = c.CharID
            WHERE (? = '' OR c.CharName16 LIKE ? ESCAPE '\\' OR l.EventPos LIKE ? ESCAPE '\\' OR CAST(l.CharID AS varchar(20)) = ?)
            ORDER BY l.EventTime DESC
            """,
            [(term, AD_VARCHAR, 64), (like, AD_VARCHAR, 64), (like, AD_VARCHAR, 64), (term, AD_VARCHAR, 20)],
        )

    def query_item_logs(self, search: str = "", limit: int = 200) -> list[dict[str, Any]]:
        logdb = self.db.config.db_log
        shd = self.db.config.db_shard
        term = search.strip()
        like = f"%{_escape_like(term)}%"
        n = max(10, min(1000, int(limit)))
        rows = self.db.query(
            logdb,
            f"""
            SELECT TOP {n}
                CONVERT(varchar(19), l.EventTime, 120) AS EventTime,
                l.CharID,
                ISNULL(c.CharName16, CAST(l.CharID AS varchar(20))) AS CharName,
                l.ItemRefID,
                ISNULL(rc.CodeName128, '') AS CodeName128,
                ISNULL(rc.NameStrID128, '') AS NameStrID128,
                l.Operation,
                l.dwData,
                ISNULL(l.EventPos, '') AS EventPos,
                ISNULL(l.strDesc, '') AS strDesc,
                l.Gold
            FROM [{logdb}].dbo._LogEventItem l
            LEFT JOIN [{shd}].dbo._Char c ON l.CharID = c.CharID
            LEFT JOIN [{shd}].dbo._RefObjCommon rc ON l.ItemRefID = rc.ID
            WHERE (? = '' OR c.CharName16 LIKE ? ESCAPE '\\' OR rc.CodeName128 LIKE ? ESCAPE '\\' OR l.strDesc LIKE ? ESCAPE '\\')
            ORDER BY l.EventTime DESC
            """,
            [
                (term, AD_VARCHAR, 64),
                (like, AD_VARCHAR, 64),
                (like, AD_VARCHAR, 64),
                (like, AD_VARCHAR, 64),
            ],
        )
        names = self.db.get_item_names()
        for r in rows:
            sid = str(r.get("NameStrID128") or "").strip()
            r["ItemName"] = names.get(sid) or r.get("CodeName128") or f"Ref#{r['ItemRefID']}"
        return rows

    # ------------------------------------------------------------------
    # Monster Drop Editor (_RefMonster_AssignedItemDrop & RndDrop)
    # ------------------------------------------------------------------
    def list_monsters(
        self,
        search: str = "",
        mode: str = "all",
        limit: int = 500,
    ) -> list[dict[str, Any]]:
        """List monsters with level, rarity, HP, and assigned drop counts; supports English/code/ID search."""
        shd = self.db.config.db_shard
        sql = f"""
        SELECT
            c.ID,
            c.Service,
            c.CodeName128,
            ISNULL(c.NameStrID128, '') AS NameStrID128,
            c.Rarity,
            ISNULL(oc.Lvl, 0) AS Lvl,
            ISNULL(oc.MaxHP, 0) AS MaxHP,
            ISNULL(dc.DirectCount, 0) AS DirectDropCount,
            ISNULL(rc.RndCount, 0) AS RndDropCount
        FROM [{shd}].dbo._RefObjCommon c
        LEFT JOIN [{shd}].dbo._RefObjChar oc ON c.Link = oc.ID
        LEFT JOIN (
            SELECT RefMonsterID, COUNT(*) AS DirectCount
            FROM [{shd}].dbo._RefMonster_AssignedItemDrop
            GROUP BY RefMonsterID
        ) dc ON c.ID = dc.RefMonsterID
        LEFT JOIN (
            SELECT RefMonsterID, COUNT(*) AS RndCount
            FROM [{shd}].dbo._RefMonster_AssignedItemRndDrop
            GROUP BY RefMonsterID
        ) rc ON c.ID = rc.RefMonsterID
        WHERE c.Service = 1
          AND c.TypeID1 = 1
          AND c.TypeID2 = 2
          AND c.TypeID3 = 1
        ORDER BY oc.Lvl ASC, c.Rarity DESC, c.ID ASC
        """
        rows = self.db.query(shd, sql)
        names = self.db.get_item_names()
        q = search.strip().lower()
        out: list[dict[str, Any]] = []
        for r in rows:
            rar = int(r.get("Rarity") or 0)
            direct_cnt = int(r.get("DirectDropCount") or 0)
            rnd_cnt = int(r.get("RndDropCount") or 0)

            if mode == "uniques" and rar != 3:
                continue
            if mode == "with_drops" and (direct_cnt + rnd_cnt) == 0:
                continue
            if mode == "normal" and rar != 0:
                continue
            if mode == "giants" and rar not in (1, 6, 7, 8):
                continue

            sid = str(r.get("NameStrID128") or "").strip()
            disp = names.get(sid) or str(r.get("CodeName128") or f"Mob#{r['ID']}")
            r["DisplayName"] = disp
            if q:
                if (
                    q not in disp.lower()
                    and q not in str(r["CodeName128"]).lower()
                    and q != str(r["ID"])
                ):
                    continue
            out.append(r)
            if len(out) >= limit:
                break
        return out

    def get_monster_drops(self, monster_id: int, monster_lvl: int = 0) -> dict[str, Any]:
        """Fetch direct item drops, random drop groups, and gold drop entry for a monster."""
        shd = self.db.config.db_shard
        names = self.db.get_item_names()

        direct_rows = self.db.query(
            shd,
            f"""
            SELECT
                d.RefMonsterID,
                d.RefItemID,
                ISNULL(i.CodeName128, '') AS CodeName128,
                ISNULL(i.NameStrID128, '') AS NameStrID128,
                ISNULL(i.Service, 0) AS ItemService,
                d.DropGroupType,
                d.OptLevel,
                d.DropAmountMin,
                d.DropAmountMax,
                CAST(d.DropRatio AS float) AS DropRatio
            FROM [{shd}].dbo._RefMonster_AssignedItemDrop d
            LEFT JOIN [{shd}].dbo._RefObjCommon i ON d.RefItemID = i.ID
            WHERE d.RefMonsterID = ?
            ORDER BY d.DropRatio DESC, d.RefItemID ASC
            """,
            [(int(monster_id), AD_INTEGER, None)],
        )
        for r in direct_rows:
            sid = str(r.get("NameStrID128") or "").strip()
            r["ItemName"] = names.get(sid) or str(r.get("CodeName128") or f"Item#{r['RefItemID']}")

        rnd_rows = self.db.query(
            shd,
            f"""
            SELECT
                r.Service,
                r.RefMonsterID,
                r.RefItemGroupID,
                ISNULL(r.ItemGroupCodeName128, '') AS ItemGroupCodeName128,
                r.Overlap,
                r.DropAmountMin,
                r.DropAmountMax,
                CAST(r.DropRatio AS float) AS DropRatio,
                ISNULL(gc.ItemCnt, 0) AS GroupItemCount
            FROM [{shd}].dbo._RefMonster_AssignedItemRndDrop r
            LEFT JOIN (
                SELECT RefItemGroupID, COUNT(*) AS ItemCnt
                FROM [{shd}].dbo._RefDropItemGroup
                GROUP BY RefItemGroupID
            ) gc ON r.RefItemGroupID = gc.RefItemGroupID
            WHERE r.RefMonsterID = ?
            ORDER BY r.DropRatio DESC, r.RefItemGroupID ASC
            """,
            [(int(monster_id), AD_INTEGER, None)],
        )

        gold_rows = []
        if monster_lvl > 0:
            gold_rows = self.db.query(
                shd,
                f"SELECT MonLevel, CAST(DropProb AS float) AS DropProb, GoldMin, GoldMax FROM [{shd}].dbo._RefDropGold WHERE MonLevel = ?",
                [(int(monster_lvl), AD_TINYINT, None)],
            )

        return {
            "direct": direct_rows,
            "random_groups": rnd_rows,
            "gold": gold_rows[0] if gold_rows else None,
        }

    def get_drop_group_items(self, group_id: int) -> list[dict[str, Any]]:
        """List all items inside a _RefDropItemGroup with their relative SelectRatio."""
        shd = self.db.config.db_shard
        names = self.db.get_item_names()
        rows = self.db.query(
            shd,
            f"""
            SELECT
                g.Service,
                g.RefItemGroupID,
                g.CodeName128,
                g.RefItemID,
                ISNULL(i.CodeName128, '') AS ItemCodeName,
                ISNULL(i.NameStrID128, '') AS NameStrID128,
                CAST(g.SelectRatio AS float) AS SelectRatio,
                g.RefMagicGroupID
            FROM [{shd}].dbo._RefDropItemGroup g
            LEFT JOIN [{shd}].dbo._RefObjCommon i ON g.RefItemID = i.ID
            WHERE g.RefItemGroupID = ?
            ORDER BY g.SelectRatio DESC, g.RefItemID ASC
            """,
            [(int(group_id), AD_INTEGER, None)],
        )
        for r in rows:
            sid = str(r.get("NameStrID128") or "").strip()
            r["ItemName"] = names.get(sid) or str(r.get("ItemCodeName") or f"Item#{r['RefItemID']}")
        return rows

    def upsert_monster_direct_drop(
        self,
        monster_id: int,
        ref_item_id: int,
        drop_percent: float,
        min_amt: int,
        max_amt: int,
        opt_level: int = 0,
        drop_group_type: int = 0,
    ) -> None:
        """Add or update an item drop entry in _RefMonster_AssignedItemDrop for a specific monster."""
        shd = self.db.config.db_shard
        ratio = max(0.0, min(1.0, float(drop_percent) / 100.0))
        mn = max(1, min(255, int(min_amt)))
        mx = max(mn, min(255, int(max_amt)))
        opt = max(0, min(255, int(opt_level)))
        grp = max(0, min(255, int(drop_group_type)))

        sql = f"""
        IF EXISTS (
            SELECT 1 FROM [{shd}].dbo._RefMonster_AssignedItemDrop
            WHERE RefMonsterID = ? AND RefItemID = ?
        )
            UPDATE [{shd}].dbo._RefMonster_AssignedItemDrop
            SET DropGroupType = ?,
                OptLevel = ?,
                DropAmountMin = ?,
                DropAmountMax = ?,
                DropRatio = CAST(? AS real)
            WHERE RefMonsterID = ? AND RefItemID = ?;
        ELSE
            INSERT INTO [{shd}].dbo._RefMonster_AssignedItemDrop (
                RefMonsterID, RefItemID, DropGroupType, OptLevel,
                DropAmountMin, DropAmountMax, DropRatio,
                RefMagicOptionID1, CustomValue1,
                RefMagicOptionID2, CustomValue2,
                RefMagicOptionID3, CustomValue3,
                RefMagicOptionID4, CustomValue4,
                RefMagicOptionID5, CustomValue5,
                RefMagicOptionID6, CustomValue6,
                RefMagicOptionID7, CustomValue7,
                RefMagicOptionID8, CustomValue8,
                RefMagicOptionID9, CustomValue9,
                RentCodeName
            )
            VALUES (
                ?, ?, ?, ?,
                ?, ?, CAST(? AS real),
                NULL, 0,
                NULL, 0,
                NULL, 0,
                NULL, 0,
                NULL, 0,
                NULL, 0,
                NULL, 0,
                NULL, 0,
                NULL, 0,
                'xxx'
            );
        """
        self.db.execute(
            shd,
            sql,
            [
                (int(monster_id), AD_INTEGER, None),
                (int(ref_item_id), AD_INTEGER, None),
                (grp, AD_TINYINT, None),
                (opt, AD_TINYINT, None),
                (mn, AD_TINYINT, None),
                (mx, AD_TINYINT, None),
                (ratio, AD_DOUBLE, None),
                (int(monster_id), AD_INTEGER, None),
                (int(ref_item_id), AD_INTEGER, None),
                (int(monster_id), AD_INTEGER, None),
                (int(ref_item_id), AD_INTEGER, None),
                (grp, AD_TINYINT, None),
                (opt, AD_TINYINT, None),
                (mn, AD_TINYINT, None),
                (mx, AD_TINYINT, None),
                (ratio, AD_DOUBLE, None),
            ],
        )

    def delete_monster_direct_drop(self, monster_id: int, ref_item_id: int) -> None:
        """Delete a direct drop item from _RefMonster_AssignedItemDrop."""
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"DELETE FROM [{shd}].dbo._RefMonster_AssignedItemDrop WHERE RefMonsterID = ? AND RefItemID = ?",
            [(int(monster_id), AD_INTEGER, None), (int(ref_item_id), AD_INTEGER, None)],
        )

    def update_monster_rnd_drop(
        self,
        monster_id: int,
        group_id: int,
        service: int,
        drop_percent: float,
        min_amt: int,
        max_amt: int,
        overlap: int,
    ) -> None:
        """Update an assigned random drop group's rate, amount, overlap, and active service."""
        shd = self.db.config.db_shard
        ratio = max(0.0, min(1.0, float(drop_percent) / 100.0))
        mn = max(1, min(255, int(min_amt)))
        mx = max(mn, min(255, int(max_amt)))
        self.db.execute(
            shd,
            f"""
            UPDATE [{shd}].dbo._RefMonster_AssignedItemRndDrop
            SET Service = ?,
                Overlap = ?,
                DropAmountMin = ?,
                DropAmountMax = ?,
                DropRatio = CAST(? AS real)
            WHERE RefMonsterID = ? AND RefItemGroupID = ?
            """,
            [
                (1 if service else 0, AD_TINYINT, None),
                (1 if overlap else 0, AD_TINYINT, None),
                (mn, AD_TINYINT, None),
                (mx, AD_TINYINT, None),
                (ratio, AD_DOUBLE, None),
                (int(monster_id), AD_INTEGER, None),
                (int(group_id), AD_INTEGER, None),
            ],
        )

    def update_drop_group_item_ratio(
        self, group_id: int, ref_item_id: int, service: int, select_percent: float
    ) -> None:
        """Update an item's SelectRatio inside _RefDropItemGroup."""
        shd = self.db.config.db_shard
        ratio = max(0.0, min(1.0, float(select_percent) / 100.0))
        self.db.execute(
            shd,
            f"""
            UPDATE [{shd}].dbo._RefDropItemGroup
            SET Service = ?,
                SelectRatio = CAST(? AS real)
            WHERE RefItemGroupID = ? AND RefItemID = ?
            """,
            [
                (1 if service else 0, AD_TINYINT, None),
                (ratio, AD_DOUBLE, None),
                (int(group_id), AD_INTEGER, None),
                (int(ref_item_id), AD_INTEGER, None),
            ],
        )

    # ------------------------------------------------------------------
    # NPC Cloner, NPC Chat Editor, Shop Goods & Media.pk2 Sync
    # ------------------------------------------------------------------
    def _media_textdata_dir(self) -> Path:
        return Path(self.db.config.server_dir) / "Media" / "server_dep" / "silkroad" / "textdata"

    def _smc_textdata_dir(self) -> Path:
        return Path(self.db.config.textdata_dir)

    def _media_pk2_path(self) -> Path:
        return Path(self.db.config.server_dir).parent.parent / "VSRO_Client" / "VSRO_Client" / "Media.pk2"

    def _read_utf16_lines(self, path: Path) -> tuple[list[str], str]:
        if not path.is_file():
            return [], "\r\n"
        raw = path.read_bytes()
        text = raw.decode("utf-16")
        nl = "\r\n" if "\r\n" in text else "\n"
        return text.splitlines(), nl

    def _write_utf16_lines(self, path: Path, lines: list[str], nl: str) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        out = nl.join(lines) + nl
        path.write_bytes(out.encode("utf-16"))

    def _load_textquest_map(self) -> dict[str, str]:
        """Load SN_ -> English speech string from Media/SMC TextQuest_Speech&Name.txt."""
        mapping: dict[str, str] = {}
        candidates = [
            self._smc_textdata_dir() / "TextQuest_Speech&Name.txt",
            self._media_textdata_dir() / "textquest_speech&name.txt",
        ]
        for p in candidates:
            if not p.is_file():
                continue
            lines, _ = self._read_utf16_lines(p)
            for line in lines:
                if not line or line.startswith("//"):
                    continue
                cols = line.split("\t")
                if len(cols) > 8 and cols[1].strip():
                    eng = cols[8].strip()
                    if eng and eng != "0":
                        mapping[cols[1].strip()] = eng
            if mapping:
                break
        return mapping

    def _load_npcchat_rows(self) -> list[dict[str, Any]]:
        """Load npcchat.txt entries enriched with English BS/PS dialogue."""
        p = self._media_textdata_dir() / "npcchat.txt"
        if not p.is_file():
            p = self._smc_textdata_dir() / "npcchat.txt"
        if not p.is_file():
            return []
        lines, _ = self._read_utf16_lines(p)
        speech_map = self._load_textquest_map()
        rows: list[dict[str, Any]] = []
        for line in lines:
            if not line.strip() or line.startswith("//"):
                continue
            cols = line.split("\t")
            if len(cols) < 4:
                continue
            svc = int(cols[0].strip() or 0) if cols[0].strip().isdigit() else 1
            owner = cols[1].strip()
            bs_key = cols[2].strip()
            ps_key = cols[3].strip()
            rows.append(
                {
                    "Service": svc,
                    "OwnerCodeName": owner,
                    "BSKey": bs_key,
                    "PSKey": ps_key,
                    "BSText": speech_map.get(bs_key, ""),
                    "PSText": speech_map.get(ps_key, ""),
                }
            )
        return rows

    def _upsert_localized_text(
        self, path: Path, key: str, english_text: str, total_cols: int, zero_fill: bool
    ) -> None:
        """Update col 8 (English) for key in a UTF-16LE BOM textdata file, or append a new row."""
        lines, nl = self._read_utf16_lines(path)
        clean_val = english_text.replace("\t", " ").replace("\r", " ").replace("\n", " ").strip()
        for idx, line in enumerate(lines):
            if not line or line.startswith("//"):
                continue
            cols = line.split("\t")
            if len(cols) > 1 and cols[1].strip() == key:
                while len(cols) <= 8:
                    cols.append("0" if zero_fill else "")
                cols[0] = "1"
                cols[8] = clean_val
                lines[idx] = "\t".join(cols)
                self._write_utf16_lines(path, lines, nl)
                return

        fill = "0" if zero_fill else ""
        new_cols = [fill] * total_cols
        new_cols[0] = "1"
        new_cols[1] = key
        new_cols[2] = clean_val
        new_cols[8] = clean_val
        if total_cols > 14 and not zero_fill:
            new_cols[14] = clean_val
        lines.append("\t".join(new_cols))
        self._write_utf16_lines(path, lines, nl)

    def _upsert_npcchat_file(
        self, path: Path, owner_code: str, bs_key: str, ps_key: str, service: int
    ) -> None:
        lines, nl = self._read_utf16_lines(path)
        svc_str = "1" if int(service) else "0"
        new_line = f"{svc_str}\t{owner_code}\t{bs_key}\t{ps_key}"
        for idx, line in enumerate(lines):
            if not line.strip() or line.startswith("//"):
                continue
            cols = line.split("\t")
            if len(cols) >= 2 and cols[1].strip() == owner_code:
                lines[idx] = new_line
                self._write_utf16_lines(path, lines, nl)
                return
        lines.append(new_line)
        self._write_utf16_lines(path, lines, nl)

    def _append_npcpos(self, obj_id: int, region_id: int, x: float, y: float, z: float) -> None:
        p = self._media_textdata_dir() / "npcpos.txt"
        if not p.is_file():
            return
        lines, nl = self._read_utf16_lines(p)
        new_line = f"{obj_id}\t{region_id}\t{x:.5f}\t{y:.5f}\t{z:.5f}"
        for idx, line in enumerate(lines):
            cols = line.split("\t")
            if cols and cols[0].strip() == str(obj_id):
                lines[idx] = new_line
                self._write_utf16_lines(p, lines, nl)
                return
        lines.append(new_line)
        self._write_utf16_lines(p, lines, nl)

    def list_npcs(self, search: str = "", category: str = "all") -> list[dict[str, Any]]:
        """List all NPCs (TypeID3=2) and Teleport Gates (TypeID1=4,TypeID2=1,TypeID3=1) with chat & links."""
        shd = self.db.config.db_shard
        sql = f"""
        SELECT
            c.ID,
            c.Service,
            c.CodeName128,
            ISNULL(c.ObjName128, '') AS ObjName128,
            ISNULL(c.NameStrID128, '') AS NameStrID128,
            c.TypeID1, c.TypeID2, c.TypeID3, c.TypeID4,
            c.Link,
            ISNULL(c.AssocFileObj128, '') AS AssocFileObj128,
            ISNULL(sg.ShopGroupCount, 0) AS ShopCount,
            ISNULL(tp.TeleID, 0) AS TeleID,
            ISNULL(tp.TeleCode, '') AS TeleCodeName,
            CASE WHEN c.TypeID1 = 4 THEN c.RegionID ELSE ISNULL(ns.nRegionDBID, 0) END AS SpawnRegionID,
            CASE WHEN c.TypeID1 = 4 THEN CAST(c.OffsetX AS float) ELSE CAST(ISNULL(ns.fLocalPosX, 0) AS float) END AS SpawnX,
            CASE WHEN c.TypeID1 = 4 THEN CAST(c.OffsetY AS float) ELSE CAST(ISNULL(ns.fLocalPosY, 0) AS float) END AS SpawnY,
            CASE WHEN c.TypeID1 = 4 THEN CAST(c.OffsetZ AS float) ELSE CAST(ISNULL(ns.fLocalPosZ, 0) AS float) END AS SpawnZ,
            ISNULL(r.AreaName, '') AS AreaName
        FROM [{shd}].dbo._RefObjCommon c
        LEFT JOIN (
            SELECT RefNPCCodeName, COUNT(*) AS ShopGroupCount
            FROM [{shd}].dbo._RefShopGroup
            WHERE Service = 1
            GROUP BY RefNPCCodeName
        ) sg ON c.CodeName128 COLLATE DATABASE_DEFAULT = sg.RefNPCCodeName COLLATE DATABASE_DEFAULT
        LEFT JOIN (
            SELECT AssocRefObjID, MIN(ID) AS TeleID, MIN(CodeName128) AS TeleCode
            FROM [{shd}].dbo._RefTeleport
            WHERE Service = 1
            GROUP BY AssocRefObjID
        ) tp ON c.ID = tp.AssocRefObjID
        OUTER APPLY (
            SELECT TOP 1 n.nRegionDBID, n.fLocalPosX, n.fLocalPosY, n.fLocalPosZ
            FROM [{shd}].dbo.Tab_RefTactics t
            JOIN [{shd}].dbo.Tab_RefNest n ON t.dwTacticsID = n.dwTacticsID
            WHERE t.dwObjID = c.ID
            ORDER BY n.dwNestID ASC
        ) ns
        LEFT JOIN [{shd}].dbo._RefRegion r
            ON r.wRegionID = (CASE WHEN c.TypeID1 = 4 THEN c.RegionID ELSE ISNULL(ns.nRegionDBID, 0) END)
        WHERE (c.TypeID1 = 1 AND c.TypeID2 = 2 AND c.TypeID3 = 2)
           OR (c.TypeID1 = 4 AND c.TypeID2 = 1 AND c.TypeID3 = 1)
        ORDER BY c.ID ASC
        """
        rows = self.db.query(shd, sql)
        names = self.db.get_item_names()
        chats = {c["OwnerCodeName"]: c for c in self._load_npcchat_rows()}
        q = search.strip().lower()
        out: list[dict[str, Any]] = []
        for r in rows:
            has_shop = int(r.get("ShopCount") or 0) > 0
            has_tele = int(r.get("TeleID") or 0) > 0 or int(r["TypeID1"]) == 4
            if category == "shop" and not has_shop:
                continue
            if category == "teleport" and not has_tele:
                continue
            if category == "other" and (has_shop or has_tele):
                continue

            sid = str(r.get("NameStrID128") or "").strip()
            disp = names.get(sid) or str(r.get("ObjName128") or "") or str(r["CodeName128"])
            if disp.startswith("?") or not disp.strip():
                disp = str(r["CodeName128"])
            r["DisplayName"] = disp

            kind_parts = []
            if has_tele:
                kind_parts.append("Teleport")
            if has_shop:
                kind_parts.append("Shop")
            if not kind_parts:
                kind_parts.append("NPC / Event")
            r["NpcKind"] = " + ".join(kind_parts)

            ch = chats.get(str(r["CodeName128"]), {})
            r["ChatService"] = int(ch.get("Service", 1))
            r["BSKey"] = ch.get("BSKey", f"SN_{r['CodeName128']}_BS")
            r["PSKey"] = ch.get("PSKey", f"SN_{r['CodeName128']}_PS")
            r["BSText"] = ch.get("BSText", "")
            r["PSText"] = ch.get("PSText", "")

            if q:
                if (
                    q not in disp.lower()
                    and q not in str(r["CodeName128"]).lower()
                    and q not in str(r.get("AreaName") or "").lower()
                    and q != str(r["ID"])
                ):
                    continue
            out.append(r)
        return out

    def get_npc_details(self, obj_id: int) -> dict[str, Any]:
        """Return shop tabs, shop items, and teleport destination links for an NPC."""
        shd = self.db.config.db_shard
        names = self.db.get_item_names()
        obj_rows = self.db.query(
            shd, f"SELECT * FROM [{shd}].dbo._RefObjCommon WHERE ID = ?", [(int(obj_id), AD_INTEGER, None)]
        )
        if not obj_rows:
            return {"shop_tabs": [], "shop_goods": [], "tele_links": []}
        code = str(obj_rows[0]["CodeName128"])

        shop_tabs = self.db.query(
            shd,
            f"""
            SELECT DISTINCT
                sg.CodeName128 AS ShopGroupCode,
                sh.CodeName128 AS ShopCode,
                st.CodeName128 AS TabCode,
                ISNULL(st.StrID128_Tab, '') AS TabStrID
            FROM [{shd}].dbo._RefShopGroup sg
            JOIN [{shd}].dbo._RefMappingShopGroup msg ON sg.CodeName128 COLLATE DATABASE_DEFAULT = msg.RefShopGroupCodeName COLLATE DATABASE_DEFAULT
            JOIN [{shd}].dbo._RefShop sh ON msg.RefShopCodeName COLLATE DATABASE_DEFAULT = sh.CodeName128 COLLATE DATABASE_DEFAULT
            JOIN [{shd}].dbo._RefMappingShopWithTab mwt ON sh.CodeName128 COLLATE DATABASE_DEFAULT = mwt.RefShopCodeName COLLATE DATABASE_DEFAULT
            JOIN [{shd}].dbo._RefShopTab st ON mwt.RefTabGroupCodeName COLLATE DATABASE_DEFAULT = st.RefTabGroupCodeName COLLATE DATABASE_DEFAULT
            WHERE sg.RefNPCCodeName = ? AND sg.Service = 1 AND st.Service = 1
            ORDER BY st.CodeName128 ASC
            """,
            [(code, AD_VARCHAR, 128)],
        )
        for t in shop_tabs:
            t["TabName"] = names.get(str(t["TabStrID"]), str(t["TabCode"]))

        shop_goods = self.db.query(
            shd,
            f"""
            SELECT
                g.RefTabCodeName,
                g.SlotIndex,
                g.RefPackageItemCodeName,
                ISNULL(sc.RefItemCodeName, '') AS RefItemCodeName,
                ISNULL(ic.ID, 0) AS RefItemID,
                ISNULL(ic.NameStrID128, '') AS NameStrID128,
                ISNULL(sc.OptLevel, 0) AS OptLevel,
                ISNULL(sc.Data, 1) AS Data,
                ISNULL(pp.Cost, 0) AS GoldCost
            FROM [{shd}].dbo._RefShopGroup sg
            JOIN [{shd}].dbo._RefMappingShopGroup msg ON sg.CodeName128 COLLATE DATABASE_DEFAULT = msg.RefShopGroupCodeName COLLATE DATABASE_DEFAULT
            JOIN [{shd}].dbo._RefMappingShopWithTab mwt ON msg.RefShopCodeName COLLATE DATABASE_DEFAULT = mwt.RefShopCodeName COLLATE DATABASE_DEFAULT
            JOIN [{shd}].dbo._RefShopTab st ON mwt.RefTabGroupCodeName COLLATE DATABASE_DEFAULT = st.RefTabGroupCodeName COLLATE DATABASE_DEFAULT
            JOIN [{shd}].dbo._RefShopGoods g ON st.CodeName128 COLLATE DATABASE_DEFAULT = g.RefTabCodeName COLLATE DATABASE_DEFAULT
            LEFT JOIN [{shd}].dbo._RefScrapOfPackageItem sc ON g.RefPackageItemCodeName COLLATE DATABASE_DEFAULT = sc.RefPackageItemCodeName COLLATE DATABASE_DEFAULT AND sc.Service = 1
            LEFT JOIN [{shd}].dbo._RefObjCommon ic ON sc.RefItemCodeName COLLATE DATABASE_DEFAULT = ic.CodeName128 COLLATE DATABASE_DEFAULT
            LEFT JOIN [{shd}].dbo._RefPricePolicyOfItem pp ON g.RefPackageItemCodeName COLLATE DATABASE_DEFAULT = pp.RefPackageItemCodeName COLLATE DATABASE_DEFAULT AND pp.PaymentDevice = 1 AND pp.Service = 1
            WHERE sg.RefNPCCodeName = ? AND g.Service = 1
            ORDER BY st.CodeName128 ASC, g.SlotIndex ASC
            """,
            [(code, AD_VARCHAR, 128)],
        )
        for item in shop_goods:
            sid = str(item.get("NameStrID128") or "").strip()
            item["ItemName"] = names.get(sid) or str(item.get("RefItemCodeName") or item["RefPackageItemCodeName"])

        tele_links = self.db.query(
            shd,
            f"""
            SELECT
                l.Service,
                l.OwnerTeleport,
                l.TargetTeleport,
                ISNULL(t2.CodeName128, '') AS TargetCodeName,
                ISNULL(t2.ZoneName128, '') AS TargetZoneStrID,
                l.Fee,
                l.Restrict1, l.Data1_1, l.Data1_2
            FROM [{shd}].dbo._RefTeleport t1
            JOIN [{shd}].dbo._RefTeleLink l ON t1.ID = l.OwnerTeleport
            LEFT JOIN [{shd}].dbo._RefTeleport t2 ON l.TargetTeleport = t2.ID
            WHERE t1.AssocRefObjID = ? AND t1.Service = 1
            ORDER BY l.TargetTeleport ASC
            """,
            [(int(obj_id), AD_INTEGER, None)],
        )
        for tl in tele_links:
            zsid = str(tl.get("TargetZoneStrID") or "").strip()
            tl["TargetName"] = names.get(zsid) or str(tl.get("TargetCodeName") or f"Tele#{tl['TargetTeleport']}")

        return {"shop_tabs": shop_tabs, "shop_goods": shop_goods, "tele_links": tele_links}

    def list_npc_chats(self, search: str = "") -> list[dict[str, Any]]:
        """List all npcchat.txt entries with resolved display names and English speech text."""
        rows = self._load_npcchat_rows()
        names = self.db.get_item_names()
        shd = self.db.config.db_shard
        db_map = {
            str(r["CodeName128"]): r
            for r in self.db.query(
                shd,
                f"""
                SELECT ID, CodeName128, ISNULL(NameStrID128, '') AS NameStrID128, ISNULL(ObjName128, '') AS ObjName128
                FROM [{shd}].dbo._RefObjCommon
                WHERE (TypeID1 = 1 AND TypeID2 = 2 AND TypeID3 = 2) OR (TypeID1 = 4 AND TypeID2 = 1 AND TypeID3 = 1)
                """,
            )
        }
        q = search.strip().lower()
        out: list[dict[str, Any]] = []
        for r in rows:
            owner = r["OwnerCodeName"]
            info = db_map.get(owner, {})
            sid = str(info.get("NameStrID128") or f"SN_{owner}").strip()
            disp = names.get(sid) or str(info.get("ObjName128") or "") or owner
            if disp.startswith("?"):
                disp = owner
            r["ObjID"] = int(info.get("ID") or 0)
            r["NameStrID128"] = sid
            r["DisplayName"] = disp
            if q:
                if (
                    q not in owner.lower()
                    and q not in disp.lower()
                    and q not in r["BSText"].lower()
                    and q not in r["PSText"].lower()
                ):
                    continue
            out.append(r)
        return out

    def save_npc_chat(
        self,
        owner_code: str,
        display_name: str,
        bs_text: str,
        ps_text: str,
        service: int = 1,
        bs_key: str = "",
        ps_key: str = "",
        name_str_id: str = "",
    ) -> None:
        """Save NPC display name and BS/PS dialogue across SQL, Media textdata, and SMC SR_GameRefData."""
        code = owner_code.strip()
        if not code:
            raise ValueError("Owner NPC CodeName128 is required.")
        bs_k = bs_key.strip() or f"SN_{code}_BS"
        ps_k = ps_key.strip() or f"SN_{code}_PS"
        nm_k = name_str_id.strip() or f"SN_{code}"

        media_td = self._media_textdata_dir()
        smc_td = self._smc_textdata_dir()

        # 1. npcchat.txt (Media + SMC)
        self._upsert_npcchat_file(media_td / "npcchat.txt", code, bs_k, ps_k, service)
        if smc_td.is_dir():
            self._upsert_npcchat_file(smc_td / "npcchat.txt", code, bs_k, ps_k, service)

        # 2. TextQuest_Speech&Name.txt (Media 15 cols, SMC 17 cols)
        for text_key, txt in ((bs_k, bs_text), (ps_k, ps_text)):
            if (media_td / "textquest_speech&name.txt").is_file():
                self._upsert_localized_text(
                    media_td / "textquest_speech&name.txt", text_key, txt, total_cols=15, zero_fill=False
                )
            if (smc_td / "TextQuest_Speech&Name.txt").is_file():
                self._upsert_localized_text(
                    smc_td / "TextQuest_Speech&Name.txt", text_key, txt, total_cols=17, zero_fill=True
                )

        # 3. Display Name in TextData_Object + SQL _RefObjCommon.ObjName128
        if display_name.strip():
            if (media_td / "textdata_object.txt").is_file():
                self._upsert_localized_text(
                    media_td / "textdata_object.txt", nm_k, display_name.strip(), total_cols=15, zero_fill=False
                )
            if (smc_td / "TextData_Object.txt").is_file():
                self._upsert_localized_text(
                    smc_td / "TextData_Object.txt", nm_k, display_name.strip(), total_cols=17, zero_fill=True
                )
            shd = self.db.config.db_shard
            self.db.execute(
                shd,
                f"UPDATE [{shd}].dbo._RefObjCommon SET ObjName128 = ?, NameStrID128 = ? WHERE CodeName128 = ?",
                [
                    (display_name.strip()[:128], AD_VARCHAR, 128),
                    (nm_k[:128], AD_VARCHAR, 128),
                    (code[:128], AD_VARCHAR, 128),
                ],
            )
            self.db._item_names = None

    def clone_npc(
        self,
        source_obj_id: int,
        new_codename: str,
        new_display_name: str,
        region_id: int,
        pos_x: float,
        pos_y: float,
        pos_z: float,
        direction: int = 0,
        bs_text: str = "",
        ps_text: str = "",
        clone_shop: bool = True,
        independent_shop: bool = True,
        clone_teleport: bool = True,
        add_reverse_telelink: bool = True,
    ) -> dict[str, Any]:
        """Clone an existing NPC (Potion/Shop, Teleport, or Event/Buff NPC) into SQL + textdata."""
        new_code = new_codename.strip().upper()
        if not re.fullmatch(r"[A-Z0-9_]{3,64}", new_code):
            raise ValueError("New CodeName128 must be 3-64 characters (A-Z, 0-9, underscore).")
        disp = new_display_name.strip()
        if not disp:
            raise ValueError("Display Name cannot be empty.")

        shd = self.db.config.db_shard
        exists = self.db.query(
            shd,
            f"SELECT ID FROM [{shd}].dbo._RefObjCommon WHERE CodeName128 = ?",
            [(new_code, AD_VARCHAR, 128)],
        )
        if exists:
            raise ValueError(f"CodeName128 '{new_code}' already exists in _RefObjCommon (ID {exists[0]['ID']}).")

        src_rows = self.db.query(
            shd,
            f"SELECT * FROM [{shd}].dbo._RefObjCommon WHERE ID = ?",
            [(int(source_obj_id), AD_INTEGER, None)],
        )
        if not src_rows:
            raise ValueError(f"Source NPC ID {source_obj_id} not found.")
        src = src_rows[0]
        src_code = str(src["CodeName128"])
        t1 = int(src["TypeID1"])
        new_name_str = f"SN_{new_code}"

        # 1. Clone _RefObjChar if TypeID1 == 1, or reuse Link if TypeID1 == 4 (_RefObjStruct)
        if t1 == 1:
            char_cols_rows = self.db.query(
                shd,
                "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = '_RefObjChar' AND COLUMN_NAME <> 'ID' ORDER BY ORDINAL_POSITION",
            )
            col_list = ", ".join(f"[{r['COLUMN_NAME']}]" for r in char_cols_rows)
            res = self.db.query(
                shd,
                f"""
                SET NOCOUNT ON;
                INSERT INTO [{shd}].dbo._RefObjChar ({col_list})
                SELECT {col_list} FROM [{shd}].dbo._RefObjChar WHERE ID = ?;
                SELECT CAST(SCOPE_IDENTITY() AS int) AS NewLink;
                """,
                [(int(src["Link"]), AD_INTEGER, None)],
            )
            new_link = int(res[0]["NewLink"])
        else:
            new_link = int(src["Link"])

        # 2. Clone _RefObjCommon
        common_cols_rows = self.db.query(
            shd,
            "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = '_RefObjCommon' AND COLUMN_NAME <> 'ID' ORDER BY ORDINAL_POSITION",
        )
        skip = {
            "Service", "CodeName128", "ObjName128", "OrgObjCodeName128",
            "NameStrID128", "Link", "RegionID", "Dir", "OffsetX", "OffsetY", "OffsetZ",
        }
        other_cols = [r["COLUMN_NAME"] for r in common_cols_rows if r["COLUMN_NAME"] not in skip]
        all_insert_cols = (
            ["Service", "CodeName128", "ObjName128", "OrgObjCodeName128", "NameStrID128", "Link",
             "RegionID", "Dir", "OffsetX", "OffsetY", "OffsetZ"]
            + other_cols
        )
        insert_col_sql = ", ".join(f"[{c}]" for c in all_insert_cols)
        select_other_sql = ", ".join(f"[{c}]" for c in other_cols)

        reg_val = int(region_id) if t1 == 4 else int(src.get("RegionID") or 0)
        dir_val = int(direction) if t1 == 4 else int(src.get("Dir") or 0)
        ox = int(round(pos_x)) if t1 == 4 else int(src.get("OffsetX") or 0)
        oy = int(round(pos_y)) if t1 == 4 else int(src.get("OffsetY") or 0)
        oz = int(round(pos_z)) if t1 == 4 else int(src.get("OffsetZ") or 0)

        res_obj = self.db.query(
            shd,
            f"""
            SET NOCOUNT ON;
            INSERT INTO [{shd}].dbo._RefObjCommon ({insert_col_sql})
            SELECT 1, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, {select_other_sql}
            FROM [{shd}].dbo._RefObjCommon WHERE ID = ?;
            SELECT CAST(SCOPE_IDENTITY() AS int) AS NewObjID;
            """,
            [
                (new_code, AD_VARCHAR, 128),
                (disp[:128], AD_VARCHAR, 128),
                (src_code, AD_VARCHAR, 128),
                (new_name_str, AD_VARCHAR, 128),
                (new_link, AD_INTEGER, None),
                (reg_val, AD_INTEGER, None),
                (dir_val, AD_INTEGER, None),
                (ox, AD_INTEGER, None),
                (oy, AD_INTEGER, None),
                (oz, AD_INTEGER, None),
                (int(source_obj_id), AD_INTEGER, None),
            ],
        )
        new_obj_id = int(res_obj[0]["NewObjID"])

        # 3. Spawn in Tab_RefTactics + Tab_RefNest + npcpos.txt (TypeID1 == 1)
        new_tactics_id = 0
        if t1 == 1:
            t_max = self.db.query(shd, f"SELECT ISNULL(MAX(dwTacticsID), 1000) AS M FROM [{shd}].dbo.Tab_RefTactics")
            new_tactics_id = int(t_max[0]["M"]) + 1
            src_tact = self.db.query(
                shd,
                f"SELECT TOP 1 dwTacticsID FROM [{shd}].dbo.Tab_RefTactics WHERE dwObjID = ? ORDER BY dwTacticsID ASC",
                [(int(source_obj_id), AD_INTEGER, None)],
            )
            template_tact = int(src_tact[0]["dwTacticsID"]) if src_tact else 1001
            tact_cols_rows = self.db.query(
                shd,
                "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Tab_RefTactics' AND COLUMN_NAME NOT IN ('dwTacticsID','dwObjID','szDescString128') ORDER BY ORDINAL_POSITION",
            )
            tact_other = ", ".join(f"[{r['COLUMN_NAME']}]" for r in tact_cols_rows)
            self.db.execute(
                shd,
                f"""
                INSERT INTO [{shd}].dbo.Tab_RefTactics (dwTacticsID, dwObjID, szDescString128, {tact_other})
                SELECT ?, ?, ?, {tact_other}
                FROM [{shd}].dbo.Tab_RefTactics WHERE dwTacticsID = ?
                """,
                [
                    (new_tactics_id, AD_INTEGER, None),
                    (new_obj_id, AD_INTEGER, None),
                    (f"{new_code} Tactics"[:128], AD_VARCHAR, 128),
                    (template_tact, AD_INTEGER, None),
                ],
            )
            hive_rows = self.db.query(
                shd,
                f"SELECT TOP 1 dwHiveID FROM [{shd}].dbo.Tab_RefNest WHERE nRegionDBID = ? ORDER BY dwNestID ASC",
                [(int(region_id), AD_INTEGER, None)],
            )
            hive_id = int(hive_rows[0]["dwHiveID"]) if hive_rows else 2
            self.db.execute(
                shd,
                f"""
                INSERT INTO [{shd}].dbo.Tab_RefNest (
                    dwHiveID, dwTacticsID, nRegionDBID, fLocalPosX, fLocalPosY, fLocalPosZ,
                    wInitialDir, nRadius, nGenerateRadius, nChampionGenPercentage,
                    dwDelayTimeMin, dwDelayTimeMax, dwMaxTotalCount, btFlag, btRespawn, btType
                )
                VALUES (?, ?, ?, CAST(? AS real), CAST(? AS real), CAST(? AS real), ?, 0, 0, 0, 0, 0, 1, 0, 1, 0)
                """,
                [
                    (hive_id, AD_INTEGER, None),
                    (new_tactics_id, AD_INTEGER, None),
                    (int(region_id), AD_INTEGER, None),
                    (float(pos_x), AD_DOUBLE, None),
                    (float(pos_y), AD_DOUBLE, None),
                    (float(pos_z), AD_DOUBLE, None),
                    (int(direction), AD_INTEGER, None),
                ],
            )
            self._append_npcpos(new_obj_id, int(region_id), float(pos_x), float(pos_y), float(pos_z))

        # 4. Clone Shop (if source has _RefShopGroup)
        cloned_shop_code = ""
        if clone_shop:
            sg_rows = self.db.query(
                shd,
                f"""
                SELECT TOP 1 sg.CodeName128 AS ShopGroupCode, msg.RefShopCodeName
                FROM [{shd}].dbo._RefShopGroup sg
                JOIN [{shd}].dbo._RefMappingShopGroup msg ON sg.CodeName128 COLLATE DATABASE_DEFAULT = msg.RefShopGroupCodeName COLLATE DATABASE_DEFAULT
                WHERE sg.RefNPCCodeName = ? AND sg.Service = 1
                """,
                [(src_code, AD_VARCHAR, 128)],
            )
            if sg_rows:
                src_shop_code = str(sg_rows[0]["RefShopCodeName"])
                new_group_code = f"GROUP_STORE_{new_code}"
                if independent_shop:
                    new_shop_code = f"STORE_{new_code}"
                    new_tab_group = f"STORE_{new_code}_GROUP1"
                    self.db.execute(
                        shd,
                        f"INSERT INTO [{shd}].dbo._RefShop (Service, Country, CodeName128, Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128) VALUES (1, 15, ?, -1, 'xxx', -1, 'xxx', -1, 'xxx', -1, 'xxx')",
                        [(new_shop_code, AD_VARCHAR, 128)],
                    )
                    self.db.execute(
                        shd,
                        f"INSERT INTO [{shd}].dbo._RefShopGroup (Service, Country, CodeName128, RefNPCCodeName, Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128) VALUES (1, 15, ?, ?, -1, 'xxx', -1, 'xxx', -1, 'xxx', -1, 'xxx')",
                        [(new_group_code, AD_VARCHAR, 128), (new_code, AD_VARCHAR, 128)],
                    )
                    self.db.execute(
                        shd,
                        f"INSERT INTO [{shd}].dbo._RefMappingShopGroup (Service, Country, RefShopGroupCodeName, RefShopCodeName) VALUES (1, 15, ?, ?)",
                        [(new_group_code, AD_VARCHAR, 128), (new_shop_code, AD_VARCHAR, 128)],
                    )
                    src_tg = self.db.query(
                        shd,
                        f"""
                        SELECT TOP 1 tg.StrID128_Group
                        FROM [{shd}].dbo._RefMappingShopWithTab m
                        JOIN [{shd}].dbo._RefShopTabGroup tg ON m.RefTabGroupCodeName COLLATE DATABASE_DEFAULT = tg.CodeName128 COLLATE DATABASE_DEFAULT
                        WHERE m.RefShopCodeName = ? AND m.Service = 1
                        """,
                        [(src_shop_code, AD_VARCHAR, 128)],
                    )
                    str_id_grp = str(src_tg[0]["StrID128_Group"]) if src_tg else "UIIT_STT_SILKMALL_CONSUMPTION"
                    self.db.execute(
                        shd,
                        f"INSERT INTO [{shd}].dbo._RefShopTabGroup (Service, Country, CodeName128, StrID128_Group) VALUES (1, 15, ?, ?)",
                        [(new_tab_group, AD_VARCHAR, 128), (str_id_grp, AD_VARCHAR, 128)],
                    )
                    self.db.execute(
                        shd,
                        f"INSERT INTO [{shd}].dbo._RefMappingShopWithTab (Service, Country, RefShopCodeName, RefTabGroupCodeName) VALUES (1, 15, ?, ?)",
                        [(new_shop_code, AD_VARCHAR, 128), (new_tab_group, AD_VARCHAR, 128)],
                    )
                    src_tabs = self.db.query(
                        shd,
                        f"""
                        SELECT st.CodeName128, st.StrID128_Tab
                        FROM [{shd}].dbo._RefMappingShopWithTab m
                        JOIN [{shd}].dbo._RefShopTab st ON m.RefTabGroupCodeName COLLATE DATABASE_DEFAULT = st.RefTabGroupCodeName COLLATE DATABASE_DEFAULT
                        WHERE m.RefShopCodeName = ? AND st.Service = 1
                        ORDER BY st.ID ASC
                        """,
                        [(src_shop_code, AD_VARCHAR, 128)],
                    )
                    for idx_t, st in enumerate(src_tabs, 1):
                        new_tab_code = f"STORE_{new_code}_TAB{idx_t}"
                        self.db.execute(
                            shd,
                            f"INSERT INTO [{shd}].dbo._RefShopTab (Service, Country, CodeName128, RefTabGroupCodeName, StrID128_Tab) VALUES (1, 15, ?, ?, ?)",
                            [(new_tab_code, AD_VARCHAR, 128), (new_tab_group, AD_VARCHAR, 128), (str(st["StrID128_Tab"]), AD_VARCHAR, 128)],
                        )
                        self.db.execute(
                            shd,
                            f"""
                            INSERT INTO [{shd}].dbo._RefShopGoods (Service, Country, RefTabCodeName, RefPackageItemCodeName, SlotIndex, Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128)
                            SELECT Service, Country, ?, RefPackageItemCodeName, SlotIndex, Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                            FROM [{shd}].dbo._RefShopGoods
                            WHERE RefTabCodeName = ? AND Service = 1
                            """,
                            [(new_tab_code, AD_VARCHAR, 128), (str(st["CodeName128"]), AD_VARCHAR, 128)],
                        )
                    cloned_shop_code = new_shop_code
                else:
                    self.db.execute(
                        shd,
                        f"INSERT INTO [{shd}].dbo._RefShopGroup (Service, Country, CodeName128, RefNPCCodeName, Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128) VALUES (1, 15, ?, ?, -1, 'xxx', -1, 'xxx', -1, 'xxx', -1, 'xxx')",
                        [(new_group_code, AD_VARCHAR, 128), (new_code, AD_VARCHAR, 128)],
                    )
                    self.db.execute(
                        shd,
                        f"INSERT INTO [{shd}].dbo._RefMappingShopGroup (Service, Country, RefShopGroupCodeName, RefShopCodeName) VALUES (1, 15, ?, ?)",
                        [(new_group_code, AD_VARCHAR, 128), (src_shop_code, AD_VARCHAR, 128)],
                    )
                    cloned_shop_code = src_shop_code

        # 5. Clone Teleport (if source has _RefTeleport)
        new_tele_id = 0
        if clone_teleport:
            tp_rows = self.db.query(
                shd,
                f"SELECT TOP 1 * FROM [{shd}].dbo._RefTeleport WHERE AssocRefObjID = ? AND Service = 1",
                [(int(source_obj_id), AD_INTEGER, None)],
            )
            if tp_rows:
                stp = tp_rows[0]
                src_tele_id = int(stp["ID"])
                new_gate_code = f"GATE_{new_code}"
                res_tp = self.db.query(
                    shd,
                    f"""
                    SET NOCOUNT ON;
                    INSERT INTO [{shd}].dbo._RefTeleport (
                        Service, CodeName128, AssocRefObjCodeName128, AssocRefObjID, ZoneName128,
                        GenRegionID, GenPos_X, GenPos_Y, GenPos_Z, GenAreaRadius,
                        CanBeResurrectPos, CanGotoResurrectPos, GenWorldID, BindInteractionMask, FixedService
                    )
                    VALUES (1, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
                    SELECT CAST(SCOPE_IDENTITY() AS int) AS NewTeleID;
                    """,
                    [
                        (new_gate_code, AD_VARCHAR, 128),
                        (new_code, AD_VARCHAR, 128),
                        (new_obj_id, AD_INTEGER, None),
                        (new_name_str, AD_VARCHAR, 128),
                        (int(region_id), AD_INTEGER, None),
                        (int(round(pos_x)), AD_INTEGER, None),
                        (int(round(pos_y)), AD_INTEGER, None),
                        (int(round(pos_z)), AD_INTEGER, None),
                        (int(stp.get("GenAreaRadius") or 100), AD_INTEGER, None),
                        (int(stp.get("CanBeResurrectPos") or 0), AD_TINYINT, None),
                        (int(stp.get("CanGotoResurrectPos") or 0), AD_TINYINT, None),
                        (int(stp.get("GenWorldID") or 1), AD_INTEGER, None),
                        (int(stp.get("BindInteractionMask") or 1), AD_TINYINT, None),
                        (int(stp.get("FixedService") or 0), AD_TINYINT, None),
                    ],
                )
                new_tele_id = int(res_tp[0]["NewTeleID"])
                self.db.execute(
                    shd,
                    f"""
                    INSERT INTO [{shd}].dbo._RefTeleLink (
                        Service, OwnerTeleport, TargetTeleport, Fee, RestrictBindMethod,
                        RunTimeTeleportMethod, CheckResult,
                        Restrict1, Data1_1, Data1_2, Restrict2, Data2_1, Data2_2,
                        Restrict3, Data3_1, Data3_2, Restrict4, Data4_1, Data4_2,
                        Restrict5, Data5_1, Data5_2
                    )
                    SELECT Service, ?, TargetTeleport, Fee, RestrictBindMethod,
                           RunTimeTeleportMethod, CheckResult,
                           Restrict1, Data1_1, Data1_2, Restrict2, Data2_1, Data2_2,
                           Restrict3, Data3_1, Data3_2, Restrict4, Data4_1, Data4_2,
                           Restrict5, Data5_1, Data5_2
                    FROM [{shd}].dbo._RefTeleLink WHERE OwnerTeleport = ? AND Service = 1
                    """,
                    [(new_tele_id, AD_INTEGER, None), (src_tele_id, AD_INTEGER, None)],
                )
                if add_reverse_telelink:
                    self.db.execute(
                        shd,
                        f"""
                        IF NOT EXISTS (SELECT 1 FROM [{shd}].dbo._RefTeleLink WHERE OwnerTeleport = ? AND TargetTeleport = ?)
                            INSERT INTO [{shd}].dbo._RefTeleLink (
                                Service, OwnerTeleport, TargetTeleport, Fee, RestrictBindMethod,
                                RunTimeTeleportMethod, CheckResult,
                                Restrict1, Data1_1, Data1_2, Restrict2, Data2_1, Data2_2,
                                Restrict3, Data3_1, Data3_2, Restrict4, Data4_1, Data4_2,
                                Restrict5, Data5_1, Data5_2
                            ) VALUES (1, ?, ?, 5000, 0, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
                        """,
                        [
                            (src_tele_id, AD_INTEGER, None),
                            (new_tele_id, AD_INTEGER, None),
                            (src_tele_id, AD_INTEGER, None),
                            (new_tele_id, AD_INTEGER, None),
                        ],
                    )

        # 6. Write Display Name + Chat BS/PS strings
        self.save_npc_chat(
            owner_code=new_code,
            display_name=disp,
            bs_text=bs_text or f"Welcome to {disp}!",
            ps_text=ps_text or "Safe travels!",
            service=1,
            bs_key=f"SN_{new_code}_BS",
            ps_key=f"SN_{new_code}_PS",
            name_str_id=new_name_str,
        )

        return {
            "obj_id": new_obj_id,
            "codename": new_code,
            "display_name": disp,
            "tactics_id": new_tactics_id,
            "shop_code": cloned_shop_code,
            "tele_id": new_tele_id,
        }

    def add_item_to_shop_tab(self, tab_code: str, item_codename: str, gold_cost: int = 1000) -> str:
        """Append an item (e.g. Potion/Buff Scroll) to an NPC shop tab, creating a package if needed."""
        shd = self.db.config.db_shard
        tab = tab_code.strip()
        icode = item_codename.strip()
        ic_rows = self.db.query(
            shd,
            f"""
            SELECT c.CodeName128, ISNULL(c.NameStrID128, 'xxx') AS NameStrID128,
                   ISNULL(c.DescStrID128, 'xxx') AS DescStrID128,
                   ISNULL(c.AssocFileIcon128, 'xxx') AS AssocFileIcon128,
                   ISNULL(i.MaxStack, 1) AS MaxStack, ISNULL(i.Dur_L, 0) AS Dur_L, c.TypeID2
            FROM [{shd}].dbo._RefObjCommon c
            LEFT JOIN [{shd}].dbo._RefObjItem i ON c.Link = i.ID
            WHERE c.CodeName128 = ?
            """,
            [(icode, AD_VARCHAR, 128)],
        )
        if not ic_rows:
            raise ValueError(f"Item '{icode}' not found in _RefObjCommon.")
        ic = ic_rows[0]

        existing_pkg = self.db.query(
            shd,
            f"SELECT TOP 1 RefPackageItemCodeName FROM [{shd}].dbo._RefScrapOfPackageItem WHERE RefItemCodeName = ? AND Service = 1",
            [(icode, AD_VARCHAR, 128)],
        )
        if existing_pkg:
            pkg_code = str(existing_pkg[0]["RefPackageItemCodeName"])
        else:
            pkg_code = f"PACKAGE_{icode}"
            has_pkg = self.db.query(
                shd,
                f"SELECT ID FROM [{shd}].dbo._RefPackageItem WHERE CodeName128 = ?",
                [(pkg_code, AD_VARCHAR, 128)],
            )
            if not has_pkg:
                self.db.execute(
                    shd,
                    f"""
                    INSERT INTO [{shd}].dbo._RefPackageItem (
                        Service, Country, CodeName128, SaleTag, ExpandTerm, NameStrID, DescStrID, AssocFileIcon,
                        Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                    ) VALUES (1, 15, ?, 0, 'EXPAND_TERM_ALL', ?, ?, ?, -1, 'xxx', -1, 'xxx', -1, 'xxx', -1, 'xxx')
                    """,
                    [
                        (pkg_code, AD_VARCHAR, 128),
                        (str(ic["NameStrID128"]), AD_VARCHAR, 128),
                        (str(ic["DescStrID128"]), AD_VARCHAR, 128),
                        (str(ic["AssocFileIcon128"]), AD_VARCHAR, 128),
                    ],
                )
            has_scrap = self.db.query(
                shd,
                f"SELECT [Index] FROM [{shd}].dbo._RefScrapOfPackageItem WHERE RefPackageItemCodeName = ?",
                [(pkg_code, AD_VARCHAR, 128)],
            )
            if not has_scrap:
                data_val = max(1, int(ic["Dur_L"] or 1)) if int(ic["TypeID2"]) == 1 else max(1, int(ic["MaxStack"] or 1))
                self.db.execute(
                    shd,
                    f"""
                    INSERT INTO [{shd}].dbo._RefScrapOfPackageItem (
                        Service, Country, RefPackageItemCodeName, RefItemCodeName, OptLevel, Variance, Data,
                        MagParamNum, MagParam1, MagParam2, MagParam3, MagParam4, MagParam5, MagParam6,
                        MagParam7, MagParam8, MagParam9, MagParam10, MagParam11, MagParam12,
                        Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                    ) VALUES (1, 15, ?, ?, 0, 0, ?, 0, 0,0,0,0,0,0,0,0,0,0,0,0, -1,'xxx', -1,'xxx', -1,'xxx', -1,'xxx')
                    """,
                    [(pkg_code, AD_VARCHAR, 128), (icode, AD_VARCHAR, 128), (data_val, AD_INTEGER, None)],
                )
            has_price = self.db.query(
                shd,
                f"SELECT RefPackageItemCodeName FROM [{shd}].dbo._RefPricePolicyOfItem WHERE RefPackageItemCodeName = ? AND PaymentDevice = 1",
                [(pkg_code, AD_VARCHAR, 128)],
            )
            if not has_price:
                self.db.execute(
                    shd,
                    f"""
                    INSERT INTO [{shd}].dbo._RefPricePolicyOfItem (
                        Service, Country, RefPackageItemCodeName, PaymentDevice, PreviousCost, Cost,
                        Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                    ) VALUES (1, 15, ?, 1, 0, ?, 0,'xxx', 0,'xxx', 0,'xxx', 0,'xxx')
                    """,
                    [(pkg_code, AD_VARCHAR, 128), (max(1, int(gold_cost)), AD_INTEGER, None)],
                )

        slot_rows = self.db.query(
            shd,
            f"SELECT ISNULL(MAX(SlotIndex), -1) + 1 AS NextSlot FROM [{shd}].dbo._RefShopGoods WHERE RefTabCodeName = ?",
            [(tab, AD_VARCHAR, 128)],
        )
        next_slot = int(slot_rows[0]["NextSlot"])
        self.db.execute(
            shd,
            f"""
            INSERT INTO [{shd}].dbo._RefShopGoods (
                Service, Country, RefTabCodeName, RefPackageItemCodeName, SlotIndex,
                Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
            ) VALUES (1, 15, ?, ?, ?, -1,'xxx', -1,'xxx', -1,'xxx', -1,'xxx')
            """,
            [(tab, AD_VARCHAR, 128), (pkg_code, AD_VARCHAR, 128), (next_slot, AD_INTEGER, None)],
        )
        return pkg_code

    def _patch_files_into_pk2(
        self,
        files_to_inject: list[tuple[str, Path]],
        backup_pk2: bool = False,
    ) -> list[str]:
        """Inject (pk2_rel_path_filename, disk_path) pairs into Media.pk2 via SR_Db2Media's Pk2Stream."""
        root_dir = Path(self.db.config.server_dir).parent.parent
        sr_db2media_exe = root_dir / "SR_Db2Media-1.0.2.0.bin" / "SR_Db2Media.exe"
        pk2_path = self._media_pk2_path()
        if not sr_db2media_exe.is_file():
            raise FileNotFoundError(f"SR_Db2Media.exe not found at {sr_db2media_exe}")
        if not pk2_path.is_file():
            raise FileNotFoundError(f"Media.pk2 not found at {pk2_path}")

        results: list[str] = []
        if backup_pk2:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            bak_path = pk2_path.with_name(f"Media.pk2.bak_{stamp}")
            shutil.copy2(pk2_path, bak_path)
            results.append(f"Backed up Media.pk2 -> {bak_path.name}")

        existing = [(fn, p) for fn, p in files_to_inject if p.is_file()]
        if not existing:
            return results

        entries_ps = ", ".join(
            f'@{{ Name = "{fn}"; Disk = "{str(p)}" }}' for fn, p in existing
        )
        ps_script = f"""
$ErrorActionPreference = 'Stop'
$asm = [System.Reflection.Assembly]::LoadFrom("{str(sr_db2media_exe)}")
$pk2Path = "{str(pk2_path)}"
$items = @({entries_ps})
$pk2 = [SRO.PK2API.Pk2Stream]::new($pk2Path, "169841", $false)
try {{
    foreach ($it in $items) {{
        $bytes = [System.IO.File]::ReadAllBytes($it.Disk)
        $ok = $pk2.AddFile("server_dep\\silkroad\\textdata\\" + $it.Name, $bytes)
        if (-not $ok) {{ throw ("Pk2Stream.AddFile failed for " + $it.Name) }}
        Write-Output ("PK2_OK:" + $it.Name + ":" + $bytes.Length)
    }}
}} finally {{
    $pk2.Dispose()
}}
"""
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "").strip()
            if "being used by another process" in err.lower():
                raise RuntimeError("Media.pk2 is locked — close sro_client.exe first, then retry.")
            raise RuntimeError(f"Media.pk2 patch failed: {err}")
        for line in proc.stdout.splitlines():
            if line.startswith("PK2_OK:"):
                results.append(line.strip())
        return results

    def export_npc_files_and_patch_pk2(self, patch_pk2: bool = True) -> list[str]:
        """Export SQL NPC/Shop/Teleport textdata tables using SR_Db2Media queries and inject into Media.pk2."""
        target_files = {
            "characterdata_45000.txt",
            "teleportbuilding.txt",
            "teleportdata.txt",
            "teleportlink.txt",
            "refshop.txt",
            "refshopgroup.txt",
            "refmappingshopgroup.txt",
            "refshoptabgroup.txt",
            "refmappingshopwithtab.txt",
            "refshoptab.txt",
            "refshopgoods.txt",
            "refpackageitem.txt",
            "refscrapofpackageitem.txt",
            "refpricepolicyofitem.txt",
        }
        return self.sync_full_db_to_media_pk2(
            patch_pk2=patch_pk2,
            create_backup=False,
            only_tables=target_files,
            include_extra_textfiles=True,
        )

    def sync_full_db_to_media_pk2(
        self,
        patch_pk2: bool = True,
        create_backup: bool = True,
        only_tables: set[str] | None = None,
        include_extra_textfiles: bool = True,
        progress_cb: Callable[[str], None] | None = None,
    ) -> list[str]:
        """Export SQL tables defined in SR_Db2Media Settings.json, encrypt skilldata if enabled, and patch Media.pk2."""
        root_dir = Path(self.db.config.server_dir).parent.parent
        settings_path = root_dir / "SR_Db2Media-1.0.2.0.bin" / "Settings.json"
        sr_db2media_exe = root_dir / "SR_Db2Media-1.0.2.0.bin" / "SR_Db2Media.exe"
        if not settings_path.is_file():
            raise FileNotFoundError(f"SR_Db2Media Settings.json not found at {settings_path}")

        cfg_json = json.loads(settings_path.read_text(encoding="utf-8"))
        use_skill_enc = bool(cfg_json.get("UseSkillDataEncryptor", True))
        media_td = self._media_textdata_dir()
        shd = self.db.config.db_shard

        exported_files: list[tuple[str, Path]] = []
        skill_plain_paths: list[tuple[str, Path, Path]] = []

        for entry in cfg_json.get("Setup", []):
            if not entry.get("Enabled", True):
                continue
            fname = str(entry.get("Path") or "").strip()
            if not fname:
                continue
            if only_tables is not None and fname not in only_tables:
                continue
            sql = str(entry.get("Query") or "").strip()
            if not sql:
                continue
            if progress_cb:
                progress_cb(f"Exporting {fname}...")
            rows = self.db.query(shd, sql)
            out_lines = ["\t".join("" if v is None else str(v) for v in row.values()) for row in rows]
            out_path = media_td / fname
            self._write_utf16_lines(out_path, out_lines, "\r\n")
            exported_files.append((fname, out_path))
            if use_skill_enc and fname.lower().startswith("skilldata_") and fname.lower().endswith(".txt") and not fname.lower().endswith("enc.txt"):
                enc_name = fname[:-4] + "enc.txt"
                skill_plain_paths.append((enc_name, out_path, media_td / enc_name))

        # Encrypt skilldata_*.txt -> skilldata_*enc.txt using SR_Db2Media's SkillDataEncryptor
        if skill_plain_paths and sr_db2media_exe.is_file():
            if progress_cb:
                progress_cb(f"Encrypting {len(skill_plain_paths)} skilldata files...")
            enc_calls = "; ".join(
                f'[SR_Db2Media.Silkroad.Utils.SkillDataEncryptor]::EncryptFile("{str(src)}", "{str(dst)}")'
                for _, src, dst in skill_plain_paths
            )
            ps_enc = (
                f'$ErrorActionPreference = "Stop"; '
                f'[void][System.Reflection.Assembly]::LoadFrom("{str(sr_db2media_exe)}"); '
                f'{enc_calls}'
            )
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-Command", ps_enc],
                capture_output=True,
                text=True,
                timeout=60,
            )
            if proc.returncode != 0:
                raise RuntimeError(f"SkillDataEncryptor failed: {(proc.stderr or proc.stdout).strip()}")
            for enc_name, _, dst in skill_plain_paths:
                exported_files.append((enc_name, dst))

        if include_extra_textfiles:
            for extra_name in ("npcchat.txt", "npcpos.txt", "textdata_object.txt", "textquest_speech&name.txt"):
                ep = media_td / extra_name
                if ep.is_file() and all(fn != extra_name for fn, _ in exported_files):
                    exported_files.append((extra_name, ep))

        results = [f"Exported {len(exported_files)} textdata file(s) to {media_td}"]
        if patch_pk2:
            if progress_cb:
                progress_cb("Patching Media.pk2...")
            results.extend(self._patch_files_into_pk2(exported_files, backup_pk2=create_backup))
        return results

    # ------------------------------------------------------------------
    # Online Guard, Custom Waypoints & Test Character Presets
    # ------------------------------------------------------------------
    @staticmethod
    def is_gameserver_running() -> bool:
        """Return True if SR_GameServer.exe is currently running on the machine."""
        try:
            out = subprocess.check_output(
                ["tasklist", "/FI", "IMAGENAME eq SR_GameServer.exe", "/FO", "CSV", "/NH"],
                text=True,
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
            return "sr_gameserver.exe" in out.lower()
        except Exception:
            return False

    def get_online_char_ids(self) -> dict[int, str]:
        """Return {CharID: LoginTimeStr} for characters whose latest _LogEventChar login/logout is Login (4)."""
        if not self.is_gameserver_running():
            return {}
        logdb = self.db.config.db_log
        rows = self.db.query(
            logdb,
            f"""
            WITH Latest AS (
                SELECT CharID, EventID, EventTime,
                       ROW_NUMBER() OVER (PARTITION BY CharID ORDER BY EventTime DESC) AS rn
                FROM [{logdb}].dbo._LogEventChar
                WHERE EventID IN (4, 6)
            )
            SELECT CharID, CONVERT(varchar(19), EventTime, 120) AS LoginTime
            FROM Latest
            WHERE rn = 1 AND EventID = 4
            """,
        )
        return {int(r["CharID"]): str(r["LoginTime"] or "") for r in rows}

    def is_char_online(self, char_id: int) -> bool:
        """Return True if SR_GameServer is running and char's latest login/logout log is Login (4)."""
        if not self.is_gameserver_running():
            return False
        logdb = self.db.config.db_log
        rows = self.db.query(
            logdb,
            f"""
            SELECT TOP 1 EventID
            FROM [{logdb}].dbo._LogEventChar
            WHERE CharID = ? AND EventID IN (4, 6)
            ORDER BY EventTime DESC
            """,
            [(int(char_id), AD_INTEGER, None)],
        )
        return bool(rows and int(rows[0]["EventID"]) == 4)

    @staticmethod
    def _waypoints_path() -> Path:
        return Path(__file__).resolve().parent / "cache" / "waypoints.json"

    def load_waypoints(self) -> dict[str, tuple[int, float, float, float, int]]:
        """Merge built-in TOWN_TELEPORTS with user-saved custom waypoints."""
        merged: dict[str, tuple[int, float, float, float, int]] = dict(TOWN_TELEPORTS)
        wp_file = self._waypoints_path()
        if wp_file.is_file():
            try:
                raw = json.loads(wp_file.read_text(encoding="utf-8"))
                for name, vals in (raw or {}).items():
                    if isinstance(vals, (list, tuple)) and len(vals) >= 4:
                        w = int(vals[4]) if len(vals) >= 5 else 1
                        merged[str(name)] = (
                            int(vals[0]),
                            float(vals[1]),
                            float(vals[2]),
                            float(vals[3]),
                            w,
                        )
            except Exception:
                pass
        return merged

    def save_custom_waypoint(
        self, name: str, region_id: int, x: float, y: float, z: float, world_id: int = 1
    ) -> None:
        label = name.strip()
        if not label:
            raise ValueError("Waypoint name cannot be empty.")
        wp_file = self._waypoints_path()
        wp_file.parent.mkdir(parents=True, exist_ok=True)
        existing: dict[str, list[Any]] = {}
        if wp_file.is_file():
            try:
                existing = json.loads(wp_file.read_text(encoding="utf-8")) or {}
            except Exception:
                existing = {}
        existing[label] = [int(region_id) & 0xFFFF, float(x), float(y), float(z), int(world_id)]
        wp_file.write_text(json.dumps(existing, indent=2), encoding="utf-8")

    def delete_custom_waypoint(self, name: str) -> bool:
        if name in TOWN_TELEPORTS:
            raise ValueError("Built-in town presets cannot be deleted.")
        wp_file = self._waypoints_path()
        if not wp_file.is_file():
            return False
        existing = json.loads(wp_file.read_text(encoding="utf-8")) or {}
        if name not in existing:
            return False
        del existing[name]
        wp_file.write_text(json.dumps(existing, indent=2), encoding="utf-8")
        return True

    def apply_test_character_preset(
        self,
        char_id: int,
        user_jid: int,
        account_id: str,
        level: int = 110,
        sp: int = 10_000_000,
        carried_gold: int = 1_000_000_000,
        storage_gold: int = 5_000_000_000,
        hwan_level: int = 6,
        orbs: int = 5,
        bag_size: int = 109,
        chest_size: int = 240,
        max_skills: bool = True,
        give_buff_scrolls: bool = True,
    ) -> dict[str, Any]:
        """Configure a character for rapid GM/dev testing in one operation."""
        ext = self.get_char_extended(char_id)
        if not ext:
            raise ValueError(f"Character {char_id} not found.")
        char_name = str(ext["CharName16"])
        self.db.update_character_and_gold(
            char_id=char_id,
            user_jid=user_jid,
            account_id=account_id,
            remain_gold=carried_gold,
            storage_gold=storage_gold,
            level=level,
            skill_points=sp,
            stat_points=max(0, (level - 1) * 3),
            strength=int(ext["Strength"]),
            intellect=int(ext["Intellect"]),
            hwan_level=hwan_level,
        )
        self.set_hwan_and_orbs(char_id, hwan_level, orbs)
        self.set_inventory_and_chest_size(char_id, user_jid, bag_size, chest_size)

        skills_info = {"learned_or_upgraded": 0, "total_skills": 0}
        if max_skills:
            masteries = self.get_char_masteries(char_id)
            updates = {int(m["MasteryID"]): level for m in masteries if int(m["Level"]) > 0}
            if updates:
                self.set_char_masteries(char_id, updates)
                skills_info = self.max_all_skills_for_masteries(char_id)

        scrolls_added: list[str] = []
        if give_buff_scrolls:
            shd = self.db.config.db_shard
            for code in (
                "ITEM_ETC_E090930_SPEED_UP_SUPER_SCROLL",
                "ITEM_ETC_GNGWC_DAMAGE_UP_20",
                "ITEM_MALL_RETURN_SCROLL_HIGH_SPEED",
                "ITEM_MALL_REVERSE_RETURN_SCROLL",
            ):
                rows = self.db.query(
                    shd,
                    f"SELECT TOP 1 rc.ID, ISNULL(ri.MaxStack, 1) AS MaxStack FROM [{shd}].dbo._RefObjCommon rc LEFT JOIN [{shd}].dbo._RefObjItem ri ON rc.Link = ri.ID WHERE rc.CodeName128 = ?",
                    [(code, AD_VARCHAR, 128)],
                )
                if rows:
                    try:
                        self.db.add_item(
                            storage_type=0,
                            char_id=char_id,
                            user_jid=user_jid,
                            ref_item_id=int(rows[0]["ID"]),
                            data_val=max(1, min(50, int(rows[0]["MaxStack"] or 1))),
                        )
                        scrolls_added.append(code)
                    except Exception:
                        pass

        return {
            "char_name": char_name,
            "skills": skills_info,
            "scrolls_added": scrolls_added,
        }

    # ------------------------------------------------------------------
    # Custom Item / Scroll Editor & F10 Silk Mall Manager
    # ------------------------------------------------------------------
    def list_items_for_editor(
        self, search: str = "", filter_kind: str = "all", limit: int = 300
    ) -> list[dict[str, Any]]:
        shd = self.db.config.db_shard
        term = search.strip()
        like = f"%{_escape_like(term)}%"
        kind_clause = ""
        if filter_kind == "scrolls":
            kind_clause = "AND (rc.CodeName128 LIKE '%SCROLL%' OR (rc.TypeID2 = 3 AND rc.TypeID3 = 3))"
        elif filter_kind == "mall":
            kind_clause = "AND rc.CashItem = 1"
        elif filter_kind == "equip":
            kind_clause = "AND rc.TypeID2 = 1"
        elif filter_kind == "consumables":
            kind_clause = "AND rc.TypeID2 = 3"

        rows = self.db.query(
            shd,
            f"""
            SELECT TOP {int(limit)}
                rc.ID, rc.Service, rc.CodeName128, rc.ObjName128, rc.NameStrID128,
                rc.CashItem, rc.TypeID2, rc.TypeID3, rc.TypeID4, rc.Rarity,
                rc.CanTrade, rc.CanDrop, rc.CanSell, rc.Price, rc.SellPrice,
                ISNULL(ri.MaxStack, 1) AS MaxStack,
                ISNULL(ri.Param1, -1) AS Param1, ISNULL(ri.Desc1_128, 'xxx') AS Desc1_128,
                ISNULL(ri.Param2, -1) AS Param2, ISNULL(ri.Desc2_128, 'xxx') AS Desc2_128
            FROM [{shd}].dbo._RefObjCommon rc
            LEFT JOIN [{shd}].dbo._RefObjItem ri ON rc.Link = ri.ID
            WHERE rc.TypeID1 = 3 {kind_clause}
              AND (? = '' OR rc.CodeName128 LIKE ? ESCAPE '\\' OR rc.ObjName128 LIKE ? ESCAPE '\\' OR CAST(rc.ID AS varchar(20)) = ?)
            ORDER BY rc.ID ASC
            """,
            [
                (term, AD_VARCHAR, 128),
                (like, AD_VARCHAR, 128),
                (like, AD_VARCHAR, 128),
                (term, AD_VARCHAR, 20),
            ],
        )
        names = self.db.get_item_names()
        for r in rows:
            sid = str(r.get("NameStrID128") or "").strip()
            r["DisplayName"] = names.get(sid) or str(r.get("ObjName128") or r["CodeName128"])
        return rows

    def get_item_editor_detail(self, ref_obj_id: int) -> dict[str, Any] | None:
        shd = self.db.config.db_shard
        rows = self.db.query(
            shd,
            f"""
            SELECT
                rc.ID, rc.Service, rc.CodeName128, rc.ObjName128, rc.NameStrID128, rc.DescStrID128,
                rc.CashItem, rc.Rarity, rc.ReqLevel1,
                rc.CanTrade, rc.CanSell, rc.CanBuy, rc.CanDrop, rc.CanUse,
                rc.Price, rc.SellPrice, rc.AssocFileIcon128, rc.Link,
                ri.ID AS ItemLinkID, ri.MaxStack, ri.Dur_L, ri.Dur_U,
                ri.Param1, ri.Desc1_128, ri.Param2, ri.Desc2_128,
                ri.Param3, ri.Desc3_128, ri.Param4, ri.Desc4_128
            FROM [{shd}].dbo._RefObjCommon rc
            LEFT JOIN [{shd}].dbo._RefObjItem ri ON rc.Link = ri.ID
            WHERE rc.ID = ?
            """,
            [(int(ref_obj_id), AD_INTEGER, None)],
        )
        if not rows:
            return None
        row = rows[0]
        names = self.db.get_item_names()
        sid = str(row.get("NameStrID128") or "").strip()
        did = str(row.get("DescStrID128") or "").strip()
        row["EnglishName"] = names.get(sid, "")
        row["EnglishDesc"] = names.get(did, "")
        return row

    def update_item_definition(
        self,
        ref_obj_id: int,
        service: int,
        cash_item: int,
        can_trade: int,
        can_drop: int,
        can_sell: int,
        price: int,
        sell_price: int,
        req_level1: int,
        max_stack: int,
        param1: int,
        desc1: str,
        param2: int,
        desc2: str,
        param3: int,
        desc3: str,
        param4: int,
        desc4: str,
        english_name: str | None = None,
        english_desc: str | None = None,
    ) -> None:
        shd = self.db.config.db_shard
        detail = self.get_item_editor_detail(ref_obj_id)
        if not detail:
            raise ValueError(f"Item ID {ref_obj_id} not found.")
        self.db.execute(
            shd,
            f"""
            UPDATE [{shd}].dbo._RefObjCommon
            SET Service = ?, CashItem = ?, CanTrade = ?, CanDrop = ?, CanSell = ?,
                Price = ?, SellPrice = ?, ReqLevel1 = ?
            WHERE ID = ?
            """,
            [
                (int(service), AD_INTEGER, None),
                (int(cash_item), AD_TINYINT, None),
                (int(can_trade), AD_TINYINT, None),
                (int(can_drop), AD_TINYINT, None),
                (int(can_sell), AD_TINYINT, None),
                (int(price), AD_INTEGER, None),
                (int(sell_price), AD_INTEGER, None),
                (int(req_level1), AD_TINYINT, None),
                (int(ref_obj_id), AD_INTEGER, None),
            ],
        )
        link_id = int(detail.get("Link") or 0)
        if link_id > 0:
            self.db.execute(
                shd,
                f"""
                UPDATE [{shd}].dbo._RefObjItem
                SET MaxStack = ?, Param1 = ?, Desc1_128 = ?, Param2 = ?, Desc2_128 = ?,
                    Param3 = ?, Desc3_128 = ?, Param4 = ?, Desc4_128 = ?
                WHERE ID = ?
                """,
                [
                    (max(1, int(max_stack)), AD_INTEGER, None),
                    (int(param1), AD_INTEGER, None),
                    ((desc1 or "xxx").strip()[:128], AD_VARCHAR, 128),
                    (int(param2), AD_INTEGER, None),
                    ((desc2 or "xxx").strip()[:128], AD_VARCHAR, 128),
                    (int(param3), AD_INTEGER, None),
                    ((desc3 or "xxx").strip()[:128], AD_VARCHAR, 128),
                    (int(param4), AD_INTEGER, None),
                    ((desc4 or "xxx").strip()[:128], AD_VARCHAR, 128),
                    (link_id, AD_INTEGER, None),
                ],
            )

        name_key = str(detail.get("NameStrID128") or "").strip()
        desc_key = str(detail.get("DescStrID128") or "").strip()
        for td_dir in (self._media_textdata_dir(), self._smc_textdata_dir()):
            obj_file = td_dir / "textdata_object.txt"
            if obj_file.is_file():
                if english_name is not None and name_key and name_key != "xxx":
                    self._upsert_localized_text(obj_file, name_key, english_name, total_cols=16, zero_fill=False)
                if english_desc is not None and desc_key and desc_key != "xxx":
                    self._upsert_localized_text(obj_file, desc_key, english_desc, total_cols=16, zero_fill=False)
        self.db._item_names = None

    def clone_item_definition(
        self,
        src_ref_obj_id: int,
        new_codename: str,
        english_name: str = "",
        english_desc: str = "",
    ) -> dict[str, Any]:
        """Duplicate an existing _RefObjCommon + _RefObjItem row under a new ITEM_* CodeName128."""
        shd = self.db.config.db_shard
        code = new_codename.strip().upper()
        if not re.fullmatch(r"ITEM_[A-Z0-9_]{3,115}", code):
            raise ValueError("New CodeName128 must match ITEM_<LETTERS_NUMBERS_UNDERSCORES>.")
        dup = self.db.query(
            shd,
            f"SELECT ID FROM [{shd}].dbo._RefObjCommon WHERE CodeName128 = ?",
            [(code, AD_VARCHAR, 128)],
        )
        if dup:
            raise ValueError(f"Item '{code}' already exists (ID={dup[0]['ID']}).")

        src = self.db.query(
            shd,
            f"SELECT * FROM [{shd}].dbo._RefObjCommon WHERE ID = ? AND TypeID1 = 3",
            [(int(src_ref_obj_id), AD_INTEGER, None)],
        )
        if not src:
            raise ValueError(f"Source item ID {src_ref_obj_id} not found.")
        src_row = src[0]
        link_id = int(src_row["Link"])

        # Clone _RefObjItem first using explicit column list excluding identity ID
        item_cols = [
            c["COLUMN_NAME"]
            for c in self.db.query(
                shd,
                "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = '_RefObjItem' AND COLUMN_NAME <> 'ID' ORDER BY ORDINAL_POSITION",
            )
        ]
        col_csv = ", ".join(f"[{c}]" for c in item_cols)
        rs_item = self.db.query(
            shd,
            f"""
            SET NOCOUNT ON;
            INSERT INTO [{shd}].dbo._RefObjItem ({col_csv})
            SELECT {col_csv} FROM [{shd}].dbo._RefObjItem WHERE ID = ?;
            SELECT CAST(SCOPE_IDENTITY() AS int) AS NewLinkID;
            """,
            [(link_id, AD_INTEGER, None)],
        )
        new_link_id = int(rs_item[0]["NewLinkID"])

        # Clone _RefObjCommon with new CodeName128, NameStrID128, DescStrID128, Link
        name_key = f"SN_{code}"
        desc_key = f"SN_{code}_TT_DESC"
        common_cols = [
            c["COLUMN_NAME"]
            for c in self.db.query(
                shd,
                "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = '_RefObjCommon' AND COLUMN_NAME <> 'ID' ORDER BY ORDINAL_POSITION",
            )
        ]
        ins_cols = ", ".join(f"[{c}]" for c in common_cols)
        sel_exprs = []
        for c in common_cols:
            if c == "CodeName128":
                sel_exprs.append("?")
            elif c == "NameStrID128":
                sel_exprs.append("?")
            elif c == "DescStrID128":
                sel_exprs.append("?")
            elif c == "Link":
                sel_exprs.append("?")
            else:
                sel_exprs.append(f"[{c}]")
        sel_csv = ", ".join(sel_exprs)
        rs_common = self.db.query(
            shd,
            f"""
            SET NOCOUNT ON;
            INSERT INTO [{shd}].dbo._RefObjCommon ({ins_cols})
            SELECT {sel_csv} FROM [{shd}].dbo._RefObjCommon WHERE ID = ?;
            SELECT CAST(SCOPE_IDENTITY() AS int) AS NewObjID;
            """,
            [
                (code, AD_VARCHAR, 128),
                (name_key, AD_VARCHAR, 128),
                (desc_key, AD_VARCHAR, 128),
                (new_link_id, AD_INTEGER, None),
                (int(src_ref_obj_id), AD_INTEGER, None),
            ],
        )
        new_obj_id = int(rs_common[0]["NewObjID"])

        disp_name = english_name.strip() or code
        disp_desc = english_desc.strip() or disp_name
        for td_dir in (self._media_textdata_dir(), self._smc_textdata_dir()):
            obj_file = td_dir / "textdata_object.txt"
            if obj_file.is_file():
                self._upsert_localized_text(obj_file, name_key, disp_name, total_cols=16, zero_fill=False)
                self._upsert_localized_text(obj_file, desc_key, disp_desc, total_cols=16, zero_fill=False)
        self.db._item_names = None
        return {"id": new_obj_id, "link_id": new_link_id, "codename": code, "name_key": name_key}

    def list_mall_tabs(self) -> list[dict[str, Any]]:
        shd = self.db.config.db_shard
        return self.db.query(
            shd,
            f"""
            SELECT ID, Service, CodeName128, RefTabGroupCodeName, StrID128_Tab
            FROM [{shd}].dbo._RefShopTab
            WHERE CodeName128 LIKE 'MALL_%'
            ORDER BY Service DESC, RefTabGroupCodeName ASC, ID ASC
            """,
        )

    def list_mall_goods(self, tab_code: str) -> list[dict[str, Any]]:
        shd = self.db.config.db_shard
        rows = self.db.query(
            shd,
            f"""
            SELECT
                g.Service, g.SlotIndex, g.RefTabCodeName, g.RefPackageItemCodeName,
                ISNULL(s.RefItemCodeName, '') AS RefItemCodeName,
                ISNULL(s.OptLevel, 0) AS OptLevel,
                ISNULL(s.Data, 1) AS Quantity,
                ISNULL(p_silk.Cost, 0) AS SilkCost,
                ISNULL(p_gift.Cost, 0) AS GiftSilkCost,
                ISNULL(p_point.Cost, 0) AS PointCost,
                ISNULL(rc.NameStrID128, '') AS NameStrID128
            FROM [{shd}].dbo._RefShopGoods g
            LEFT JOIN [{shd}].dbo._RefScrapOfPackageItem s
              ON g.RefPackageItemCodeName COLLATE DATABASE_DEFAULT = s.RefPackageItemCodeName COLLATE DATABASE_DEFAULT
            LEFT JOIN [{shd}].dbo._RefObjCommon rc
              ON s.RefItemCodeName COLLATE DATABASE_DEFAULT = rc.CodeName128 COLLATE DATABASE_DEFAULT
            LEFT JOIN [{shd}].dbo._RefPricePolicyOfItem p_silk
              ON g.RefPackageItemCodeName COLLATE DATABASE_DEFAULT = p_silk.RefPackageItemCodeName COLLATE DATABASE_DEFAULT
             AND p_silk.PaymentDevice = 2
            LEFT JOIN [{shd}].dbo._RefPricePolicyOfItem p_gift
              ON g.RefPackageItemCodeName COLLATE DATABASE_DEFAULT = p_gift.RefPackageItemCodeName COLLATE DATABASE_DEFAULT
             AND p_gift.PaymentDevice = 4
            LEFT JOIN [{shd}].dbo._RefPricePolicyOfItem p_point
              ON g.RefPackageItemCodeName COLLATE DATABASE_DEFAULT = p_point.RefPackageItemCodeName COLLATE DATABASE_DEFAULT
             AND p_point.PaymentDevice = 16
            WHERE g.RefTabCodeName = ?
            ORDER BY g.SlotIndex ASC
            """,
            [(tab_code.strip(), AD_VARCHAR, 128)],
        )
        names = self.db.get_item_names()
        for r in rows:
            sid = str(r.get("NameStrID128") or "").strip()
            r["DisplayName"] = names.get(sid) or str(r.get("RefItemCodeName") or r["RefPackageItemCodeName"])
        return rows

    def add_item_to_mall(
        self,
        tab_code: str,
        item_codename: str,
        silk_cost: int = 10,
        gift_silk_cost: int = 0,
        point_cost: int = 0,
        data_qty: int = 0,
    ) -> str:
        """Add an item to an F10 Silk Mall tab with PaymentDevice=2/4/16 pricing policies."""
        shd = self.db.config.db_shard
        tab = tab_code.strip()
        icode = item_codename.strip()
        ic_rows = self.db.query(
            shd,
            f"""
            SELECT c.CodeName128, ISNULL(c.NameStrID128, 'xxx') AS NameStrID128,
                   ISNULL(c.DescStrID128, 'xxx') AS DescStrID128,
                   ISNULL(c.AssocFileIcon128, 'xxx') AS AssocFileIcon128,
                   ISNULL(i.MaxStack, 1) AS MaxStack, ISNULL(i.Dur_L, 0) AS Dur_L, c.TypeID2
            FROM [{shd}].dbo._RefObjCommon c
            LEFT JOIN [{shd}].dbo._RefObjItem i ON c.Link = i.ID
            WHERE c.CodeName128 = ?
            """,
            [(icode, AD_VARCHAR, 128)],
        )
        if not ic_rows:
            raise ValueError(f"Item '{icode}' not found in _RefObjCommon.")
        ic = ic_rows[0]

        pkg_code = f"PACKAGE_{icode}"
        has_pkg = self.db.query(
            shd,
            f"SELECT ID FROM [{shd}].dbo._RefPackageItem WHERE CodeName128 = ?",
            [(pkg_code, AD_VARCHAR, 128)],
        )
        if not has_pkg:
            self.db.execute(
                shd,
                f"""
                INSERT INTO [{shd}].dbo._RefPackageItem (
                    Service, Country, CodeName128, SaleTag, ExpandTerm, NameStrID, DescStrID, AssocFileIcon,
                    Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                ) VALUES (1, 15, ?, 0, 'EXPAND_TERM_ALL', ?, ?, ?, -1, 'xxx', -1, 'xxx', -1, 'xxx', -1, 'xxx')
                """,
                [
                    (pkg_code, AD_VARCHAR, 128),
                    (str(ic["NameStrID128"]), AD_VARCHAR, 128),
                    (str(ic["DescStrID128"]), AD_VARCHAR, 128),
                    (str(ic["AssocFileIcon128"]), AD_VARCHAR, 128),
                ],
            )

        has_scrap = self.db.query(
            shd,
            f"SELECT [Index] FROM [{shd}].dbo._RefScrapOfPackageItem WHERE RefPackageItemCodeName = ?",
            [(pkg_code, AD_VARCHAR, 128)],
        )
        if not has_scrap:
            qty = data_qty if data_qty > 0 else (max(1, int(ic["Dur_L"] or 1)) if int(ic["TypeID2"]) == 1 else max(1, int(ic["MaxStack"] or 1)))
            self.db.execute(
                shd,
                f"""
                INSERT INTO [{shd}].dbo._RefScrapOfPackageItem (
                    Service, Country, RefPackageItemCodeName, RefItemCodeName, OptLevel, Variance, Data,
                    MagParamNum, MagParam1, MagParam2, MagParam3, MagParam4, MagParam5, MagParam6,
                    MagParam7, MagParam8, MagParam9, MagParam10, MagParam11, MagParam12,
                    Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                ) VALUES (1, 15, ?, ?, 0, 0, ?, 0, 0,0,0,0,0,0,0,0,0,0,0,0, -1,'xxx', -1,'xxx', -1,'xxx', -1,'xxx')
                """,
                [(pkg_code, AD_VARCHAR, 128), (icode, AD_VARCHAR, 128), (qty, AD_INTEGER, None)],
            )

        for dev, cost in ((2, silk_cost), (4, gift_silk_cost), (16, point_cost)):
            self.db.execute(
                shd,
                f"""
                IF EXISTS (SELECT 1 FROM [{shd}].dbo._RefPricePolicyOfItem WHERE RefPackageItemCodeName = ? AND PaymentDevice = ?)
                    UPDATE [{shd}].dbo._RefPricePolicyOfItem SET Service = 1, Cost = ? WHERE RefPackageItemCodeName = ? AND PaymentDevice = ?;
                ELSE
                    INSERT INTO [{shd}].dbo._RefPricePolicyOfItem (
                        Service, Country, RefPackageItemCodeName, PaymentDevice, PreviousCost, Cost,
                        Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                    ) VALUES (1, 15, ?, ?, 0, ?, 0,'xxx', 0,'xxx', 0,'xxx', 0,'xxx');
                """,
                [
                    (pkg_code, AD_VARCHAR, 128), (dev, AD_INTEGER, None),
                    (max(0, int(cost)), AD_INTEGER, None), (pkg_code, AD_VARCHAR, 128), (dev, AD_INTEGER, None),
                    (pkg_code, AD_VARCHAR, 128), (dev, AD_INTEGER, None), (max(0, int(cost)), AD_INTEGER, None),
                ],
            )

        exists_good = self.db.query(
            shd,
            f"SELECT SlotIndex FROM [{shd}].dbo._RefShopGoods WHERE RefTabCodeName = ? AND RefPackageItemCodeName = ?",
            [(tab, AD_VARCHAR, 128), (pkg_code, AD_VARCHAR, 128)],
        )
        if exists_good:
            self.db.execute(
                shd,
                f"UPDATE [{shd}].dbo._RefShopGoods SET Service = 1 WHERE RefTabCodeName = ? AND RefPackageItemCodeName = ?",
                [(tab, AD_VARCHAR, 128), (pkg_code, AD_VARCHAR, 128)],
            )
        else:
            slot_rows = self.db.query(
                shd,
                f"SELECT ISNULL(MAX(SlotIndex), -1) + 1 AS NextSlot FROM [{shd}].dbo._RefShopGoods WHERE RefTabCodeName = ?",
                [(tab, AD_VARCHAR, 128)],
            )
            next_slot = int(slot_rows[0]["NextSlot"])
            self.db.execute(
                shd,
                f"""
                INSERT INTO [{shd}].dbo._RefShopGoods (
                    Service, Country, RefTabCodeName, RefPackageItemCodeName, SlotIndex,
                    Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                ) VALUES (1, 15, ?, ?, ?, -1,'xxx', -1,'xxx', -1,'xxx', -1,'xxx')
                """,
                [(tab, AD_VARCHAR, 128), (pkg_code, AD_VARCHAR, 128), (next_slot, AD_INTEGER, None)],
            )
        return pkg_code

    def update_mall_good(
        self,
        tab_code: str,
        pkg_code: str,
        silk_cost: int,
        gift_silk_cost: int = 0,
        point_cost: int = 0,
        quantity: int | None = None,
        service: int = 1,
    ) -> None:
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"UPDATE [{shd}].dbo._RefShopGoods SET Service = ? WHERE RefTabCodeName = ? AND RefPackageItemCodeName = ?",
            [(int(service), AD_TINYINT, None), (tab_code, AD_VARCHAR, 128), (pkg_code, AD_VARCHAR, 128)],
        )
        if quantity is not None and quantity > 0:
            self.db.execute(
                shd,
                f"UPDATE [{shd}].dbo._RefScrapOfPackageItem SET Data = ? WHERE RefPackageItemCodeName = ?",
                [(int(quantity), AD_INTEGER, None), (pkg_code, AD_VARCHAR, 128)],
            )
        for dev, cost in ((2, silk_cost), (4, gift_silk_cost), (16, point_cost)):
            self.db.execute(
                shd,
                f"""
                IF EXISTS (SELECT 1 FROM [{shd}].dbo._RefPricePolicyOfItem WHERE RefPackageItemCodeName = ? AND PaymentDevice = ?)
                    UPDATE [{shd}].dbo._RefPricePolicyOfItem SET Cost = ? WHERE RefPackageItemCodeName = ? AND PaymentDevice = ?;
                ELSE
                    INSERT INTO [{shd}].dbo._RefPricePolicyOfItem (
                        Service, Country, RefPackageItemCodeName, PaymentDevice, PreviousCost, Cost,
                        Param1, Param1_Desc128, Param2, Param2_Desc128, Param3, Param3_Desc128, Param4, Param4_Desc128
                    ) VALUES (1, 15, ?, ?, 0, ?, 0,'xxx', 0,'xxx', 0,'xxx', 0,'xxx');
                """,
                [
                    (pkg_code, AD_VARCHAR, 128), (dev, AD_INTEGER, None),
                    (max(0, int(cost)), AD_INTEGER, None), (pkg_code, AD_VARCHAR, 128), (dev, AD_INTEGER, None),
                    (pkg_code, AD_VARCHAR, 128), (dev, AD_INTEGER, None), (max(0, int(cost)), AD_INTEGER, None),
                ],
            )

    def remove_mall_good(self, tab_code: str, pkg_code: str) -> None:
        shd = self.db.config.db_shard
        self.db.execute(
            shd,
            f"DELETE FROM [{shd}].dbo._RefShopGoods WHERE RefTabCodeName = ? AND RefPackageItemCodeName = ?",
            [(tab_code, AD_VARCHAR, 128), (pkg_code, AD_VARCHAR, 128)],
        )

    # ------------------------------------------------------------------
    # SQL Backups, Server Ports & Fatal/Crash Log Inspector
    # ------------------------------------------------------------------
    def default_backup_dir(self) -> Path:
        root_dir = Path(self.db.config.server_dir).parent.parent
        return root_dir / "VSRO_Database" / "Backups"

    def backup_all_databases(self, backup_dir: Path | None = None) -> list[str]:
        """Run SQL Server BACKUP DATABASE for all 4 vSRO databases into a timestamped folder."""
        base_dir = backup_dir or self.default_backup_dir()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_dir = base_dir / stamp
        out_dir.mkdir(parents=True, exist_ok=True)
        dbs = [
            self.db.config.db_account,
            self.db.config.db_shard,
            self.db.config.db_log,
            self.db.config.db_cert,
        ]
        created: list[str] = []
        for db_name in dbs:
            bak = out_dir / f"{db_name}.bak"
            conn = self.db._open("master")
            conn.CommandTimeout = 300
            try:
                conn.Execute(
                    f"BACKUP DATABASE [{db_name}] TO DISK = N'{str(bak)}' WITH INIT, NAME = N'{db_name}-{stamp}'"
                )
            finally:
                conn.Close()
            created.append(str(bak))
        return created

    def list_db_backups(self, backup_dir: Path | None = None) -> list[dict[str, Any]]:
        base_dir = backup_dir or self.default_backup_dir()
        if not base_dir.is_dir():
            return []
        out: list[dict[str, Any]] = []
        for bak in sorted(base_dir.rglob("*.bak"), key=lambda p: p.stat().st_mtime, reverse=True):
            st = bak.stat()
            out.append(
                {
                    "name": bak.name,
                    "folder": bak.parent.name,
                    "db_name": bak.stem,
                    "size_mb": round(st.st_size / (1024 * 1024), 2),
                    "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                    "path": str(bak),
                }
            )
        return out

    def restore_database(self, db_name: str, bak_path: str) -> None:
        """Restore a database from a .bak file using SINGLE_USER rollback + WITH REPLACE."""
        allowed = {
            self.db.config.db_account,
            self.db.config.db_shard,
            self.db.config.db_log,
            self.db.config.db_cert,
        }
        if db_name not in allowed:
            raise ValueError(f"Database '{db_name}' is not one of the configured vSRO databases.")
        if not Path(bak_path).is_file():
            raise FileNotFoundError(f"Backup file not found: {bak_path}")
        conn = self.db._open("master")
        conn.CommandTimeout = 300
        try:
            conn.Execute(f"ALTER DATABASE [{db_name}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE")
            try:
                conn.Execute(f"RESTORE DATABASE [{db_name}] FROM DISK = N'{bak_path}' WITH REPLACE")
            finally:
                conn.Execute(f"ALTER DATABASE [{db_name}] SET MULTI_USER")
        finally:
            conn.Close()

    @staticmethod
    def check_tcp_ports(ports: list[int], host: str = "127.0.0.1") -> dict[int, bool]:
        """Fast TCP connect check on server listening ports."""
        status: dict[int, bool] = {}
        for port in ports:
            sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            sock.settimeout(0.15)
            try:
                status[port] = sock.connect_ex((host, int(port))) == 0
            except OSError:
                status[port] = False
            finally:
                sock.close()
        return status

    def list_server_logs_and_dumps(self) -> dict[str, list[dict[str, Any]]]:
        """List *_FatalLog.txt, ExceptionHandlerInfo.log, and recent *.dmp files in server_dir."""
        sdir = Path(self.db.config.server_dir)
        logs: list[dict[str, Any]] = []
        dumps: list[dict[str, Any]] = []
        if sdir.is_dir():
            for p in sorted(
                list(sdir.glob("*FatalLog*.txt")) + list(sdir.glob("ExceptionHandlerInfo.log")),
                key=lambda f: f.stat().st_mtime,
                reverse=True,
            ):
                if p.is_file():
                    st = p.stat()
                    logs.append(
                        {
                            "name": p.name,
                            "size_kb": round(st.st_size / 1024, 1),
                            "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                            "path": str(p),
                        }
                    )
            for p in sorted(sdir.glob("*.dmp"), key=lambda f: f.stat().st_mtime, reverse=True)[:40]:
                st = p.stat()
                dumps.append(
                    {
                        "name": p.name,
                        "size_mb": round(st.st_size / (1024 * 1024), 2),
                        "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                        "path": str(p),
                    }
                )
        return {"logs": logs, "dumps": dumps}

    @staticmethod
    def read_text_tail(path: str | Path, max_lines: int = 200) -> str:
        p = Path(path)
        if not p.is_file():
            return ""
        raw = p.read_bytes()
        for enc in ("utf-8", "utf-16", "cp1252", "latin1"):
            try:
                text = raw.decode(enc)
                lines = text.splitlines()
                return "\n".join(lines[-max_lines:])
            except UnicodeDecodeError:
                continue
        return raw.decode("latin1", errors="replace")
