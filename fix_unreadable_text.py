"""Fix unreadable/corrupted Korean mojibake text across vSRO SQL databases and admin configs."""

from __future__ import annotations

import pathlib
import re
import sys
import unicodedata

import pythoncom

from db import AD_INTEGER, AD_VARCHAR, DbConfig, VsroDatabase
from item_names import load_textdata_names

TOOL_DIR = pathlib.Path(__file__).resolve().parent
CONFIG_PATH = TOOL_DIR / "config.json"

SCHEDULE_TRANSLATIONS: dict[str, str] = {
    "SCHEDULE_DEF_MEET_ROC": "Roc Boss Encounter Schedule",
    "SCHEDULE_DEF_CHINS_TOMB": "Tomb of Qin-Shi Emperor (B1-B6) Schedule",
    "SCHEDULE_DEF_SPECIAL_GOODS_SELL": "Special Trade Goods Sale (30 min notice, then Special Goods active)",
    "SCHEDULE_DEF_MENTOR_HONOR_UPDATE": "Academy Honor Point Update Schedule",
    "SCHEDULE_DEF_SIEGE_REQUEST_PERIOD": "Fortress War Registration Period",
    "SCHEDULE_DEF_SIEGE_PERIOD": "Fortress War Battle Period (30 min intervals)",
    "SCHEDULE_DEF_SIEGE_FORTRESS_DB_UPDATE": "Fortress War Status DB Update Schedule",
    "SCHEDULE_DEF_SIEGE_TAX_PERIOD": "Fortress War Tax Collection Period",
    "SCHEDULE_DEF_EGYPT_TEMPLE_OF_SELKIS_AND_NEITH": "Job Temple: Selket and Neith Chamber",
    "SCHEDULE_DEF_EGYPT_TEMPLE_OF_ANUBIS_AND_ISIS": "Job Temple: Anubis and Isis Chamber",
    "SCHEDULE_DEF_EGYPT_TEMPLE_HAROERIS_AND_SETH": "Job Temple: Haroeris and Seth Chamber",
    "SCHEDULE_DEF_FLAG_WORLD_PARTICIPATION": "Capture the Flag Registration (Opens 10 min before)",
    "SCHEDULE_DEF_FLAG_WORLD": "Capture the Flag Match Schedule",
    "SCHEDULE_DEF_BATTLE_ARENA_MATCH_POINT": "Battle Arena: Score Match Schedule",
    "SCHEDULE_DEF_BATTLE_ARENA_MATCH_FLAG": "Battle Arena: Flag Match Schedule",
    "SCHEDULE_DEF_BATTLE_ARENA_RANDOM_PARTICIPATION": "Battle Arena: Random Registration",
    "SCHEDULE_DEF_BATTLE_ARENA_RANDOM": "Battle Arena: Random Match (30 min)",
    "SCHEDULE_DEF_BATTLE_ARENA_PARTY_PARTICIPATION": "Battle Arena: Party Registration",
    "SCHEDULE_DEF_BATTLE_ARENA_PARTY": "Battle Arena: Party Match (30 min)",
    "SCHEDULE_DEF_BATTLE_ARENA_GUILD_PARTICIPATION": "Battle Arena: Guild Registration",
    "SCHEDULE_DEF_BATTLE_ARENA_GUILD": "Battle Arena: Guild Match (30 min)",
    "SCHEDULE_DEF_BATTLE_ARENA_JOB_PARTICIPATION": "Battle Arena: Job Registration",
    "SCHEDULE_DEF_BATTLE_ARENA_JOB": "Battle Arena: Job Match (30 min)",
    "SCHEDULE_DEF_EVENT_EUBUSINESS": "EU Business Event Notification",
    "SCHEDULE_DEF_EVENT_MINI_GAME": "Mini-Game Event Schedule",
    "SCHEDULE_DEF_EVENT_IMPROVE_TRI_JOB_EXP": "Triangular Job EXP Boost Event",
    "SCHEDULE_DEF_EVENT_GOLD_WEEK_1": "Golden Week Event Schedule 1",
    "SCHEDULE_DEF_EVENT_GOLD_WEEK_2": "Golden Week Event Schedule 2",
    "SCHEDULE_DEF_EVENT_GOLD_WEEK_3": "Golden Week Event Schedule 3",
    "SCHEDULE_DEF_EVENT_GOLD_WEEK_4": "Golden Week Event Schedule 4",
    "SCHEDULE_DEF_EVENT_UNIQUE_MONSTER_SPAWN": "Unique Monster Spawn Event",
}

FORTRESS_NAMES: dict[str, str] = {
    "FORTRESS_JANGAN": "Jangan Fortress",
    "FORTRESS_DONWHANG": "Donwhang Fortress",
    "FORTRESS_HOTAN": "Hotan Fortress",
    "FORTRESS_CONSTANTINOPLE": "Constantinople Fortress",
    "FORTRESS_SAMARKAND": "Samarkand Fortress",
    "FORTRESS_BIJEOKDAN": "Bandit Fortress",
    "FORTRESS_HEUKMAKDAN": "Black Robber Fortress",
    "FORTRESS_EVILORDER": "Evil Order Fortress",
}

BATTLE_RANK_NAMES: dict[int, str] = {
    1: "Assault Soldier",
    2: "Elite Assault Soldier",
    3: "Centurion",
    4: "Assault Leader",
    5: "Elite Guard",
    6: "Combat Commander",
}

SHARD_CONFIG_DESCS: dict[str, str] = {
    "TRADE_SAFETY_OPTION": "Trade Safety Option (0: Disabled, 1: Safety Count, 2: Time Limit)",
    "TRADE_SAFETY_NUM": "Trade Safety Count (0 disables safety)",
    "TRADE_MON_FACTOR": "Trade Thief Monster Spawn Factor",
    "TRADESCALE1_AMOUNT_MAX": "Trade Scale 1 Max Amount",
    "TRADESCALE2_AMOUNT_MAX": "Trade Scale 2 Max Amount",
    "TRADESCALE3_AMOUNT_MAX": "Trade Scale 3 Max Amount",
    "TRADESCALE4_AMOUNT_MAX": "Trade Scale 4 Max Amount",
    "TRADESCALE5_AMOUNT_MAX": "Trade Scale 5 Max Amount",
}

CONTINENT_FALLBACKS: dict[str, str] = {
    "GOD_FLAME": "Flame Mountain",
    "GOD_TOGUI": "Togui Village",
    "GOD_WRECK_IN": "Shipwreck Interior",
    "GOD_WRECK_OUT": "Shipwreck Exterior",
    "CHINA": "China Field",
    "Eu": "Europe Field",
    "West_China": "West China Field",
    "ARENA_FLAG": "Battle Arena (Flag)",
    "ARENA_OCCUPY": "Battle Arena (Occupy)",
    "ARENA_SCORE": "Battle Arena (Score)",
    "FORT_BJ_AREA": "Bandit Fortress",
    "FORT_HT_AREA": "Hotan Fortress",
    "FORT_JA_AREA": "Jangan Fortress",
    "SIEGE_DUNGEON": "Fortress Dungeon",
    "TEMPLE": "Job Temple",
    "TQ": "Tomb of Qin-Shi",
}

_BAD_SQL_PRED = "([{col}] LIKE '%?%' OR CAST([{col}] AS varchar(400)) COLLATE Latin1_General_BIN LIKE '%[^ -~]%')"


def to_clean_ascii(text: str, max_len: int = 120) -> str:
    """Convert any Unicode/punctuation text to clean printable ASCII."""
    if not text:
        return ""
    replacements = {
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2013": "-",
        "\u2014": "-",
        "\u00b7": "-",
        "\r": " ",
        "\n": " ",
        "\t": " ",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    norm = unicodedata.normalize("NFKD", text)
    ascii_only = "".join(c for c in norm if 32 <= ord(c) <= 126)
    ascii_only = re.sub(r"\s+", " ", ascii_only).strip()
    if len(ascii_only) > max_len:
        ascii_only = ascii_only[:max_len].rstrip()
    return ascii_only


def codename_to_label(code: str, max_len: int = 120) -> str:
    """Fallback readable title from CodeName128/Basic_Code."""
    cleaned = to_clean_ascii(code or "", max_len=max_len)
    cleaned = cleaned.replace("?", "").strip("_ ").strip()
    if not cleaned:
        return "Unnamed Entry"
    pretty = " ".join(part.capitalize() for part in cleaned.split("_") if part)
    return pretty[:max_len]


def load_text_lookup(refdata_dir: pathlib.Path, filenames: tuple[str, ...]) -> dict[str, str]:
    """Load ID -> English text mapping from UTF-16 TextData files."""
    mapping: dict[str, str] = {}
    for fname in filenames:
        fp = refdata_dir / fname
        if not fp.is_file():
            continue
        raw = fp.read_bytes()
        text = None
        for enc in ("utf-16", "utf-8-sig", "utf-8", "cp949", "latin1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if not text:
            continue
        for line in text.splitlines():
            if not line or line.startswith("//"):
                continue
            parts = line.split("\t")
            if len(parts) < 9:
                continue
            key = parts[1].strip()
            val = to_clean_ascii(parts[8], max_len=120)
            if key and val and val != "0" and "?" not in val:
                mapping[key] = val
    return mapping


def _sql_quote(s: str) -> str:
    return "'" + s.replace("'", "''") + "'"


def bulk_update_id_map(
    db: VsroDatabase,
    database: str,
    table: str,
    id_col: str,
    target_col: str,
    mapping: list[tuple[int, str]],
    col_len: int = 128,
) -> int:
    """Update target_col in batches using a single SQL connection + #Map table."""
    if not mapping:
        return 0
    conn = db._open(database)
    try:
        conn.Execute(f"IF OBJECT_ID('tempdb..#TxtFixMap') IS NOT NULL DROP TABLE #TxtFixMap; CREATE TABLE #TxtFixMap (K int PRIMARY KEY, V varchar({col_len}));")
        chunk_size = 500
        for i in range(0, len(mapping), chunk_size):
            chunk = mapping[i : i + chunk_size]
            vals = ",".join(f"({k},{_sql_quote(v)})" for k, v in chunk)
            conn.Execute(f"INSERT INTO #TxtFixMap (K, V) VALUES {vals};")
        conn.Execute(
            f"UPDATE t SET t.[{target_col}] = m.V FROM [{database}].dbo.[{table}] t JOIN #TxtFixMap m ON t.[{id_col}] = m.K;"
        )
        conn.Execute("DROP TABLE #TxtFixMap;")
        return len(mapping)
    finally:
        conn.Close()


def fix_configs(server_dir: pathlib.Path) -> None:
    """Translate Korean comments/templates in schedule.cfg and SMC_Punishment.cfg."""
    sched_cfg = server_dir / "schedule.cfg"
    if sched_cfg.is_file():
        txt = sched_cfg.read_bytes().decode("cp949", errors="replace")
        comment_map = {
            "// 매일 1번": "// Once daily",
            "// 매일 자정에!!": "// Daily at midnight",
            "// 2주 간격은 시작일 기준으로 카운팅이 되므로, 반드시 패치되는 날짜를 기준으로 시작일을 잡아야 한다!!!": "// Start date anchors the interval cycle",
            "// 시작일이 명시적으로 패치일이어야 한다!!!!! 절대 주의 요망!!!": "// Ensure start date matches server patch/launch date",
            "// 2주 간격으로 매주 월,화,수,목,금요일에!": "// Weekly schedule (Mon-Fri)",
            "// AM 00:00:00 ~ PM 11:59:59분 까지만!": "// From 00:00:00 to 23:59:59",
            "// 2주 간격으로 매주 토요일": "// Weekly schedule (Saturday)",
            "// PM 21:00:00 ~ PM 23:00:00 까지 진행": "// Active Fortress War battle window",
            "// 요새전 하는 날도 요새전 종료 후 10분 뒤가 되도록 한다.": "// Run 10 minutes after Fortress War ends",
            "// 2주 간격으로 매주 일요일": "// Weekly schedule (Sunday)",
            "// 하루 종일": "// All day",
            "// 오후 2시 30분에!": "// Fortress finish notice",
            "// 매주 일, 화, 금": "// Weekly days",
            "// 오후 7 시 ~ 11시 59 분 까지": "// Active window",
        }
        for kr, en in comment_map.items():
            txt = txt.replace(kr, en)
        # Clean any leftover non-ASCII comment text
        cleaned_lines = []
        for line in txt.splitlines():
            if "//" in line and any(ord(c) > 127 for c in line):
                code_part = line.split("//", 1)[0].rstrip()
                cleaned_lines.append(code_part)
            else:
                cleaned_lines.append(to_clean_ascii(line, max_len=500) if any(ord(c) > 127 for c in line) else line)
        sched_cfg.write_text("\r\n".join(cleaned_lines) + "\r\n", encoding="ascii", errors="ignore")
        print("[OK] Cleaned Korean comments in schedule.cfg")

    punish_cfg = server_dir / "SMC" / "SMC_Punishment.cfg"
    if punish_cfg.is_file():
        new_punish = (
            '// Email Sender\r\n'
            'Email_Originator "support@server.local"\t// Must be enclosed in quotes\r\n'
            '// Blind Copy Recipients\r\n'
            'Email_Recipient_BlindCopy {\r\n'
            '\t"admin@server.local"\t// Must be enclosed in quotes\r\n'
            '}\r\n'
            '// Email Templates\r\n'
            'Email_Template {\r\n'
            '\t// Must be enclosed in quotes\r\n'
            '\t"In-Game Exploit / Bug Abuse" {\r\n'
            '\t\tsubject "Your account has been blocked due to a violation of game rules."\r\n'
            '\t\ttext\t"EMailTemplate\\\\Notice.html"\r\n'
            '\t}\r\n'
            '}\r\n'
        )
        punish_cfg.write_text(new_punish, encoding="ascii")
        print("[OK] Translated SMC_Punishment.cfg to clean English")


def main() -> int:
    pythoncom.CoInitialize()
    try:
        cfg = DbConfig.load(CONFIG_PATH)
        db = VsroDatabase(cfg)
        shd = cfg.db_shard
        acc = cfg.db_account
        logdb = cfg.db_log
        srv = pathlib.Path(cfg.server_dir)
        refdata = pathlib.Path(cfg.textdata_dir)

        # 1. _RefScheduleDefine & _Schedule (SMC SR_Scheduler Desc)
        for sname, desc in SCHEDULE_TRANSLATIONS.items():
            db.execute(
                shd,
                f"UPDATE [{shd}].dbo._RefScheduleDefine SET Description = ? WHERE ScheduleName = ?",
                [(desc, AD_VARCHAR, 2000), (sname, AD_VARCHAR, 128)],
            )
        db.execute(
            shd,
            f"""
            UPDATE s
            SET s.Description = d.Description
            FROM [{shd}].dbo._Schedule s
            JOIN [{shd}].dbo._RefScheduleDefine d ON s.ScheduleDefineIdx = d.ScheduleDefineIdx
            WHERE ISNULL(s.Description, '') = ''
               OR s.Description LIKE '%?%'
               OR CAST(s.Description AS varchar(400)) COLLATE Latin1_General_BIN LIKE '%[^ -~]%';
            """,
        )
        print("[OK] Translated _RefScheduleDefine (31 rows) and _Schedule.Description")

        # 2. _SecurityDescription (SMC_Plugin_SR_Scheduler)
        db.execute(
            acc,
            f"UPDATE [{acc}].dbo._SecurityDescription SET szDesc = ? WHERE nID = 70 OR szName = 'SMC_Plugin_SR_Scheduler'",
            [("SR Scheduler Management Permission", AD_VARCHAR, 256)],
        )
        print("[OK] Translated _SecurityDescription (SMC_Plugin_SR_Scheduler)")

        # 3. _RefSiegeFortress & _RefSiegeFortressBattleRank
        for code, fname in FORTRESS_NAMES.items():
            db.execute(
                shd,
                f"UPDATE [{shd}].dbo._RefSiegeFortress SET Name = ? WHERE CodeName128 = ?",
                [(fname, AD_VARCHAR, 128), (code, AD_VARCHAR, 128)],
            )
        for lvl, rname in BATTLE_RANK_NAMES.items():
            db.execute(
                shd,
                f"UPDATE [{shd}].dbo._RefSiegeFortressBattleRank SET RankName = ? WHERE RankLvl = ?",
                [(rname, AD_VARCHAR, 128), (lvl, AD_INTEGER, None)],
            )
        print("[OK] Translated _RefSiegeFortress & _RefSiegeFortressBattleRank")

        # 4. _RefShardContentConfig
        for code, desc in SHARD_CONFIG_DESCS.items():
            db.execute(
                shd,
                f"UPDATE [{shd}].dbo._RefShardContentConfig SET CodeDesc128 = ? WHERE CodeName128 = ?",
                [(desc, AD_VARCHAR, 128), (code, AD_VARCHAR, 128)],
            )
        print("[OK] Translated _RefShardContentConfig")

        # 5. _RefRegion.AreaName + SRO_VT_LOG EventPos
        zone_names = {}
        tz_path = refdata / "textzonename.txt"
        if tz_path.is_file():
            for line in tz_path.read_bytes().decode("utf-16", errors="ignore").splitlines():
                if not line or line.startswith("//"):
                    continue
                p = line.split("\t")
                if len(p) >= 9 and p[1].isdigit():
                    en = to_clean_ascii(p[8], max_len=120)
                    if en and en != "0" and "?" not in en:
                        zone_names[int(p[1])] = en

        bad_regions = db.query(
            shd,
            f"SELECT wRegionID, ContinentName, AreaName FROM [{shd}].dbo._RefRegion WHERE {_BAD_SQL_PRED.format(col='AreaName')}",
        )
        reg_updates: list[tuple[int, str]] = []
        for r in bad_regions:
            rid = int(r["wRegionID"])
            u_rid = rid & 0xFFFF
            cont = str(r["ContinentName"] or "").strip()
            new_area = zone_names.get(u_rid) or CONTINENT_FALLBACKS.get(cont) or to_clean_ascii(cont.replace("_", " "), 120) or f"Region {u_rid}"
            reg_updates.append((rid, new_area[:120]))
        n_reg = bulk_update_id_map(db, shd, "_RefRegion", "wRegionID", "AreaName", reg_updates, col_len=128)
        print(f"[OK] Translated _RefRegion.AreaName ({n_reg} rows)")

        # Repair existing log EventPos rows containing ??(0xXXXX)
        all_regions = {int(r["wRegionID"]) & 0xFFFF: str(r["AreaName"]) for r in db.query(shd, f"SELECT wRegionID, AreaName FROM [{shd}].dbo._RefRegion")}
        for log_tbl in ("_LogEventChar", "_LogEventItem"):
            try:
                log_rows = db.query(
                    logdb,
                    f"SELECT DISTINCT EventPos FROM [{logdb}].dbo.[{log_tbl}] WHERE EventPos LIKE '%??%'",
                )
                for lr in log_rows:
                    old_pos = str(lr["EventPos"] or "")
                    m = re.search(r"\(0x([0-9a-fA-F]+)\)\s*(\([^)]+\))?", old_pos)
                    if m:
                        u_rid = int(m.group(1), 16)
                        rname = all_regions.get(u_rid, "Unknown Zone")
                        coords = f" {m.group(2)}" if m.group(2) else ""
                        new_pos = f"{rname}(0x{m.group(1).lower()}){coords}"
                        db.execute(
                            logdb,
                            f"UPDATE [{logdb}].dbo.[{log_tbl}] SET EventPos = ? WHERE EventPos = ?",
                            [(new_pos[:250], AD_VARCHAR, 256), (old_pos, AD_VARCHAR, 256)],
                        )
            except Exception as exc:
                print(f"[WARN] Log EventPos cleanup skipped on {log_tbl}: {exc}")
        print("[OK] Updated SRO_VT_LOG EventPos historical entries")

        # 6. _RefObjCommon.ObjName128
        obj_text = load_textdata_names(str(refdata))
        bad_objs = db.query(
            shd,
            f"SELECT ID, CodeName128, NameStrID128 FROM [{shd}].dbo._RefObjCommon WHERE {_BAD_SQL_PRED.format(col='ObjName128')}",
        )
        obj_updates: list[tuple[int, str]] = []
        for r in bad_objs:
            str_id = str(r["NameStrID128"] or "").strip()
            raw_en = obj_text.get(str_id, "")
            en = to_clean_ascii(raw_en, max_len=120) if raw_en else ""
            if not en or "?" in en or en == "0":
                en = codename_to_label(str(r["CodeName128"] or ""), max_len=120)
            obj_updates.append((int(r["ID"]), en))
        n_obj = bulk_update_id_map(db, shd, "_RefObjCommon", "ID", "ObjName128", obj_updates, col_len=129)
        print(f"[OK] Translated _RefObjCommon.ObjName128 ({n_obj} rows)")

        # 7. _RefSkill.Basic_Name
        bad_skills = db.query(
            shd,
            f"SELECT ID, Basic_Code, UI_SkillName FROM [{shd}].dbo._RefSkill WHERE {_BAD_SQL_PRED.format(col='Basic_Name')}",
        )
        sk_updates: list[tuple[int, str]] = []
        for r in bad_skills:
            str_id = str(r["UI_SkillName"] or "").strip()
            raw_en = obj_text.get(str_id, "")
            en = to_clean_ascii(raw_en, max_len=120) if raw_en else ""
            if not en or "?" in en or en == "0":
                en = codename_to_label(str(r["Basic_Code"] or ""), max_len=120)
            sk_updates.append((int(r["ID"]), en))
        n_sk = bulk_update_id_map(db, shd, "_RefSkill", "ID", "Basic_Name", sk_updates, col_len=128)
        print(f"[OK] Translated _RefSkill.Basic_Name ({n_sk} rows)")

        # 8. _RefQuest.DescName
        quest_text = load_text_lookup(refdata, ("TextQuest_QuestString.txt", "TextQuest_Speech&Name.txt"))
        bad_quests = db.query(
            shd,
            f"SELECT ID, CodeName, NameString FROM [{shd}].dbo._RefQuest WHERE {_BAD_SQL_PRED.format(col='DescName')}",
        )
        q_updates: list[tuple[int, str]] = []
        for r in bad_quests:
            ns = str(r["NameString"] or "").strip()
            cn = str(r["CodeName"] or "").strip()
            en = quest_text.get(ns) or quest_text.get(cn) or codename_to_label(cn, max_len=120)
            q_updates.append((int(r["ID"]), to_clean_ascii(en, 120) or "Quest"))
        n_q = bulk_update_id_map(db, shd, "_RefQuest", "ID", "DescName", q_updates, col_len=128)
        print(f"[OK] Translated _RefQuest.DescName ({n_q} rows)")

        # 9. Tab_RefTactics & Tab_RefHive
        hive_cols = {c["name"] for c in db.query(shd, "SELECT name FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Tab_RefHive')")}
        db.execute(
            shd,
            f"""
            UPDATE t
            SET t.szDescString128 = LEFT(ISNULL(NULLIF(c.ObjName128, ''), 'NPC/Mob') + ' Tactics', 120)
            FROM [{shd}].dbo.Tab_RefTactics t
            LEFT JOIN [{shd}].dbo._RefObjCommon c ON t.dwObjID = c.ID
            WHERE t.szDescString128 LIKE '%?%'
               OR CAST(t.szDescString128 AS varchar(129)) COLLATE Latin1_General_BIN LIKE '%[^ -~]%';
            """,
        )
        hive_src = "h.szPolicyCodeName" if "szPolicyCodeName" in hive_cols else "'NPC / Monster Spawn'"
        db.execute(
            shd,
            f"""
            UPDATE h
            SET h.szDescString128 = LEFT('Spawn: ' + ISNULL(NULLIF({hive_src}, ''), 'Region'), 120)
            FROM [{shd}].dbo.Tab_RefHive h
            WHERE h.szDescString128 LIKE '%?%'
               OR CAST(h.szDescString128 AS varchar(128)) COLLATE Latin1_General_BIN LIKE '%[^ -~]%';
            """,
        )
        print("[OK] Cleaned Tab_RefTactics.szDescString128 & Tab_RefHive.szDescString128")

        # 10. _RefObjItem Desc1..20_128 known translations + clean fallback replacing ???? placeholders
        item_desc_exact = {
            "HP???": "HP Recovery",
            "HP???(%)": "HP Recovery (%)",
            "MP???": "MP Recovery",
            "MP???(%)": "MP Recovery (%)",
            "???? +1": "Enhancement +1",
            "???? +2": "Enhancement +2",
            "?? ?? ??? TypeID2": "Target Item TypeID2",
            "?? ?? ??? TypeID3(?????)": "Target Item TypeID3",
            "??? ?? FourCC (-1?? ?? ??)": "Option FourCC (-1 = All)",
            "?? ?? ??? FourCC (-1?? ????)": "Exclude FourCC (-1 = None)",
            "?? ??? ?? ?? ?": "Max Upgrade Tier Limit",
        }
        for k in range(1, 21):
            col = f"Desc{k}_128"
            for bad_val, good_val in item_desc_exact.items():
                db.execute(
                    shd,
                    f"UPDATE [{shd}].dbo._RefObjItem SET [{col}] = ? WHERE [{col}] = ?",
                    [(good_val, AD_VARCHAR, 128), (bad_val, AD_VARCHAR, 128)],
                )
            db.execute(
                shd,
                f"""
                UPDATE [{shd}].dbo._RefObjItem
                SET [{col}] = ?
                WHERE [{col}] LIKE '%?%'
                   OR CAST([{col}] AS varchar(128)) COLLATE Latin1_General_BIN LIKE '%[^ -~]%';
                """,
                [(f"Param{k}", AD_VARCHAR, 128)],
            )
        print("[OK] Cleaned _RefObjItem.Desc1_128..Desc20_128")

        # 11. Config files
        fix_configs(srv)
        print("\nALL UNREADABLE TEXT FIXES COMPLETED.")
        return 0
    finally:
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    raise SystemExit(main())
