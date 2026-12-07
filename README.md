# vSRO Server Suite — Administration Console

Complete desktop administration suite for vSRO 1.188 Silkroad Online servers, built with PySide6 and direct SQL Server + live Gateway/Agent protocol integration.

**Copyright © Omar Hamada**  
**WhatsApp & Telegram:** `+79956812813`

---

## Requirements

- **OS:** Windows 10 / 11
- **Python:** 3.11+ (3.12 recommended)
- **Packages:** `PySide6`, `pycryptodome`, `pywin32` (`win32com.client` ADODB / SQLOLEDB)
- **Database:** SQL Server (`SRO_VT_ACCOUNT`, `SRO_VT_SHARD`, `SRO_VT_SHARDLOG`)

---

## Quick Start

1. Double-click **`Launch Admin Tool.bat`** in the workspace root (or run `python app.py` inside `VSRO_Admin_Tool`).
2. On first launch, click **Server & DB Settings** if your SQL Server instance, database names, or Live GM Bridge credentials differ from `config.json`.
3. Click **Test Connection** and **Save**.

---

## Key Features & Tabs

1. **Accounts (Login / Password / Silk)**  
   Create accounts, update MD5 passwords, assign GM/User security ranks, grant Silk / Gift Silk, manage storage gold, and block/unblock accounts.
2. **Characters, Gold & Appearance**  
   Inspect and edit level, stats, SP, gold, PK/job penalties, Zerk/Hwan level, bag/storage sizes, character model/gender, custom waypoints, and instant live GM teleporting.
3. **Items & Equipment (White / Blue Stats)**  
   View inventory, warehouse, and equipped slots; give equipment sets or single items; edit `+` opt level, white stat percentages (`Variance`), and all 12 blue/magic stat slots (`MagParam1..12`).
4. **Skills, Masteries, Buffs & Job**  
   Modify mastery levels, grant/max skills, manage active timed buffs (`_TimedJob`), and inspect/update Trijob profiles.
5. **Live GM Console & Chat**  
   Connect directly to Gateway/Agent as a clientless GM session to run live commands (`/WP`, `/RECALLUSER`, `/MAKEITEM`, `/MOVETOUSER`, `/LOADMONSTER`, notices, world time, invisible/invincible, siege, events) and monitor live chat.
6. **Item / Scroll & F10 Mall**  
   Edit `_RefObjCommon` / `_RefObjItem` definitions, clone existing items/scrolls, and manage Item Mall (`F10`) tabs, packages, and Silk pricing.
7. **Guilds & Fortress War**  
   Edit guild levels/SP/gold, delegate guild masters, and manage fortress ownership and tax ratios.
8. **Monster Drops & Rates**  
   Search monsters and inspect/edit direct drops, drop groups, and drop probabilities.
9. **NPC Cloner & Chat Editor**  
   Clone NPCs, adjust NPC spawn positions, manage shop tabs/goods, and edit localized NPC chat strings.
10. **Schedules & Server Config**  
    View/edit `_Schedule` event windows and `_ShardConfig` parameters.
11. **Game Logs**  
    Query character and item event logs from `SRO_VT_SHARDLOG`.
12. **Server, Backups & Logs**  
    Start/stop server executables, check TCP port health (`15779`, `15881`–`15885`, etc.), inspect fatal logs and `.dmp` crash dumps, and back up/restore SQL databases.

---

## Important Best Practices

- **Online Safety Guard:** Always make sure a character is logged out before editing inventory items, gold, or stats directly in SQL. `SR_GameServer` caches live character data in memory and overwrites DB changes on logout.
- **Catalog Cache (`F5` vs `Ctrl+F5`):** Item and magic option catalogs are cached in `cache/db_cache.json` for fast startup. Use **`Ctrl+F5`** after adding new custom items or editing reference tables in SQL.
- **Sync DB -> Media.pk2:** Close `sro_client.exe` before patching `Media.pk2`. Ensure `SR_Db2Media-1.0.2.0.bin/Settings.json` and localized text files (`textdata_object.txt`, `textdata_equip&skill.txt`) match your database rows before syncing.

---

**Copyright © Omar Hamada** | Support: WhatsApp & Telegram **+79956812813**
