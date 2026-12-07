"""Silkroad Online (vSRO) game-meaning translators and encoders for DB fields."""

from __future__ import annotations

from typing import Any

# Account permission roles (TB_User.sec_primary / sec_content)
GAME_ROLES = {
    3: "Player (Normal Account)",
    6: "Game Master (GM)",
    7: "Head Game Master (GM Leader)",
    2: "Content Administrator",
    1: "Developer / Super Admin (Full GM)",
    5: "Game Monitor",
    4: "Content Marketer",
    10: "Test Account",
}

# Knighthood / Berserker titles (_Char.HwanLevel)
HWAN_TITLES = {
    0: "0 - None (No Knighthood)",
    1: "1 - Captain (CH) / Knight (EU)",
    2: "2 - General (CH) / Baronet (EU)",
    3: "3 - Senior General (CH) / Baron (EU)",
    4: "4 - Chief General (CH) / Count (EU)",
    5: "5 - Vice General Lord (CH) / Marquis (EU)",
    6: "6 - General Lord (CH) / Duke (EU)",
}

# Skill Masteries (_RefSkillMastery.ID -> (Friendly Name, Race 'CH' or 'EU'))
MASTERY_INFO: dict[int, tuple[str, str]] = {
    257: ("Bicheon (Sword & Shield)", "CH"),
    258: ("Heuksal (Spear & Glavie)", "CH"),
    259: ("Pacheon (Bow)", "CH"),
    273: ("Cold (Ice)", "CH"),
    274: ("Lightning", "CH"),
    275: ("Fire", "CH"),
    276: ("Force (Healing & Buffs)", "CH"),
    513: ("Warrior", "EU"),
    514: ("Wizard", "EU"),
    515: ("Rogue", "EU"),
    516: ("Warlock", "EU"),
    517: ("Bard", "EU"),
    518: ("Cleric", "EU"),
}

# Exact _RefTeleport coordinates for Town Teleport presets: Label -> (RegionID, X, Y, Z, WorldID)
TOWN_TELEPORTS: dict[str, tuple[int, float, float, float, int]] = {
    "Jangan (Town Center)": (25000, 969.0, 0.0, 1369.0, 1),
    "Donwhang (Town Center)": (26265, 957.0, -80.0, 1508.0, 1),
    "Hotan (Town Center)": (23687, 1138.0, 250.0, 153.0, 1),
    "Constantinople (Town Center)": (26959, 950.0, 84.0, 1070.0, 1),
    "Samarkand (Town Center)": (27244, 270.0, 180.0, 1421.0, 1),
    "Alexandria North": (23088, 663.0, 863.0, 526.0, 1),
    "Alexandria South": (23603, 111.0, 1537.0, 524.0, 1),
}

JOB_TYPES: dict[int, str] = {
    0: "0 - None (No Job)",
    1: "1 - Trader (Merchant)",
    2: "2 - Thief (Robber)",
    3: "3 - Hunter (Ranger)",
}

LOG_CHAR_EVENTS: dict[int, str] = {
    4: "Login / Enter World",
    6: "Logout / Leave World",
    9: "Teleported",
    11: "Level Up",
    12: "Died",
    22: "Created Character",
    24: "Deleted Character",
}

LOG_ITEM_OPS: dict[int, str] = {
    1: "NPC Buy",
    2: "NPC Sell",
    3: "Player Drop",
    4: "Player Pickup",
    6: "Alchemy / Upgrade",
    10: "Move Slot",
    16: "Exchange / Trade",
    19: "Storage Chest Deposit",
    20: "Storage Chest Withdraw",
    30: "Monster Drop / Pickup",
    33: "Equipped / Unequipped",
    35: "Item Destroyed",
    80: "Consumable / Stone Used",
    101: "Skill Used / Buff Scroll",
    125: "Duration Effect Applied",
}

# Storage container names
STORAGE_NAMES = {
    0: "Character Inventory (Equipped + Bag)",
    1: "Account Storage Chest (Warehouse)",
    3: "Avatar & Devil's Spirit Slots",
}

# Equipped inventory slots (0..12)
EQUIP_SLOT_NAMES = {
    0: "Head (Helmet)",
    1: "Chest (Armor)",
    2: "Shoulders",
    3: "Hands (Gauntlets)",
    4: "Legs (Greaves)",
    5: "Feet (Boots)",
    6: "Weapon",
    7: "Shield",
    8: "Job Suit",
    9: "Earring",
    10: "Necklace",
    11: "Ring (Left)",
    12: "Ring (Right)",
}

AVATAR_SLOT_NAMES = {
    0: "Avatar Hat",
    1: "Avatar Dress",
    2: "Avatar Attachment",
    3: "Avatar Flag",
    4: "Devil's Spirit / Wing",
}

# White Stat (Variance) 5-bit field layouts per equipment category: (Game Name, bit_shift)
VARIANCE_LAYOUTS: dict[str, list[tuple[str, int]]] = {
    "weapon": [
        ("Durability", 0),
        ("Phy. Reinforce", 5),
        ("Mag. Reinforce", 10),
        ("Attack Rate (Hit)", 15),
        ("Phy. Attack Power", 20),
        ("Mag. Attack Power", 25),
        ("Critical", 30),
    ],
    "shield": [
        ("Durability", 0),
        ("Phy. Reinforce", 5),
        ("Mag. Reinforce", 10),
        ("Blocking Ratio", 15),
        ("Phy. Defense", 20),
        ("Mag. Defense", 25),
    ],
    "armor": [
        ("Durability", 0),
        ("Phy. Reinforce", 5),
        ("Mag. Reinforce", 10),
        ("Phy. Defense", 15),
        ("Mag. Defense", 20),
        ("Parry Ratio", 25),
    ],
    "accessory": [
        ("Phy. Absorption", 0),
        ("Mag. Absorption", 5),
    ],
}

# Translation table for _RefMagicOpt.MOptName128 -> (Friendly Name, Unit/Suffix, Group)
# Units: "pts" -> "+N", "pct" -> "+N%", "pct_raw" -> "N%", "times" -> "N time(s)",
#        "dec_pct" -> "-N% Max Durability", "flag" -> "Enabled"
MAGIC_OPT_INFO: dict[str, tuple[str, str, str]] = {
    "MATTR_STR": ("Strength (STR)", "pts", "Core Stats"),
    "MATTR_INT": ("Intelligence (INT)", "pts", "Core Stats"),
    "MATTR_HP": ("HP Increase", "pts", "Core Stats"),
    "MATTR_MP": ("MP Increase", "pts", "Core Stats"),
    "MATTR_DUR": ("Maximum Durability Increase", "pct", "Equipment Stats"),
    "MATTR_HR": ("Attack Rate (Hit Ratio)", "pct", "Equipment Stats"),
    "MATTR_ER": ("Parry Rate (Evasion)", "pct", "Equipment Stats"),
    "MATTR_CRITICAL": ("Critical Rate", "pts", "Equipment Stats"),
    "MATTR_BLOCKRATE": ("Blocking Rate (Shield)", "pts", "Equipment Stats"),
    "MATTR_EVADE_BLOCK": ("Ignore Blocking (Discipline)", "pct", "Equipment Stats"),
    "MATTR_EVADE_CRITICAL": ("Critical Evade (Penetration)", "pct", "Equipment Stats"),
    "MATTR_REGENHPMP": ("HP/MP Potion Recovery", "pct", "Equipment Stats"),
    "MATTR_ATHANASIA": ("Immortal (Protects from destroy)", "times", "Alchemy Protection"),
    "MATTR_ASTRAL": ("Astral (Protects + value)", "times", "Alchemy Protection"),
    "MATTR_LUCK": ("Lucky (Alchemy success rate)", "times", "Alchemy Protection"),
    "MATTR_SOLID": ("Steady (Prevents durability drop)", "times", "Alchemy Protection"),
    "MATTR_APE": ("Anti-Assimilation (Attribute Shield)", "times", "Alchemy Protection"),
    "MATTR_REPAIR": ("Available Repairs Remaining", "times", "Durability & Repair"),
    "MATTR_DEC_MAXDUR": ("Max Durability Penalty (Repair Wear)", "dec_pct", "Durability & Repair"),
    "MATTR_NOT_REPARABLE": ("Unrepairable Item", "flag", "Durability & Repair"),
    "MATTR_REINFORCE_ITEM": ("Item Reinforcement", "pts", "Special"),
    "MATTR_RESIST_BURN": ("Burn Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_FROSTBITE": ("Freezing / Frostbite Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_ESHOCK": ("Electric Shock Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_POISON": ("Poison Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_ZOMBIE": ("Zombie Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_STUN": ("Stun Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_SLEEP": ("Sleep Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_FEAR": ("Fear Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_DISEASE": ("Disease Resistance", "pct", "Status Resistance"),
    "MATTR_RESIST_CSMP": ("Combustion Resistance", "pct", "Status Resistance"),
    # Set Blues (Roc / Egyptian Set)
    "MATTR_STR_SET": ("Set Bonus: Strength (STR)", "pts", "Set Bonus Blues"),
    "MATTR_INT_SET": ("Set Bonus: Intelligence (INT)", "pts", "Set Bonus Blues"),
    "MATTR_HP_SET": ("Set Bonus: HP Increase", "pts", "Set Bonus Blues"),
    "MATTR_MP_SET": ("Set Bonus: MP Increase", "pts", "Set Bonus Blues"),
    "MATTR_DUR_SET": ("Set Bonus: Max Durability", "pct", "Set Bonus Blues"),
    "MATTR_ER_SET": ("Set Bonus: Parry Rate", "pct", "Set Bonus Blues"),
    "MATTR_LUCK_SET": ("Set Bonus: Lucky", "times", "Set Bonus Blues"),
    "MATTR_RESIST_ALL_SET": ("Set Bonus: All Status Resistances", "pct", "Set Bonus Blues"),
    "MATTR_REINFORCE_ITEM_SET": ("Set Bonus: Reinforcement", "pct", "Set Bonus Blues"),
    # Avatar Dress / Hat / Attachment Blues
    "MATTR_AVATAR_STR": ("Avatar: Strength (STR)", "pts", "Avatar Options"),
    "MATTR_AVATAR_STR_2": ("Avatar: Strength (STR) (Slot 2)", "pts", "Avatar Options"),
    "MATTR_AVATAR_STR_3": ("Avatar: Strength (STR) (Slot 3)", "pts", "Avatar Options"),
    "MATTR_AVATAR_STR_4": ("Avatar: Strength (STR) (Slot 4)", "pts", "Avatar Options"),
    "MATTR_AVATAR_INT": ("Avatar: Intelligence (INT)", "pts", "Avatar Options"),
    "MATTR_AVATAR_INT_2": ("Avatar: Intelligence (INT) (Slot 2)", "pts", "Avatar Options"),
    "MATTR_AVATAR_INT_3": ("Avatar: Intelligence (INT) (Slot 3)", "pts", "Avatar Options"),
    "MATTR_AVATAR_INT_4": ("Avatar: Intelligence (INT) (Slot 4)", "pts", "Avatar Options"),
    "MATTR_AVATAR_LUCK": ("Avatar: Luck Increase", "pct", "Avatar Options"),
    "MATTR_AVATAR_LUCK_2": ("Avatar: Luck Increase (Slot 2)", "pct", "Avatar Options"),
    "MATTR_AVATAR_LUCK_3": ("Avatar: Luck Increase (Slot 3)", "pct", "Avatar Options"),
    "MATTR_AVATAR_LUCK_4": ("Avatar: Luck Increase (Slot 4)", "pct", "Avatar Options"),
    "MATTR_AVATAR_MDIA": ("Avatar: Ignore Monster Defense", "times", "Avatar Options"),
    "MATTR_AVATAR_MDIA_2": ("Avatar: Ignore Monster Defense (Slot 2)", "times", "Avatar Options"),
    "MATTR_AVATAR_MDIA_3": ("Avatar: Ignore Monster Defense (Slot 3)", "times", "Avatar Options"),
    "MATTR_AVATAR_MDIA_4": ("Avatar: Ignore Monster Defense (Slot 4)", "times", "Avatar Options"),
    "MATTR_AVATAR_HP": ("Avatar: HP Increase", "pts", "Avatar Options"),
    "MATTR_AVATAR_MP": ("Avatar: MP Increase", "pts", "Avatar Options"),
    "MATTR_AVATAR_HR": ("Avatar: Attack Rate Increase", "pct", "Avatar Options"),
    "MATTR_AVATAR_ER": ("Avatar: Parry Rate Increase", "pct", "Avatar Options"),
    "MATTR_AVATAR_DRUA": ("Avatar: Damage Increase", "pct", "Avatar Options"),
    "MATTR_AVATAR_DARA": ("Avatar: Damage Absorption", "pct", "Avatar Options"),
    "MATTR_AVATAR_HPRG": ("Avatar: HP Recovery", "pct", "Avatar Options"),
    "MATTR_AVATAR_MPRG": ("Avatar: MP Recovery", "pct", "Avatar Options"),
    "MATTR_STR_AVATAR": ("Avatar Extra: Strength (STR)", "pts", "Avatar Options"),
    "MATTR_INT_AVATAR": ("Avatar Extra: Intelligence (INT)", "pts", "Avatar Options"),
    # Devil's Spirit (Nasrun) Blues
    "MATTR_NASRUN_UMDU": ("Devil's Spirit: Unique Monster Damage", "pct", "Devil's Spirit"),
    "MATTR_NASRUN_HPNA": ("Devil's Spirit: HP Increase", "pct", "Devil's Spirit"),
    "MATTR_NASRUN_MPNA": ("Devil's Spirit: MP Increase", "pct", "Devil's Spirit"),
    "MATTR_NASRUN_BLOCKRATE": ("Devil's Spirit: Blocking Rate", "pts", "Devil's Spirit"),
    # Job Suit Blues
    "MATTR_STR_3JOB": ("Job Suit: Strength (STR)", "pts", "Job Suit Options"),
    "MATTR_INT_3JOB": ("Job Suit: Intelligence (INT)", "pts", "Job Suit Options"),
    "MATTR_TRADE_STR": ("Job Suit: Strength (STR) (Tier 1)", "pts", "Job Suit Options"),
    "MATTR_TRADE_STR_2": ("Job Suit: Strength (STR) (Tier 2)", "pts", "Job Suit Options"),
    "MATTR_TRADE_STR_3": ("Job Suit: Strength (STR) (Tier 3)", "pts", "Job Suit Options"),
    "MATTR_TRADE_INT": ("Job Suit: Intelligence (INT) (Tier 1)", "pts", "Job Suit Options"),
    "MATTR_TRADE_INT_2": ("Job Suit: Intelligence (INT) (Tier 2)", "pts", "Job Suit Options"),
    "MATTR_TRADE_INT_3": ("Job Suit: Intelligence (INT) (Tier 3)", "pts", "Job Suit Options"),
    "MATTR_TRADE_HP": ("Job Suit: HP Increase (Tier 1)", "pts", "Job Suit Options"),
    "MATTR_TRADE_HP_2": ("Job Suit: HP Increase (Tier 2)", "pts", "Job Suit Options"),
    "MATTR_TRADE_HP_3": ("Job Suit: HP Increase (Tier 3)", "pts", "Job Suit Options"),
    "MATTR_TRADE_MP": ("Job Suit: MP Increase (Tier 1)", "pts", "Job Suit Options"),
    "MATTR_TRADE_MP_2": ("Job Suit: MP Increase (Tier 2)", "pts", "Job Suit Options"),
    "MATTR_TRADE_MP_3": ("Job Suit: MP Increase (Tier 3)", "pts", "Job Suit Options"),
}

_WEAPON_TYPES = {
    2: "CH Sword",
    3: "CH Blade",
    4: "CH Spear",
    5: "CH Glavie",
    6: "CH Bow",
    7: "EU 1H Sword",
    8: "EU 2H Sword",
    9: "EU Dual Axe",
    10: "EU Warlock Rod",
    11: "EU Two-Handed Staff",
    12: "EU Crossbow",
    13: "EU Dagger",
    14: "EU Harp",
    15: "EU Cleric Rod",
    16: "Fortress Hammer / Axe",
}

_ACC_TYPES = {1: "Earring", 2: "Necklace", 3: "Ring"}


def describe_slot(storage_type: int, slot: int) -> str:
    """Return human-friendly slot description for Inventory, Chest, or Avatar slots."""
    if storage_type == 0:
        if slot in EQUIP_SLOT_NAMES:
            return f"Equipped: {EQUIP_SLOT_NAMES[slot]}"
        bag_num = slot - 12
        page = ((bag_num - 1) // 32) + 1
        return f"Bag #{bag_num} (Page {page})"
    if storage_type == 1:
        num = slot + 1
        page = (slot // 30) + 1
        return f"Chest #{num} (Page {page})"
    if storage_type == 3:
        return AVATAR_SLOT_NAMES.get(slot, f"Avatar Slot {slot + 1}")
    return f"Slot {slot}"


def get_item_degree(row: dict[str, Any]) -> int:
    """Compute Silkroad Degree (1..12) from ItemClass for equipment."""
    if int(row.get("TypeID2") or 0) != 1:
        return 0
    ic = int(row.get("ItemClass") or 0)
    if ic <= 0:
        return 0
    return max(1, (ic + 2) // 3)


def get_item_rarity(row: dict[str, Any]) -> str:
    """Return Silkroad rarity label (Normal, Seal of Star/Moon/Sun/Nova, Set, Legend)."""
    rarity = int(row.get("Rarity") or 0)
    code = (row.get("CodeName128") or "").upper()
    deg = get_item_degree(row)

    if rarity == 7 or "_LEGEND" in code:
        return "Legend"
    if "_C_RARE" in code:
        return "Seal of Sun"
    if "_B_RARE" in code:
        return "Seal of Moon"
    if "_A_RARE" in code:
        if deg >= 11 and "_SET_" not in code:
            return "Seal of Nova"
        return "Seal of Star"
    if rarity == 6:
        if "ROC_" in code:
            return "Roc Set"
        if "_SET_B_RARE" in code or "_SET_A_RARE" in code:
            return "Egyptian Set (Rare)"
        return "Rare Set"
    if rarity == 3:
        return "Egyptian Set"
    if rarity == 2:
        return "Seal (SOX)"
    return "Normal"


def get_item_category(row: dict[str, Any]) -> str:
    """Translate TypeID2/TypeID3/TypeID4 into a Silkroad item category."""
    t2 = int(row.get("TypeID2") or 0)
    t3 = int(row.get("TypeID3") or 0)
    t4 = int(row.get("TypeID4") or 0)
    code = (row.get("CodeName128") or "").upper()

    if t2 == 1:
        if t3 == 6:
            return _WEAPON_TYPES.get(t4, "Weapon")
        if t3 == 4:
            return "CH Shield" if t4 == 1 else "EU Shield"
        if t3 in (1, 2, 3):
            armor_map = {1: "CH Garment", 2: "CH Protector", 3: "CH Armor"}
            return armor_map[t3]
        if t3 in (9, 10, 11):
            armor_map = {9: "EU Robe", 10: "EU Light Armor", 11: "EU Heavy Armor"}
            return armor_map[t3]
        if t3 in (5, 12):
            return _ACC_TYPES.get(t4, "Accessory")
        if t3 == 7:
            return "Job Suit"
        if t3 == 13:
            return "Avatar Dress / Hat"
        if t3 == 14:
            return "Devil's Spirit / Accessory"
        return "Equipment"

    if t2 == 2:
        if t3 == 1:
            if t4 == 1:
                return "Attack / Growth Pet"
            if t4 == 2:
                return "Pick Pet (Ability)"
            return "Pet / Mount / Vehicle"
        if t3 == 2:
            return "Trade / Transport"
        return "Summon / Pet"

    if t2 == 3:
        if t3 == 1:
            return "HP / MP / Vigor Potion"
        if t3 == 2:
            return "Abnormal Status Pill"
        if t3 == 3:
            return "Return / Scroll"
        if t3 == 4:
            return "Arrow / Bolt"
        if t3 == 5:
            return "Gold / Currency"
        if t3 == 11:
            if t4 == 1 or "MAGICSTONE" in code:
                return "Magic Stone (Blue)"
            if t4 == 2 or "ATTRSTONE" in code:
                return "Attribute Stone (White)"
            if t4 == 3 or "TABLET" in code:
                return "Alchemy Tablet"
            if t4 == 5 or "ELEMENT" in code:
                return "4 Elements Material"
            if t4 == 10 or "REINFORCE" in code or "ELIXIR" in code:
                return "Elixir / Powder"
            return "Alchemy / Socket"
        if t3 == 12:
            return "Guild / Fortress / Ticket"
        if t3 == 13:
            return "Buff / Premium / Utility"
        if t3 == 14:
            return "Magic Pop / Gacha"
        return "Consumable / Misc"
    return "Other"


def get_variance_kind(type_id2: int, type_id3: int) -> str | None:
    """Return variance layout key ('weapon', 'shield', 'armor', 'accessory') or None."""
    if type_id2 != 1:
        return None
    if type_id3 == 6:
        return "weapon"
    if type_id3 == 4:
        return "shield"
    if type_id3 in (1, 2, 3, 9, 10, 11):
        return "armor"
    if type_id3 in (5, 12):
        return "accessory"
    return None


def decode_variance(variance: int, type_id2: int, type_id3: int) -> list[tuple[str, int, int]]:
    """Decode 64-bit Variance into [(label, percent_0_to_100, raw_5bit_0_to_31)]."""
    kind = get_variance_kind(type_id2, type_id3)
    if not kind:
        return []
    val = int(variance or 0)
    result: list[tuple[str, int, int]] = []
    for label, shift in VARIANCE_LAYOUTS[kind]:
        raw_5bit = (val >> shift) & 0x1F
        pct = min(100, max(0, round(raw_5bit * 100 / 31)))
        result.append((label, pct, raw_5bit))
    return result


def encode_variance(
    percentages: list[int],
    type_id2: int,
    type_id3: int,
    base_variance: int = 0,
) -> int:
    """Encode list of 0..100 percentages back into 64-bit Silkroad Variance."""
    kind = get_variance_kind(type_id2, type_id3)
    if not kind:
        return int(base_variance or 0)
    layout = VARIANCE_LAYOUTS[kind]
    val = int(base_variance or 0)
    for idx, (_label, shift) in enumerate(layout):
        pct = percentages[idx] if idx < len(percentages) else 0
        pct = min(100, max(0, int(pct)))
        raw_5bit = min(31, max(0, round(pct * 31 / 100)))
        val &= ~(0x1F << shift)
        val |= raw_5bit << shift
    return val


def summarize_variance(variance: int, type_id2: int, type_id3: int) -> str:
    """Return short player-readable summary of equipment White Stats %."""
    stats = decode_variance(variance, type_id2, type_id3)
    if not stats:
        return "-" if type_id2 != 1 else "N/A"
    pcts = [pct for _lbl, pct, _raw in stats]
    if all(p == 0 for p in pcts):
        return "0% (Base)"
    if all(p == 100 for p in pcts):
        return "100% (Max White Stats)"
    avg = round(sum(pcts) / len(pcts))
    return f"Avg {avg}% (" + ", ".join(f"{lbl.split()[0]} {pct}%" for lbl, pct, _ in stats[:3]) + ")"


def format_magic_value(opt_name: str, val: int) -> str:
    """Format a magic option's integer value with its in-game unit."""
    _title, unit, _group = MAGIC_OPT_INFO.get(opt_name, (opt_name, "pts", "Other"))
    if unit == "pct":
        return f"+{val}%"
    if unit == "dec_pct":
        return f"-{val}% Max Durability"
    if unit == "times":
        return f"{val} time(s)"
    if unit == "flag":
        return "Active"
    return f"+{val}"


def get_magic_option_label(opt_name: str) -> str:
    """Return friendly Silkroad name for an internal MATTR_* code."""
    return MAGIC_OPT_INFO.get(opt_name, (opt_name, "pts", "Other"))[0]


def get_magic_option_range(opt_row: dict[str, Any] | None) -> tuple[int, int]:
    """Extract typical min/max in-game value range from _RefMagicOpt Param2..Param4."""
    if not opt_row:
        return (0, 2000)
    vals: list[int] = []
    for col in ("Param2", "Param3", "Param4"):
        p = int(opt_row.get(col) or 0)
        hi = (p >> 16) & 0xFFFF
        lo = p & 0xFFFF
        # Ignore packed ASCII strings like 'notr' (29741/26996)
        if 0 < hi < 5000:
            vals.append(hi)
        if 0 < lo < 5000:
            vals.append(lo)
    if not vals:
        return (1, 100)
    return (min(vals), max(vals))


def decode_mag_param(raw_val: int, opt_by_id: dict[int, dict[str, Any]]) -> dict[str, Any] | None:
    """Decode a 64-bit MagParam integer into {opt_id, opt_name, degree, value, text, range}."""
    raw = int(raw_val or 0)
    if raw == 0:
        return None
    opt_id = raw & 0xFFFFFFFF
    val = raw >> 32
    ref = opt_by_id.get(opt_id)
    if not ref:
        return {
            "opt_id": opt_id,
            "opt_name": "",
            "degree": 0,
            "value": val,
            "friendly_name": f"Unknown Option (ID {opt_id})",
            "text": f"Unknown Option #{opt_id} = {val}",
            "min_val": 0,
            "max_val": 99999,
        }
    opt_name = ref["MOptName128"]
    deg = int(ref.get("MLevel") or 0)
    friendly = get_magic_option_label(opt_name)
    val_str = format_magic_value(opt_name, val)
    mn, mx = get_magic_option_range(ref)
    return {
        "opt_id": opt_id,
        "opt_name": opt_name,
        "degree": deg,
        "value": val,
        "friendly_name": friendly,
        "text": f"{friendly}: {val_str}",
        "min_val": mn,
        "max_val": mx,
    }


def summarize_mag_params(item_row: dict[str, Any], opt_by_id: dict[int, dict[str, Any]]) -> str:
    """Summarize all active blue options on an item into readable text."""
    parts: list[str] = []
    for i in range(1, 13):
        raw = int(item_row.get(f"MagParam{i}") or 0)
        if raw:
            dec = decode_mag_param(raw, opt_by_id)
            if dec:
                parts.append(dec["text"])
    if not parts:
        return "None"
    if len(parts) <= 2:
        return ", ".join(parts)
    return f"{len(parts)} Blues: " + ", ".join(parts[:2]) + ", ..."


def format_char_model_name(code: str) -> tuple[str, str, str]:
    """Parse CHAR_CH_MAN_ADVENTURER -> (race 'CH'/'EU', gender 'Male'/'Female', friendly label)."""
    c = (code or "").strip().upper()
    race = "EU" if "_EU_" in c else "CH"
    gender = "Female" if "_WOMAN_" in c else "Male"
    race_lbl = "European" if race == "EU" else "Chinese"
    style = c.split("_")[-1].capitalize() if "_" in c else c
    return race, gender, f"{race_lbl} {gender} - {style}"
