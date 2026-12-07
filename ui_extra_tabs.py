"""Extra Admin Tool UI dialogs and tabs: Equipment Set Builder, Masteries/Skills/Job, Guilds/Fortress, Schedules, and Logs."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from db_tools import VsroAdminTools
from game_translator import (
    JOB_TYPES,
    LOG_CHAR_EVENTS,
    LOG_ITEM_OPS,
    MASTERY_INFO,
    STORAGE_NAMES,
)

SORT_KEY_ROLE = Qt.UserRole + 1


class _SortableItem(QTableWidgetItem):
    """Sortable table item matching SortableTableItem in app.py."""

    def __lt__(self, other: QTableWidgetItem) -> bool:
        k1 = self.data(SORT_KEY_ROLE)
        k2 = other.data(SORT_KEY_ROLE)
        if k1 is not None and k2 is not None:
            try:
                return k1 < k2
            except TypeError:
                return str(k1).lower() < str(k2).lower()
        return self.text().lower() < other.text().lower()


def mk_item(
    text: str,
    user_data: Any = None,
    align_right: bool = False,
    tooltip: str = "",
    sort_key: Any = None,
) -> QTableWidgetItem:
    item = _SortableItem(text)
    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
    if user_data is not None:
        item.setData(Qt.UserRole, user_data)
    if sort_key is not None:
        item.setData(SORT_KEY_ROLE, sort_key)
    if align_right:
        item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    if tooltip:
        item.setToolTip(tooltip)
    return item


class EquipmentSetDialog(QDialog):
    """One-click dialog to give a complete Armor + Weapon + Shield + Accessory set."""

    def __init__(
        self,
        tools: VsroAdminTools,
        magic_opt_by_name: dict[str, list[dict[str, Any]]],
        char_id: int,
        char_name: str,
        user_jid: int,
        default_storage: int = 0,
        default_race: str = "CH",
        default_gender: str = "M",
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.tools = tools
        self.magic_opt_by_name = magic_opt_by_name
        self.char_id = char_id
        self.user_jid = user_jid
        self.setWindowTitle(f"Give Complete Equipment Set - {char_name}")
        self.resize(500, 460)

        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.cmb_storage = QComboBox()
        self.cmb_storage.addItem(STORAGE_NAMES[0], 0)
        self.cmb_storage.addItem(STORAGE_NAMES[1], 1)
        idx = self.cmb_storage.findData(0 if default_storage == 3 else default_storage)
        if idx >= 0:
            self.cmb_storage.setCurrentIndex(idx)

        self.cmb_race = QComboBox()
        self.cmb_race.addItem("Chinese (CH)", "CH")
        self.cmb_race.addItem("European (EU)", "EU")
        self.cmb_race.setCurrentIndex(1 if default_race == "EU" else 0)
        self.cmb_race.currentIndexChanged.connect(self._on_race_changed)

        self.cmb_gender = QComboBox()
        self.cmb_gender.addItem("Male", "M")
        self.cmb_gender.addItem("Female", "W")
        self.cmb_gender.setCurrentIndex(1 if default_gender.upper() == "W" else 0)

        self.sp_degree = QSpinBox()
        self.sp_degree.setRange(1, 11)
        self.sp_degree.setValue(10)
        self.sp_degree.setSuffix("D")

        self.cmb_rarity = QComboBox()
        for r in ("Seal of Sun", "Seal of Moon", "Seal of Star", "Normal"):
            self.cmb_rarity.addItem(r, r)

        self.cmb_armor = QComboBox()
        self.cmb_weapon = QComboBox()
        self.chk_shield = QCheckBox("Include Shield")
        self.chk_shield.setChecked(True)
        self.chk_acc = QCheckBox("Include Accessories (Earring, Necklace, 2x Ring)")
        self.chk_acc.setChecked(True)

        self.sp_plus = QSpinBox()
        self.sp_plus.setRange(0, 25)
        self.sp_plus.setPrefix("+")
        self.sp_plus.setValue(7)

        self.sp_white = QSpinBox()
        self.sp_white.setRange(0, 100)
        self.sp_white.setSuffix("%")
        self.sp_white.setValue(100)

        self.chk_blues = QCheckBox("Add Max Blue Options (STR/INT, Dur, Hit/Parry, Immortal, Astral, Lucky...)")
        self.chk_blues.setChecked(True)

        form.addRow("Send To:", self.cmb_storage)
        form.addRow("Race:", self.cmb_race)
        form.addRow("Armor Gender:", self.cmb_gender)
        form.addRow("Degree Tier:", self.sp_degree)
        form.addRow("Seal / Rarity:", self.cmb_rarity)
        form.addRow("Armor Set Type:", self.cmb_armor)
        form.addRow("Weapon:", self.cmb_weapon)
        form.addRow("", self.chk_shield)
        form.addRow("", self.chk_acc)
        form.addRow("Enhancement Plus:", self.sp_plus)
        form.addRow("White Stats Quality:", self.sp_white)
        form.addRow("", self.chk_blues)
        layout.addLayout(form)

        self.lbl_status = QLabel("Make sure the character has ~12 empty slots in Inventory or Chest.")
        self.lbl_status.setWordWrap(True)
        layout.addWidget(self.lbl_status)

        btns = QHBoxLayout()
        btn_go = QPushButton("Give Full Set Now")
        btn_go.setProperty("accent", True)
        btn_go.clicked.connect(self._give_set)
        btn_close = QPushButton("Close")
        btn_close.clicked.connect(self.reject)
        btns.addWidget(btn_go)
        btns.addWidget(btn_close)
        layout.addLayout(btns)

        self._on_race_changed()

    def _on_race_changed(self) -> None:
        race = self.cmb_race.currentData()
        self.cmb_armor.clear()
        self.cmb_weapon.clear()
        if race == "CH":
            self.cmb_armor.addItem("Armor (Heavy)", "HEAVY")
            self.cmb_armor.addItem("Protector (Light)", "LIGHT")
            self.cmb_armor.addItem("Garment (Clothes)", "CLOTHES")
            for lbl, code in (
                ("Blade (One-Handed)", "BLADE"),
                ("Sword (One-Handed)", "SWORD"),
                ("Glavie (Two-Handed)", "TBLADE"),
                ("Spear (Two-Handed)", "SPEAR"),
                ("Bow", "BOW"),
                ("(No Weapon)", "NONE"),
            ):
                self.cmb_weapon.addItem(lbl, code)
        else:
            self.cmb_armor.addItem("Heavy Armor", "HEAVY")
            self.cmb_armor.addItem("Light Armor", "LIGHT")
            self.cmb_armor.addItem("Robe (Clothes)", "CLOTHES")
            for lbl, code in (
                ("One-Handed Sword", "SWORD"),
                ("Two-Handed Sword", "TSWORD"),
                ("Dual Axe", "AXE"),
                ("Dagger", "DAGGER"),
                ("Crossbow", "CROSSBOW"),
                ("Two-Handed Staff", "TSTAFF"),
                ("Warlock Rod (Dark Staff)", "DARKSTAFF"),
                ("Cleric Rod", "STAFF"),
                ("Harp", "HARP"),
                ("(No Weapon)", "NONE"),
            ):
                self.cmb_weapon.addItem(lbl, code)

    def _give_set(self) -> None:
        st = int(self.cmb_storage.currentData())
        if st == 1 and self.user_jid <= 0:
            QMessageBox.warning(self, "No Account", "Character has no linked Account for Storage Chest.")
            return
        try:
            res = self.tools.give_equipment_set(
                storage_type=st,
                char_id=self.char_id,
                user_jid=self.user_jid,
                race=self.cmb_race.currentData(),
                gender=self.cmb_gender.currentData(),
                degree=self.sp_degree.value(),
                rarity=self.cmb_rarity.currentData(),
                armor_type=self.cmb_armor.currentData(),
                weapon_code=self.cmb_weapon.currentData(),
                include_shield=self.chk_shield.isChecked(),
                include_acc=self.chk_acc.isChecked(),
                opt_level=self.sp_plus.value(),
                white_pct=self.sp_white.value(),
                add_full_blues=self.chk_blues.isChecked(),
                magic_opt_by_name=self.magic_opt_by_name,
            )
            msg = f"Delivered {len(res['added'])} item(s)."
            if res["missing"]:
                msg += f" Missing templates for: {', '.join(res['missing'])}."
            self.lbl_status.setText(msg)
            QMessageBox.information(self, "Equipment Set Delivered", msg)
        except Exception as exc:
            QMessageBox.critical(self, "Give Set Failed", str(exc))


class SkillsMasteryJobTab(QWidget):
    """Tab for Mastery Level Up, Max Skills, Reset Skills, and Trader/Thief/Hunter Job editing."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self.mastery_spins: dict[int, QSpinBox] = {}
        self.current_char: dict[str, Any] | None = None
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)

        top = QHBoxLayout()
        self.cmb_char = QComboBox()
        self.cmb_char.currentIndexChanged.connect(self.load_character_skills_and_job)
        btn_reload = QPushButton("Reload Selected Character")
        btn_reload.clicked.connect(self.load_character_skills_and_job)
        top.addWidget(QLabel("Character:"))
        top.addWidget(self.cmb_char, 1)
        top.addWidget(btn_reload)
        root.addLayout(top)

        split = QSplitter(Qt.Horizontal)
        root.addWidget(split, 1)

        # Left side: Masteries + Job Editor inside a scroll area
        left_scroll = QScrollArea()
        left_scroll.setWidgetResizable(True)
        left_w = QWidget()
        left_lay = QVBoxLayout(left_w)

        # Masteries Box
        mast_box = QGroupBox("Skill Masteries (Level Up / Max)")
        ml = QVBoxLayout(mast_box)
        self.lbl_mast_cap = QLabel("Select a character to edit mastery trees.")
        self.lbl_mast_cap.setWordWrap(True)
        ml.addWidget(self.lbl_mast_cap)

        self.mast_form_host = QWidget()
        self.mast_form = QFormLayout(self.mast_form_host)
        self.mast_form.setContentsMargins(0, 4, 0, 4)
        ml.addWidget(self.mast_form_host)

        m_btns1 = QHBoxLayout()
        btn_fill_lvl = QPushButton("Set All Shown Masteries to Char Level")
        btn_fill_lvl.clicked.connect(self._set_all_masteries_to_char_lvl)
        btn_save_mast = QPushButton("Save Mastery Levels")
        btn_save_mast.setProperty("accent", True)
        btn_save_mast.clicked.connect(self.save_masteries)
        m_btns1.addWidget(btn_fill_lvl)
        m_btns1.addWidget(btn_save_mast)
        ml.addLayout(m_btns1)

        m_btns2 = QHBoxLayout()
        btn_max_skills = QPushButton("Max All Skills for Current Masteries")
        btn_max_skills.setProperty("accent", True)
        btn_max_skills.clicked.connect(self.max_skills)
        btn_reset_skills = QPushButton("Reset Skills & Masteries")
        btn_reset_skills.setProperty("danger", True)
        btn_reset_skills.clicked.connect(self.reset_skills)
        m_btns2.addWidget(btn_max_skills)
        m_btns2.addWidget(btn_reset_skills)
        ml.addLayout(m_btns2)
        left_lay.addWidget(mast_box)

        # Job Box
        job_box = QGroupBox("Job System (Trader / Thief / Hunter)")
        jf = QFormLayout(job_box)
        self.cmb_job_type = QComboBox()
        for k, v in JOB_TYPES.items():
            self.cmb_job_type.addItem(v, k)
        self.ed_job_nick = QLineEdit()
        self.ed_job_nick.setMaxLength(16)
        self.ed_job_nick.setPlaceholderText("Job Alias / Nickname")
        self.sp_job_lvl = QSpinBox()
        self.sp_job_lvl.setRange(1, 255)
        self.sp_job_exp = QSpinBox()
        self.sp_job_exp.setRange(0, 2_000_000_000)
        self.sp_job_contrib = QSpinBox()
        self.sp_job_contrib.setRange(0, 2_000_000_000)
        self.sp_job_reward = QSpinBox()
        self.sp_job_reward.setRange(0, 2_000_000_000)

        btn_save_job = QPushButton("Save Job Profile")
        btn_save_job.setProperty("accent", True)
        btn_save_job.clicked.connect(self.save_job)

        jf.addRow("Job Role:", self.cmb_job_type)
        jf.addRow("Job Alias (NickName16):", self.ed_job_nick)
        jf.addRow("Job Level:", self.sp_job_lvl)
        jf.addRow("Job EXP:", self.sp_job_exp)
        jf.addRow("Contribution:", self.sp_job_contrib)
        jf.addRow("Reward Points:", self.sp_job_reward)
        jf.addRow(btn_save_job)
        left_lay.addWidget(job_box)
        left_lay.addStretch()

        left_scroll.setWidget(left_w)
        split.addWidget(left_scroll)

        # Right side: Sub-tabs for Active Buffs/Scrolls & Learned Skills
        self.right_subtabs = QTabWidget()

        # Sub-tab 1: Active Buffs & Scrolls (_TimedJob)
        buff_w = QWidget()
        bl = QVBoxLayout(buff_w)
        b_top = QHBoxLayout()
        self.lbl_buffs_count = QLabel("0 active buffs/scrolls")
        btn_del_buff = QPushButton("Remove Selected Buff / Scroll")
        btn_del_buff.setProperty("danger", True)
        btn_del_buff.clicked.connect(self.remove_selected_buff)
        btn_clear_buffs = QPushButton("Remove All Buffs & Scrolls")
        btn_clear_buffs.setProperty("danger", True)
        btn_clear_buffs.clicked.connect(self.clear_all_buffs)
        b_top.addWidget(self.lbl_buffs_count, 1)
        b_top.addWidget(btn_del_buff)
        b_top.addWidget(btn_clear_buffs)
        bl.addLayout(b_top)

        self.tbl_buffs = QTableWidget(0, 5)
        self.tbl_buffs.setHorizontalHeaderLabels(
            ["Buff / Scroll Name", "Effect Type", "Time Remaining / Expiry", "Category / JobID", "DB Code"]
        )
        self.tbl_buffs.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_buffs.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_buffs.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_buffs.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.tbl_buffs.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        bl.addWidget(self.tbl_buffs, 1)
        self.right_subtabs.addTab(buff_w, "Active Buffs & Scrolls")

        # Sub-tab 2: Learned Character Skills
        skill_w = QWidget()
        rl = QVBoxLayout(skill_w)
        self.lbl_skills_count = QLabel("0 skills")
        rl.addWidget(self.lbl_skills_count)

        self.tbl_skills = QTableWidget(0, 5)
        self.tbl_skills.setHorizontalHeaderLabels(
            ["Skill Name", "Mastery Tree", "Rank", "Status", "DB Code"]
        )
        self.tbl_skills.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_skills.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_skills.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        rl.addWidget(self.tbl_skills, 1)
        self.right_subtabs.addTab(skill_w, "Learned Skills")

        split.addWidget(self.right_subtabs)
        split.setSizes([500, 720])

    def sync_characters(self, characters: list[dict[str, Any]], selected_cid: int | None = None) -> None:
        self.cmb_char.blockSignals(True)
        prev = selected_cid if selected_cid is not None else self.cmb_char.currentData()
        self.cmb_char.clear()
        for c in characters:
            self.cmb_char.addItem(
                f"{c['CharName16']} (Acc: {c['AccountID']}, Lv.{c['CurLevel']})",
                int(c["CharID"]),
            )
        if prev is not None:
            idx = self.cmb_char.findData(prev)
            if idx >= 0:
                self.cmb_char.setCurrentIndex(idx)
        self.cmb_char.blockSignals(False)
        if characters:
            self.load_character_skills_and_job()

    def load_character_skills_and_job(self) -> None:
        cid = self.cmb_char.currentData()
        if cid is None:
            return
        try:
            ext = self.tools.get_char_extended(int(cid))
            masteries = self.tools.get_char_masteries(int(cid))
            skills = self.tools.get_char_skills(int(cid))
            buffs = self.tools.get_char_timed_jobs(int(cid))
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading skills/masteries: {exc}")
            return

        if not ext:
            return
        self.current_char = ext
        is_eu = "_EU_" in str(ext.get("ModelCodeName") or "").upper()
        race_tag = "EU" if is_eu else "CH"
        lvl = int(ext["CurLevel"])
        cap_hint = f"European cap: {lvl * 2} total levels" if is_eu else f"Chinese character (Lv. {lvl})"
        self.lbl_mast_cap.setText(f"{ext['CharName16']} - {cap_hint}. Set levels (0..{max(lvl, 140)}):")

        # Rebuild mastery form cleanly
        while self.mast_form.rowCount() > 0:
            self.mast_form.removeRow(0)
        self.mastery_spins = {}

        cur_levels = {int(m["MasteryID"]): int(m["Level"]) for m in masteries}
        for mid, (mname, mrace) in MASTERY_INFO.items():
            if mrace != race_tag and mid not in cur_levels:
                continue
            sp = QSpinBox()
            sp.setRange(0, 140)
            sp.setValue(cur_levels.get(mid, 0))
            self.mastery_spins[mid] = sp
            self.mast_form.addRow(f"{mname}:", sp)

        # Populate Job fields
        jidx = self.cmb_job_type.findData(int(ext["JobType"]))
        if jidx >= 0:
            self.cmb_job_type.setCurrentIndex(jidx)
        self.ed_job_nick.setText(str(ext["NickName16"] or ""))
        self.sp_job_lvl.setValue(max(1, int(ext["JobLevel"])))
        self.sp_job_exp.setValue(max(0, int(ext["JobExp"])))
        self.sp_job_contrib.setValue(max(0, int(ext["JobContribution"])))
        self.sp_job_reward.setValue(max(0, int(ext["JobReward"])))

        # Populate Active Buffs & Scrolls table
        self.lbl_buffs_count.setText(f"{len(buffs)} active buff(s) / timed scroll(s)")
        self.right_subtabs.setTabText(0, f"Active Buffs & Scrolls ({len(buffs)})")
        self.right_subtabs.setTabText(1, f"Learned Skills ({len(skills)})")
        self.tbl_buffs.setSortingEnabled(False)
        self.tbl_buffs.setRowCount(len(buffs))
        for i, b in enumerate(buffs):
            cat_info = f"Cat {b['Category']} / ID {b['JobID']}"
            self.tbl_buffs.setItem(i, 0, mk_item(str(b["DisplayName"]), b))
            self.tbl_buffs.setItem(i, 1, mk_item(str(b["TypeLabel"])))
            self.tbl_buffs.setItem(i, 2, mk_item(str(b["TimeDisplay"]), sort_key=int(b["TimeToKeep"] or 0)))
            self.tbl_buffs.setItem(i, 3, mk_item(cat_info, sort_key=int(b["Category"] or 0)))
            self.tbl_buffs.setItem(i, 4, mk_item(str(b["DBCode"])))
        self.tbl_buffs.setSortingEnabled(True)

        # Populate Skills table
        self.lbl_skills_count.setText(f"{len(skills)} learned skill(s)")
        self.tbl_skills.setSortingEnabled(False)
        self.tbl_skills.setRowCount(len(skills))
        for i, s in enumerate(skills):
            mid = int(s["ReqCommon_Mastery1"] or 0)
            mname = MASTERY_INFO.get(mid, (f"Mastery {mid}", ""))[0] if mid else "Common"
            rank = int(s["Basic_Level"] or 1)
            en = "Enabled" if int(s["Enable"] or 0) else "Disabled"
            self.tbl_skills.setItem(i, 0, mk_item(str(s["Basic_Name"]), s))
            self.tbl_skills.setItem(i, 1, mk_item(mname))
            self.tbl_skills.setItem(i, 2, mk_item(f"Lv. {rank}", align_right=True, sort_key=rank))
            self.tbl_skills.setItem(i, 3, mk_item(en))
            self.tbl_skills.setItem(i, 4, mk_item(str(s["Basic_Code"])))
        self.tbl_skills.setSortingEnabled(True)

    def _set_all_masteries_to_char_lvl(self) -> None:
        if not self.current_char:
            return
        lvl = max(1, int(self.current_char["CurLevel"]))
        for sp in self.mastery_spins.values():
            sp.setValue(lvl)

    def save_masteries(self) -> None:
        if not self.current_char:
            return
        cid = int(self.current_char["CharID"])
        if not self.main_win.guard_char_offline(cid, str(self.current_char["CharName16"]), "Save Masteries"):
            return
        updates = {mid: sp.value() for mid, sp in self.mastery_spins.items()}
        try:
            self.tools.set_char_masteries(cid, updates)
            self.load_character_skills_and_job()
            self.main_win.status_bar.showMessage(f"Saved mastery levels for '{self.current_char['CharName16']}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Masteries Failed", str(exc))

    def max_skills(self) -> None:
        if not self.current_char:
            return
        cid = int(self.current_char["CharID"])
        if not self.main_win.guard_char_offline(cid, str(self.current_char["CharName16"]), "Max All Skills"):
            return
        try:
            # Save current mastery spinbox values first, then max skills
            updates = {mid: sp.value() for mid, sp in self.mastery_spins.items()}
            self.tools.set_char_masteries(cid, updates)
            res = self.tools.max_all_skills_for_masteries(cid)
            self.load_character_skills_and_job()
            self.main_win.status_bar.showMessage(
                f"Maxed skills for '{self.current_char['CharName16']}': {res['learned_or_upgraded']} upgraded/learned ({res['total_skills']} total)."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Max Skills Failed", str(exc))

    def reset_skills(self) -> None:
        if not self.current_char:
            return
        cid = int(self.current_char["CharID"])
        if (
            QMessageBox.question(
                self,
                "Reset Skills & Masteries",
                f"Reset all learned skills and masteries for '{self.current_char['CharName16']}' back to 0?",
            )
            != QMessageBox.Yes
        ):
            return
        if not self.main_win.guard_char_offline(cid, str(self.current_char["CharName16"]), "Reset Skills & Masteries"):
            return
        try:
            removed = self.tools.reset_char_skills_and_masteries(cid)
            self.load_character_skills_and_job()
            self.main_win.status_bar.showMessage(f"Reset {removed} skill(s) and cleared masteries.")
        except Exception as exc:
            QMessageBox.critical(self, "Reset Skills Failed", str(exc))

    def save_job(self) -> None:
        if not self.current_char:
            return
        cid = int(self.current_char["CharID"])
        if not self.main_win.guard_char_offline(cid, str(self.current_char["CharName16"]), "Save Job Profile"):
            return
        try:
            self.tools.update_trijob(
                char_id=cid,
                job_type=int(self.cmb_job_type.currentData()),
                job_level=self.sp_job_lvl.value(),
                job_exp=self.sp_job_exp.value(),
                contribution=self.sp_job_contrib.value(),
                reward=self.sp_job_reward.value(),
                nickname=self.ed_job_nick.text(),
            )
            self.load_character_skills_and_job()
            self.main_win.status_bar.showMessage(f"Saved Job profile for '{self.current_char['CharName16']}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Job Failed", str(exc))

    def remove_selected_buff(self) -> None:
        if not self.current_char:
            return
        sel = self.tbl_buffs.selectedItems()
        if not sel:
            QMessageBox.warning(self, "No Buff Selected", "Select an active buff or scroll row first.")
            return
        b = self.tbl_buffs.item(sel[0].row(), 0).data(Qt.UserRole)
        if not b:
            return
        cid = int(self.current_char["CharID"])
        if (
            QMessageBox.question(
                self,
                "Remove Buff / Scroll",
                f"Remove '{b['DisplayName']}' from '{self.current_char['CharName16']}'?",
            )
            != QMessageBox.Yes
        ):
            return
        try:
            self.tools.remove_timed_job(cid, int(b["ID"]))
            self.load_character_skills_and_job()
            self.main_win.status_bar.showMessage(
                f"Removed '{b['DisplayName']}' from '{self.current_char['CharName16']}' (relog character if online)."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Remove Buff Failed", str(exc))

    def clear_all_buffs(self) -> None:
        if not self.current_char:
            return
        cid = int(self.current_char["CharID"])
        if (
            QMessageBox.question(
                self,
                "Remove All Buffs & Scrolls",
                f"Remove ALL active buffs and timed scrolls from '{self.current_char['CharName16']}'?",
            )
            != QMessageBox.Yes
        ):
            return
        try:
            cnt = self.tools.clear_all_timed_jobs(cid)
            self.load_character_skills_and_job()
            self.main_win.status_bar.showMessage(
                f"Removed {cnt} active buff(s)/scroll(s) from '{self.current_char['CharName16']}' (relog if online)."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Clear Buffs Failed", str(exc))


class GuildsFortressTab(QWidget):
    """Guild Manager (Rename, Level, Gold, SP, Delegate Master) & Fortress War Control."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self.selected_guild: dict[str, Any] | None = None
        self.selected_fort: dict[str, Any] | None = None
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        top = QHBoxLayout()
        btn_refresh = QPushButton("Refresh Guilds & Fortresses")
        btn_refresh.clicked.connect(self.refresh)
        top.addWidget(btn_refresh)
        top.addSpacing(16)
        top.addWidget(QLabel("Live Siege (/SIEGE):"))
        for act in ("STARTREQ", "ENDREQ", "STARTWAR", "ENDWAR", "STARTTAX", "ENDTAX"):
            b = QPushButton(act)
            b.clicked.connect(lambda _=False, a=act: self.main_win.run_siege_action(a))
            top.addWidget(b)
        top.addStretch()
        root.addLayout(top)

        split = QSplitter(Qt.Vertical)
        root.addWidget(split, 1)

        # Upper: Guilds Table + Editor + Members
        guild_split = QSplitter(Qt.Horizontal)

        self.tbl_guilds = QTableWidget(0, 6)
        self.tbl_guilds.setHorizontalHeaderLabels(["Guild ID", "Guild Name", "Level", "Master", "Members", "Guild Gold"])
        self.tbl_guilds.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_guilds.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_guilds.itemSelectionChanged.connect(self._on_guild_selected)
        guild_split.addWidget(self.tbl_guilds)

        g_right = QWidget()
        grl = QVBoxLayout(g_right)
        g_box = QGroupBox("Edit Selected Guild")
        gf = QFormLayout(g_box)
        self.ed_g_name = QLineEdit()
        self.sp_g_lvl = QSpinBox()
        self.sp_g_lvl.setRange(1, 5)
        self.sp_g_sp = QSpinBox()
        self.sp_g_sp.setRange(0, 2_000_000_000)
        self.ed_g_gold = QLineEdit("0")
        btn_g_save = QPushButton("Save Guild Changes")
        btn_g_save.setProperty("accent", True)
        btn_g_save.clicked.connect(self.save_guild)
        gf.addRow("Guild Name:", self.ed_g_name)
        gf.addRow("Guild Level (1-5):", self.sp_g_lvl)
        gf.addRow("Guild Points (SP):", self.sp_g_sp)
        gf.addRow("Guild Gold:", self.ed_g_gold)
        gf.addRow(btn_g_save)
        grl.addWidget(g_box)

        mem_box = QGroupBox("Guild Members")
        ml = QVBoxLayout(mem_box)
        self.tbl_members = QTableWidget(0, 5)
        self.tbl_members.setHorizontalHeaderLabels(["Char Name", "Role", "Level", "GP Donated", "Contribution"])
        self.tbl_members.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_members.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        btn_master = QPushButton("Promote Selected Member to Guild Master")
        btn_master.clicked.connect(self.promote_master)
        ml.addWidget(self.tbl_members, 1)
        ml.addWidget(btn_master)
        grl.addWidget(mem_box, 1)

        guild_split.addWidget(g_right)
        guild_split.setSizes([600, 620])
        split.addWidget(guild_split)

        # Lower: Fortresses Table + Owner/Tax Editor
        fort_w = QWidget()
        fl = QHBoxLayout(fort_w)
        self.tbl_forts = QTableWidget(0, 4)
        self.tbl_forts.setHorizontalHeaderLabels(["Fortress", "Owner Guild", "Tax Rate", "Stored Tax Gold"])
        self.tbl_forts.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_forts.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_forts.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_forts.itemSelectionChanged.connect(self._on_fort_selected)
        fl.addWidget(self.tbl_forts, 2)

        f_box = QGroupBox("Edit Selected Fortress")
        ff = QFormLayout(f_box)
        self.lbl_fort_name = QLabel("-")
        self.cmb_fort_guild = QComboBox()
        self.sp_fort_tax = QSpinBox()
        self.sp_fort_tax.setRange(0, 20)
        self.sp_fort_tax.setSuffix("%")
        btn_f_save = QPushButton("Apply Fortress Changes")
        btn_f_save.setProperty("accent", True)
        btn_f_save.clicked.connect(self.save_fortress)
        ff.addRow("Fortress:", self.lbl_fort_name)
        ff.addRow("Controlling Guild:", self.cmb_fort_guild)
        ff.addRow("Tax Ratio (0-20%):", self.sp_fort_tax)
        ff.addRow(btn_f_save)
        fl.addWidget(f_box, 1)
        split.addWidget(fort_w)
        split.setSizes([500, 240])

    def refresh(self) -> None:
        try:
            guilds = self.tools.list_guilds()
            forts = self.tools.list_fortresses()
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading guilds/fortresses: {exc}")
            return

        self.tbl_guilds.setSortingEnabled(False)
        self.tbl_guilds.setRowCount(len(guilds))
        self.cmb_fort_guild.clear()
        self.cmb_fort_guild.addItem("(Unclaimed / NPC)", 0)
        for i, g in enumerate(guilds):
            self.tbl_guilds.setItem(i, 0, mk_item(str(g["ID"]), g, align_right=True, sort_key=int(g["ID"])))
            self.tbl_guilds.setItem(i, 1, mk_item(str(g["Name"])))
            self.tbl_guilds.setItem(i, 2, mk_item(str(g["Lvl"]), align_right=True, sort_key=int(g["Lvl"])))
            self.tbl_guilds.setItem(i, 3, mk_item(str(g["MasterName"])))
            self.tbl_guilds.setItem(
                i, 4, mk_item(str(g["MemberCount"]), align_right=True, sort_key=int(g["MemberCount"]))
            )
            self.tbl_guilds.setItem(
                i, 5, mk_item(f"{int(g['Gold']):,}", align_right=True, sort_key=int(g["Gold"]))
            )
            self.cmb_fort_guild.addItem(f"{g['Name']} (ID {g['ID']})", int(g["ID"]))
        self.tbl_guilds.setSortingEnabled(True)
        if guilds:
            self.tbl_guilds.selectRow(0)

        self.tbl_forts.setSortingEnabled(False)
        self.tbl_forts.setRowCount(len(forts))
        for i, f in enumerate(forts):
            self.tbl_forts.setItem(i, 0, mk_item(str(f["FortressName"]), f, sort_key=int(f["FortressID"])))
            self.tbl_forts.setItem(i, 1, mk_item(str(f["GuildName"])))
            self.tbl_forts.setItem(
                i, 2, mk_item(f"{f['TaxRatio']}%", align_right=True, sort_key=int(f["TaxRatio"]))
            )
            self.tbl_forts.setItem(
                i, 3, mk_item(f"{int(f['Tax']):,}", align_right=True, sort_key=int(f["Tax"]))
            )
        self.tbl_forts.setSortingEnabled(True)
        if forts:
            self.tbl_forts.selectRow(0)

    def _on_guild_selected(self) -> None:
        sel = self.tbl_guilds.selectedItems()
        if not sel:
            self.selected_guild = None
            return
        g = self.tbl_guilds.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_guild = g
        self.ed_g_name.setText(str(g["Name"]))
        self.sp_g_lvl.setValue(int(g["Lvl"]))
        self.sp_g_sp.setValue(int(g["GatheredSP"]))
        self.ed_g_gold.setText(str(g["Gold"]))

        try:
            members = self.tools.get_guild_members(int(g["ID"]))
        except Exception:
            members = []
        self.tbl_members.setSortingEnabled(False)
        self.tbl_members.setRowCount(len(members))
        for i, m in enumerate(members):
            role = "Guild Master" if int(m["MemberClass"]) == 0 else "Member"
            self.tbl_members.setItem(i, 0, mk_item(str(m["CharName"]), m))
            self.tbl_members.setItem(i, 1, mk_item(role))
            self.tbl_members.setItem(
                i, 2, mk_item(str(m["CharLevel"]), align_right=True, sort_key=int(m["CharLevel"]))
            )
            self.tbl_members.setItem(
                i, 3, mk_item(str(m["GP_Donation"]), align_right=True, sort_key=int(m["GP_Donation"]))
            )
            self.tbl_members.setItem(
                i, 4, mk_item(str(m["Contribution"]), align_right=True, sort_key=int(m["Contribution"]))
            )
        self.tbl_members.setSortingEnabled(True)

    def save_guild(self) -> None:
        if not self.selected_guild:
            return
        try:
            gold = int(self.ed_g_gold.text().replace(",", "").strip())
            self.tools.update_guild(
                int(self.selected_guild["ID"]),
                self.ed_g_name.text(),
                self.sp_g_lvl.value(),
                self.sp_g_sp.value(),
                gold,
            )
            self.refresh()
            self.main_win.status_bar.showMessage(f"Saved guild '{self.ed_g_name.text().strip()}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Guild Failed", str(exc))

    def promote_master(self) -> None:
        if not self.selected_guild:
            return
        sel = self.tbl_members.selectedItems()
        if not sel:
            QMessageBox.warning(self, "No Member", "Select a guild member first.")
            return
        m = self.tbl_members.item(sel[0].row(), 0).data(Qt.UserRole)
        try:
            self.tools.delegate_guild_master(int(self.selected_guild["ID"]), int(m["CharID"]))
            self.refresh()
            self.main_win.status_bar.showMessage(f"Promoted '{m['CharName']}' to Guild Master.")
        except Exception as exc:
            QMessageBox.critical(self, "Promote Master Failed", str(exc))

    def _on_fort_selected(self) -> None:
        sel = self.tbl_forts.selectedItems()
        if not sel:
            self.selected_fort = None
            return
        f = self.tbl_forts.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_fort = f
        self.lbl_fort_name.setText(str(f["FortressName"]))
        idx = self.cmb_fort_guild.findData(int(f["GuildID"]))
        self.cmb_fort_guild.setCurrentIndex(max(0, idx))
        self.sp_fort_tax.setValue(int(f["TaxRatio"]))

    def save_fortress(self) -> None:
        if not self.selected_fort:
            return
        try:
            self.tools.update_fortress(
                int(self.selected_fort["FortressID"]),
                int(self.cmb_fort_guild.currentData()),
                self.sp_fort_tax.value(),
            )
            self.refresh()
            self.main_win.status_bar.showMessage(f"Updated fortress '{self.selected_fort['FortressName']}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Fortress Failed", str(exc))


class SchedulesConfigTab(QWidget):
    """Built-in Event Schedule Controller & Shard Config Editor (English)."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self.selected_sched: dict[str, Any] | None = None
        self.selected_cfg: dict[str, Any] | None = None
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        top = QHBoxLayout()
        btn_refresh = QPushButton("Refresh Schedules & Server Settings")
        btn_refresh.clicked.connect(self.refresh)
        top.addWidget(btn_refresh)
        top.addStretch()
        root.addLayout(top)

        split = QSplitter(Qt.Vertical)
        root.addWidget(split, 1)

        # Schedules table + editor
        s_w = QWidget()
        sl = QHBoxLayout(s_w)
        self.tbl_sched = QTableWidget(0, 6)
        self.tbl_sched.setHorizontalHeaderLabels(
            ["ID", "Event / Schedule Type", "Description", "Start Time", "Duration (s)", "End Date"]
        )
        self.tbl_sched.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_sched.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tbl_sched.itemSelectionChanged.connect(self._on_sched_selected)
        sl.addWidget(self.tbl_sched, 2)

        s_box = QGroupBox("Edit Selected Schedule")
        sf = QFormLayout(s_box)
        self.lbl_sched_name = QLabel("-")
        self.sp_s_hour = QSpinBox()
        self.sp_s_hour.setRange(0, 23)
        self.sp_s_min = QSpinBox()
        self.sp_s_min.setRange(0, 59)
        self.sp_s_dur = QSpinBox()
        self.sp_s_dur.setRange(1, 86400)
        self.ed_s_end = QLineEdit()
        self.ed_s_desc = QLineEdit()
        btn_s_save = QPushButton("Save Schedule Changes")
        btn_s_save.setProperty("accent", True)
        btn_s_save.clicked.connect(self.save_schedule)
        sf.addRow("Schedule:", self.lbl_sched_name)
        sf.addRow("Start Hour (0-23):", self.sp_s_hour)
        sf.addRow("Start Minute (0-59):", self.sp_s_min)
        sf.addRow("Duration (Seconds):", self.sp_s_dur)
        sf.addRow("Valid Until (YYYY-MM-DD HH:MM:SS):", self.ed_s_end)
        sf.addRow("Description:", self.ed_s_desc)
        sf.addRow(btn_s_save)
        sl.addWidget(s_box, 1)
        split.addWidget(s_w)

        # Shard Content Config
        c_w = QWidget()
        cl = QHBoxLayout(c_w)
        self.tbl_cfg = QTableWidget(0, 4)
        self.tbl_cfg.setHorizontalHeaderLabels(["Setting Code", "Game Meaning", "Value", "Type"])
        self.tbl_cfg.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_cfg.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_cfg.itemSelectionChanged.connect(self._on_cfg_selected)
        cl.addWidget(self.tbl_cfg, 2)

        c_box = QGroupBox("Edit Server Setting")
        cf = QFormLayout(c_box)
        self.lbl_cfg_name = QLabel("-")
        self.lbl_cfg_desc = QLabel("-")
        self.lbl_cfg_desc.setWordWrap(True)
        self.ed_cfg_val = QLineEdit()
        btn_c_save = QPushButton("Save Setting")
        btn_c_save.setProperty("accent", True)
        btn_c_save.clicked.connect(self.save_config)
        cf.addRow("Code:", self.lbl_cfg_name)
        cf.addRow("Meaning:", self.lbl_cfg_desc)
        cf.addRow("Value:", self.ed_cfg_val)
        cf.addRow(btn_c_save)
        cl.addWidget(c_box, 1)
        split.addWidget(c_w)
        split.setSizes([480, 240])

    def refresh(self) -> None:
        try:
            scheds = self.tools.list_schedules()
            cfgs = self.tools.list_shard_config()
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading schedules/configs: {exc}")
            return

        self.tbl_sched.setSortingEnabled(False)
        self.tbl_sched.setRowCount(len(scheds))
        for i, s in enumerate(scheds):
            st = f"{int(s['SubInterval_StartTimeHour']):02d}:{int(s['SubInterval_StartTimeMinute']):02d}"
            self.tbl_sched.setItem(
                i, 0, mk_item(str(s["ScheduleIdx"]), s, align_right=True, sort_key=int(s["ScheduleIdx"]))
            )
            self.tbl_sched.setItem(i, 1, mk_item(str(s["ScheduleName"])))
            self.tbl_sched.setItem(i, 2, mk_item(str(s["Description"])))
            self.tbl_sched.setItem(i, 3, mk_item(st, align_right=True))
            self.tbl_sched.setItem(
                i,
                4,
                mk_item(
                    str(s["SubInterval_DurationSecond"]),
                    align_right=True,
                    sort_key=int(s["SubInterval_DurationSecond"]),
                ),
            )
            self.tbl_sched.setItem(i, 5, mk_item(str(s["DateEnd"])))
        self.tbl_sched.setSortingEnabled(True)
        if scheds:
            self.tbl_sched.selectRow(0)

        self.tbl_cfg.setSortingEnabled(False)
        self.tbl_cfg.setRowCount(len(cfgs))
        for i, c in enumerate(cfgs):
            self.tbl_cfg.setItem(i, 0, mk_item(str(c["CodeName128"]), c))
            self.tbl_cfg.setItem(i, 1, mk_item(str(c["CodeDesc128"])))
            self.tbl_cfg.setItem(i, 2, mk_item(str(c["Value"]), align_right=True))
            self.tbl_cfg.setItem(i, 3, mk_item(str(c["Type"])))
        self.tbl_cfg.setSortingEnabled(True)
        if cfgs:
            self.tbl_cfg.selectRow(0)

    def _on_sched_selected(self) -> None:
        sel = self.tbl_sched.selectedItems()
        if not sel:
            self.selected_sched = None
            return
        s = self.tbl_sched.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_sched = s
        self.lbl_sched_name.setText(f"#{s['ScheduleIdx']} - {s['ScheduleName']}")
        self.sp_s_hour.setValue(int(s["SubInterval_StartTimeHour"]))
        self.sp_s_min.setValue(int(s["SubInterval_StartTimeMinute"]))
        self.sp_s_dur.setValue(max(1, int(s["SubInterval_DurationSecond"])))
        self.ed_s_end.setText(str(s["DateEnd"]))
        self.ed_s_desc.setText(str(s["Description"]))

    def save_schedule(self) -> None:
        if not self.selected_sched:
            return
        try:
            self.tools.update_schedule_window(
                int(self.selected_sched["ScheduleIdx"]),
                self.sp_s_hour.value(),
                self.sp_s_min.value(),
                self.sp_s_dur.value(),
                self.ed_s_end.text(),
                self.ed_s_desc.text(),
            )
            self.refresh()
            self.main_win.status_bar.showMessage("Saved event schedule (restart SR_ShardManager to apply).")
        except Exception as exc:
            QMessageBox.critical(self, "Save Schedule Failed", str(exc))

    def _on_cfg_selected(self) -> None:
        sel = self.tbl_cfg.selectedItems()
        if not sel:
            self.selected_cfg = None
            return
        c = self.tbl_cfg.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_cfg = c
        self.lbl_cfg_name.setText(str(c["CodeName128"]))
        self.lbl_cfg_desc.setText(str(c["CodeDesc128"]))
        self.ed_cfg_val.setText(str(c["Value"]))

    def save_config(self) -> None:
        if not self.selected_cfg:
            return
        try:
            self.tools.update_shard_config(int(self.selected_cfg["ID"]), self.ed_cfg_val.text())
            self.refresh()
            self.main_win.status_bar.showMessage(f"Saved config '{self.selected_cfg['CodeName128']}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Config Failed", str(exc))


class GameLogsTab(QWidget):
    """Searchable Character & Item Audit Log Viewer (SRO_VT_LOG)."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)

        bar = QHBoxLayout()
        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText("Filter by Character Name, Item, Location, or Description...")
        self.ed_search.returnPressed.connect(self.refresh)
        self.sp_limit = QSpinBox()
        self.sp_limit.setRange(50, 1000)
        self.sp_limit.setValue(200)
        self.sp_limit.setPrefix("Max Rows: ")
        btn_go = QPushButton("Search Logs")
        btn_go.setProperty("accent", True)
        btn_go.clicked.connect(self.refresh)
        bar.addWidget(self.ed_search, 1)
        bar.addWidget(self.sp_limit)
        bar.addWidget(btn_go)
        root.addLayout(bar)

        self.subtabs = QTabWidget()
        root.addWidget(self.subtabs, 1)

        self.tbl_item_logs = QTableWidget(0, 7)
        self.tbl_item_logs.setHorizontalHeaderLabels(
            ["Time", "Character", "Action", "Item Name", "Amount/Data", "Location", "Details"]
        )
        self.tbl_item_logs.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_item_logs.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tbl_item_logs.horizontalHeader().setSectionResizeMode(6, QHeaderView.Stretch)
        self.subtabs.addTab(self.tbl_item_logs, "Item Logs (_LogEventItem)")

        self.tbl_char_logs = QTableWidget(0, 5)
        self.tbl_char_logs.setHorizontalHeaderLabels(
            ["Time", "Character", "Event", "Location", "Details"]
        )
        self.tbl_char_logs.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_char_logs.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tbl_char_logs.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.subtabs.addTab(self.tbl_char_logs, "Character Event Logs (_LogEventChar)")

    def refresh(self) -> None:
        term = self.ed_search.text()
        limit = self.sp_limit.value()
        try:
            ilogs = self.tools.query_item_logs(term, limit)
            clogs = self.tools.query_char_logs(term, limit)
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading logs: {exc}")
            return

        self.tbl_item_logs.setSortingEnabled(False)
        self.tbl_item_logs.setRowCount(len(ilogs))
        for i, r in enumerate(ilogs):
            op = int(r["Operation"] or 0)
            op_lbl = LOG_ITEM_OPS.get(op, f"Action #{op}")
            self.tbl_item_logs.setItem(i, 0, mk_item(str(r["EventTime"])))
            self.tbl_item_logs.setItem(i, 1, mk_item(str(r["CharName"])))
            self.tbl_item_logs.setItem(i, 2, mk_item(op_lbl))
            self.tbl_item_logs.setItem(i, 3, mk_item(str(r["ItemName"])))
            self.tbl_item_logs.setItem(
                i, 4, mk_item(str(r["dwData"]), align_right=True, sort_key=int(r["dwData"] or 0))
            )
            self.tbl_item_logs.setItem(i, 5, mk_item(str(r["EventPos"])))
            self.tbl_item_logs.setItem(i, 6, mk_item(str(r["strDesc"])))
        self.tbl_item_logs.setSortingEnabled(True)

        self.tbl_char_logs.setSortingEnabled(False)
        self.tbl_char_logs.setRowCount(len(clogs))
        for i, r in enumerate(clogs):
            eid = int(r["EventID"] or 0)
            ev_lbl = LOG_CHAR_EVENTS.get(eid, f"Event #{eid}")
            self.tbl_char_logs.setItem(i, 0, mk_item(str(r["EventTime"])))
            self.tbl_char_logs.setItem(i, 1, mk_item(str(r["CharName"])))
            self.tbl_char_logs.setItem(i, 2, mk_item(ev_lbl))
            self.tbl_char_logs.setItem(i, 3, mk_item(str(r["EventPos"])))
            self.tbl_char_logs.setItem(i, 4, mk_item(str(r["strDesc"])))
        self.tbl_char_logs.setSortingEnabled(True)


_MOB_RARITY_LABELS = {
    0: "Normal",
    1: "Champion",
    3: "Unique",
    4: "Event/Special",
    6: "Giant / Elite",
    7: "Event Strong",
    8: "Party / Adjutant",
}


class AddMonsterDropDialog(QDialog):
    """Searchable Item Catalog picker to add or update a direct drop item on a monster."""

    def __init__(
        self,
        tools: VsroAdminTools,
        catalog: list[dict[str, Any]],
        monster: dict[str, Any],
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.tools = tools
        self.catalog = catalog
        self.monster = monster
        self.selected_item: dict[str, Any] | None = None
        self.setWindowTitle(
            f"Add Drop Item — {monster['DisplayName']} ({monster['CodeName128']})"
        )
        self.resize(900, 620)
        self._build_ui()
        self._apply_filter()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)

        top = QHBoxLayout()
        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText(
            "Search item name, CodeName (e.g. SOM, SUN, Elixir, Scroll), or RefItemID..."
        )
        self.ed_search.textChanged.connect(self._apply_filter)
        self.chk_active = QCheckBox("Active Items Only (Service=1)")
        self.chk_active.setChecked(True)
        self.chk_active.toggled.connect(self._apply_filter)
        top.addWidget(self.ed_search, 1)
        top.addWidget(self.chk_active)
        root.addLayout(top)

        self.lbl_count = QLabel("")
        root.addWidget(self.lbl_count)

        self.tbl_items = QTableWidget(0, 5)
        self.tbl_items.setHorizontalHeaderLabels(
            ["Item Name", "Category", "Lv", "MaxStack", "DB CodeName / ID"]
        )
        self.tbl_items.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_items.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_items.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_items.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.tbl_items.itemSelectionChanged.connect(self._on_pick)
        self.tbl_items.doubleClicked.connect(self._add_selected)
        root.addWidget(self.tbl_items, 1)

        form = QGroupBox("Drop Settings for Selected Item")
        fl = QHBoxLayout(form)
        self.sp_pct = QDoubleSpinBox()
        self.sp_pct.setRange(0.0001, 100.0)
        self.sp_pct.setDecimals(4)
        self.sp_pct.setSingleStep(1.0)
        self.sp_pct.setValue(10.0)
        self.sp_pct.setSuffix(" %")

        self.sp_min = QSpinBox()
        self.sp_min.setRange(1, 255)
        self.sp_min.setValue(1)

        self.sp_max = QSpinBox()
        self.sp_max.setRange(1, 255)
        self.sp_max.setValue(1)

        self.sp_opt = QSpinBox()
        self.sp_opt.setRange(0, 255)
        self.sp_opt.setValue(0)
        self.sp_opt.setPrefix("+")

        btn_add = QPushButton("Add / Update Drop on Monster")
        btn_add.setProperty("accent", True)
        btn_add.clicked.connect(self._add_selected)
        btn_close = QPushButton("Close")
        btn_close.clicked.connect(self.reject)

        fl.addWidget(QLabel("Drop %:"))
        fl.addWidget(self.sp_pct)
        fl.addWidget(QLabel("Min:"))
        fl.addWidget(self.sp_min)
        fl.addWidget(QLabel("Max:"))
        fl.addWidget(self.sp_max)
        fl.addWidget(QLabel("Plus:"))
        fl.addWidget(self.sp_opt)
        fl.addStretch(1)
        fl.addWidget(btn_add)
        fl.addWidget(btn_close)
        root.addWidget(form)

    def _apply_filter(self) -> None:
        q = self.ed_search.text().strip().lower()
        active_only = self.chk_active.isChecked()
        matches = []
        for r in self.catalog:
            if active_only and int(r.get("Service") or 0) != 1:
                continue
            disp = str(r.get("DisplayName") or "")
            code = str(r.get("CodeName128") or "")
            if q and q not in disp.lower() and q not in code.lower() and q != str(r["ID"]):
                continue
            matches.append(r)

        shown = matches[:400]
        self.lbl_count.setText(f"Showing {len(shown)} of {len(matches)} items")
        self.tbl_items.setSortingEnabled(False)
        self.tbl_items.setRowCount(len(shown))
        for i, r in enumerate(shown):
            t2 = int(r.get("TypeID2") or 0)
            cat = "Equipment" if t2 == 1 else ("Pet" if t2 == 2 else "Consume / Etc")
            req_lvl = int(r.get("ReqLevel1") or 0)
            max_stk = int(r.get("MaxStack") or 1)
            self.tbl_items.setItem(i, 0, mk_item(str(r["DisplayName"]), r))
            self.tbl_items.setItem(i, 1, mk_item(cat))
            self.tbl_items.setItem(
                i, 2, mk_item(f"Lv.{req_lvl}", align_right=True, sort_key=req_lvl)
            )
            self.tbl_items.setItem(
                i, 3, mk_item(str(max_stk), align_right=True, sort_key=max_stk)
            )
            self.tbl_items.setItem(
                i, 4, mk_item(f"{r['CodeName128']} ({r['ID']})", sort_key=int(r["ID"]))
            )
        self.tbl_items.setSortingEnabled(True)

    def _on_pick(self) -> None:
        sel = self.tbl_items.selectedItems()
        if not sel:
            self.selected_item = None
            return
        self.selected_item = self.tbl_items.item(sel[0].row(), 0).data(Qt.UserRole)

    def _add_selected(self) -> None:
        if not self.selected_item:
            QMessageBox.warning(self, "No Item Selected", "Select an item from the table first.")
            return
        mn = self.sp_min.value()
        mx = max(mn, self.sp_max.value())
        try:
            self.tools.upsert_monster_direct_drop(
                monster_id=int(self.monster["ID"]),
                ref_item_id=int(self.selected_item["ID"]),
                drop_percent=self.sp_pct.value(),
                min_amt=mn,
                max_amt=mx,
                opt_level=self.sp_opt.value(),
            )
            self.accept()
        except Exception as exc:
            QMessageBox.critical(self, "Add Drop Failed", str(exc))


class MonsterDropsTab(QWidget):
    """Browse monsters/Uniques and inspect, add, edit, or delete item drops & drop percentages."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self.selected_mob: dict[str, Any] | None = None
        self.selected_direct_drop: dict[str, Any] | None = None
        self.selected_rnd_group: dict[str, Any] | None = None
        self.selected_group_item: dict[str, Any] | None = None
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        splitter = QSplitter(Qt.Horizontal)
        root.addWidget(splitter, 1)

        # ---- Left pane: Monster selector ----
        left = QWidget()
        ll = QVBoxLayout(left)

        sbar = QHBoxLayout()
        self.ed_mob_search = QLineEdit()
        self.ed_mob_search.setPlaceholderText("Search monster (e.g. Tiger Girl, Roc, Mangyang, ID)...")
        self.ed_mob_search.returnPressed.connect(self.refresh_monsters)
        self.cmb_mob_filter = QComboBox()
        self.cmb_mob_filter.addItem("Monsters With Drops", "with_drops")
        self.cmb_mob_filter.addItem("Uniques Only (Rarity 3)", "uniques")
        self.cmb_mob_filter.addItem("All Monsters", "all")
        self.cmb_mob_filter.addItem("Normal Mobs", "normal")
        self.cmb_mob_filter.addItem("Champions / Giants", "giants")
        self.cmb_mob_filter.currentIndexChanged.connect(self.refresh_monsters)
        btn_search = QPushButton("Search")
        btn_search.setProperty("accent", True)
        btn_search.clicked.connect(self.refresh_monsters)
        sbar.addWidget(self.ed_mob_search, 1)
        sbar.addWidget(self.cmb_mob_filter)
        sbar.addWidget(btn_search)
        ll.addLayout(sbar)

        self.tbl_mobs = QTableWidget(0, 5)
        self.tbl_mobs.setHorizontalHeaderLabels(["Monster Name", "Lv", "Type", "Drops", "CodeName / ID"])
        self.tbl_mobs.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_mobs.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_mobs.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_mobs.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.tbl_mobs.itemSelectionChanged.connect(self._on_mob_selected)
        ll.addWidget(self.tbl_mobs, 1)
        splitter.addWidget(left)

        # ---- Right pane: Selected monster drops ----
        right = QWidget()
        rl = QVBoxLayout(right)

        self.lbl_mob_header = QLabel("Select a monster on the left to inspect or edit its drops.")
        self.lbl_mob_header.setWordWrap(True)
        self.lbl_mob_header.setStyleSheet("font-weight: bold; font-size: 13px; padding: 4px;")
        rl.addWidget(self.lbl_mob_header)

        lbl_note = QLabel(
            "Note: SR_GameServer caches monster drop tables on startup — restart server processes to apply DB drop edits in-game."
        )
        lbl_note.setStyleSheet("color: #facc15;")
        lbl_note.setWordWrap(True)
        rl.addWidget(lbl_note)

        self.drop_tabs = QTabWidget()
        rl.addWidget(self.drop_tabs, 1)

        # -- Subtab 1: Direct Assigned Item Drops --
        direct_w = QWidget()
        dl = QVBoxLayout(direct_w)

        self.tbl_direct = QTableWidget(0, 7)
        self.tbl_direct.setHorizontalHeaderLabels(
            ["Item Name", "Drop %", "Min", "Max", "Plus", "DB CodeName", "Item ID"]
        )
        self.tbl_direct.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_direct.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_direct.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_direct.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
        self.tbl_direct.itemSelectionChanged.connect(self._on_direct_selected)
        dl.addWidget(self.tbl_direct, 1)

        edit_box = QGroupBox("Edit Selected Drop / Add Item to Monster")
        el = QVBoxLayout(edit_box)
        self.lbl_sel_drop = QLabel("Selected Item: (none)")
        el.addWidget(self.lbl_sel_drop)

        erow = QHBoxLayout()
        self.sp_d_pct = QDoubleSpinBox()
        self.sp_d_pct.setRange(0.0, 100.0)
        self.sp_d_pct.setDecimals(4)
        self.sp_d_pct.setSingleStep(1.0)
        self.sp_d_pct.setSuffix(" %")

        self.sp_d_min = QSpinBox()
        self.sp_d_min.setRange(1, 255)
        self.sp_d_max = QSpinBox()
        self.sp_max = self.sp_d_max
        self.sp_d_max.setRange(1, 255)
        self.sp_d_opt = QSpinBox()
        self.sp_d_opt.setRange(0, 255)
        self.sp_d_opt.setPrefix("+")

        btn_save_d = QPushButton("Save Selected % / Amt")
        btn_save_d.setProperty("accent", True)
        btn_save_d.clicked.connect(self.save_selected_direct_drop)

        btn_add_d = QPushButton("+ Add Item to Monster...")
        btn_add_d.clicked.connect(self.open_add_drop_dialog)

        btn_del_d = QPushButton("Remove Selected Drop")
        btn_del_d.clicked.connect(self.delete_selected_direct_drop)

        erow.addWidget(QLabel("Drop %:"))
        erow.addWidget(self.sp_d_pct)
        erow.addWidget(QLabel("Min:"))
        erow.addWidget(self.sp_d_min)
        erow.addWidget(QLabel("Max:"))
        erow.addWidget(self.sp_d_max)
        erow.addWidget(QLabel("Plus:"))
        erow.addWidget(self.sp_d_opt)
        erow.addStretch(1)
        erow.addWidget(btn_save_d)
        erow.addWidget(btn_add_d)
        erow.addWidget(btn_del_d)
        el.addLayout(erow)
        dl.addWidget(edit_box)
        self.drop_tabs.addTab(direct_w, "Direct Item Drops (_RefMonster_AssignedItemDrop)")

        # -- Subtab 2: Random Drop Groups --
        rnd_w = QWidget()
        rgl = QVBoxLayout(rnd_w)

        self.tbl_rnd = QTableWidget(0, 7)
        self.tbl_rnd.setHorizontalHeaderLabels(
            ["Group CodeName", "Drop %", "Min", "Max", "Overlap", "Active", "Group Items"]
        )
        self.tbl_rnd.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_rnd.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_rnd.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_rnd.itemSelectionChanged.connect(self._on_rnd_selected)
        rgl.addWidget(self.tbl_rnd, 1)

        rg_edit = QHBoxLayout()
        self.sp_g_pct = QDoubleSpinBox()
        self.sp_g_pct.setRange(0.0, 100.0)
        self.sp_g_pct.setDecimals(4)
        self.sp_g_pct.setSuffix(" %")
        self.sp_g_min = QSpinBox()
        self.sp_g_min.setRange(1, 255)
        self.sp_g_max = QSpinBox()
        self.sp_g_max.setRange(1, 255)
        self.chk_g_overlap = QCheckBox("Overlap")
        self.chk_g_svc = QCheckBox("Active (Service=1)")
        btn_save_g = QPushButton("Save Group Rate")
        btn_save_g.setProperty("accent", True)
        btn_save_g.clicked.connect(self.save_selected_rnd_group)
        rg_edit.addWidget(QLabel("Group Drop %:"))
        rg_edit.addWidget(self.sp_g_pct)
        rg_edit.addWidget(QLabel("Min:"))
        rg_edit.addWidget(self.sp_g_min)
        rg_edit.addWidget(QLabel("Max:"))
        rg_edit.addWidget(self.sp_g_max)
        rg_edit.addWidget(self.chk_g_overlap)
        rg_edit.addWidget(self.chk_g_svc)
        rg_edit.addStretch(1)
        rg_edit.addWidget(btn_save_g)
        rgl.addLayout(rg_edit)

        rgl.addWidget(QLabel("Items Inside Selected Group (_RefDropItemGroup):"))
        self.tbl_grp_items = QTableWidget(0, 5)
        self.tbl_grp_items.setHorizontalHeaderLabels(
            ["Item Name", "Select %", "Active", "DB CodeName", "RefItemID"]
        )
        self.tbl_grp_items.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_grp_items.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_grp_items.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_grp_items.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tbl_grp_items.itemSelectionChanged.connect(self._on_grp_item_selected)
        rgl.addWidget(self.tbl_grp_items, 1)

        gi_edit = QHBoxLayout()
        self.sp_gi_pct = QDoubleSpinBox()
        self.sp_gi_pct.setRange(0.0, 100.0)
        self.sp_gi_pct.setDecimals(4)
        self.sp_gi_pct.setSuffix(" %")
        self.chk_gi_svc = QCheckBox("Active (Service=1)")
        btn_save_gi = QPushButton("Save Group Item %")
        btn_save_gi.setProperty("accent", True)
        btn_save_gi.clicked.connect(self.save_selected_group_item)
        gi_edit.addWidget(QLabel("Group Item Select %:"))
        gi_edit.addWidget(self.sp_gi_pct)
        gi_edit.addWidget(self.chk_gi_svc)
        gi_edit.addStretch(1)
        gi_edit.addWidget(btn_save_gi)
        rgl.addLayout(gi_edit)

        self.drop_tabs.addTab(rnd_w, "Random Drop Groups (_RefMonster_AssignedItemRndDrop)")

        splitter.addWidget(right)
        splitter.setSizes([520, 820])

    def refresh_monsters(self) -> None:
        term = self.ed_mob_search.text()
        mode = str(self.cmb_mob_filter.currentData() or "with_drops")
        try:
            mobs = self.tools.list_monsters(term, mode=mode, limit=600)
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading monsters: {exc}")
            return

        prev_id = int(self.selected_mob["ID"]) if self.selected_mob else None
        self.tbl_mobs.setSortingEnabled(False)
        self.tbl_mobs.setRowCount(len(mobs))
        reselect_row = -1
        for i, m in enumerate(mobs):
            if prev_id is not None and int(m["ID"]) == prev_id:
                reselect_row = i
            lvl = int(m.get("Lvl") or 0)
            rar = int(m.get("Rarity") or 0)
            rar_lbl = _MOB_RARITY_LABELS.get(rar, f"Rarity {rar}")
            dc = int(m.get("DirectDropCount") or 0)
            rc = int(m.get("RndDropCount") or 0)
            drop_txt = f"{dc} + {rc}g" if rc else str(dc)
            tip = f"ID: {m['ID']} | {m['CodeName128']} | MaxHP: {int(m.get('MaxHP') or 0):,}"

            self.tbl_mobs.setItem(i, 0, mk_item(str(m["DisplayName"]), m, tooltip=tip))
            self.tbl_mobs.setItem(
                i, 1, mk_item(f"Lv.{lvl}", align_right=True, tooltip=tip, sort_key=lvl)
            )
            rar_item = mk_item(rar_lbl, tooltip=tip)
            if rar == 3:
                rar_item.setForeground(QColor("#facc15"))
            self.tbl_mobs.setItem(i, 2, rar_item)
            self.tbl_mobs.setItem(
                i, 3, mk_item(drop_txt, align_right=True, tooltip=tip, sort_key=dc + rc * 1000)
            )
            self.tbl_mobs.setItem(
                i, 4, mk_item(f"{m['CodeName128']} ({m['ID']})", tooltip=tip, sort_key=int(m["ID"]))
            )
        self.tbl_mobs.setSortingEnabled(True)
        if reselect_row >= 0:
            self.tbl_mobs.selectRow(reselect_row)
        elif mobs:
            self.tbl_mobs.selectRow(0)

    def _on_mob_selected(self) -> None:
        sel = self.tbl_mobs.selectedItems()
        if not sel:
            self.selected_mob = None
            return
        mob = self.tbl_mobs.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_mob = mob
        self.refresh_drops()

    def refresh_drops(self) -> None:
        if not self.selected_mob:
            return
        m = self.selected_mob
        try:
            data = self.tools.get_monster_drops(int(m["ID"]), int(m.get("Lvl") or 0))
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading drops: {exc}")
            return

        gold = data.get("gold")
        if gold:
            g_pct = float(gold.get("DropProb") or 0.0) * 100.0
            gold_str = f"Gold: {g_pct:.2f}% ({gold['GoldMin']}~{gold['GoldMax']})"
        else:
            gold_str = "Gold: -"

        rar_lbl = _MOB_RARITY_LABELS.get(int(m.get("Rarity") or 0), f"Rarity {m.get('Rarity')}")
        self.lbl_mob_header.setText(
            f"{m['DisplayName']}  [{m['CodeName128']} | ID: {m['ID']}]   —   "
            f"Lv.{m['Lvl']} ({rar_lbl}) | MaxHP: {int(m.get('MaxHP') or 0):,} | {gold_str}"
        )

        # Populate Direct Item Drops
        direct = data["direct"]
        prev_item = int(self.selected_direct_drop["RefItemID"]) if self.selected_direct_drop else None
        self.selected_direct_drop = None
        self.lbl_sel_drop.setText("Selected Item: (none)")
        self.tbl_direct.setSortingEnabled(False)
        self.tbl_direct.setRowCount(len(direct))
        reselect_d = -1
        for i, d in enumerate(direct):
            if prev_item is not None and int(d["RefItemID"]) == prev_item:
                reselect_d = i
            pct = float(d.get("DropRatio") or 0.0) * 100.0
            mn = int(d.get("DropAmountMin") or 1)
            mx = int(d.get("DropAmountMax") or 1)
            opt = int(d.get("OptLevel") or 0)
            iid = int(d["RefItemID"])

            self.tbl_direct.setItem(i, 0, mk_item(str(d["ItemName"]), d))
            pct_item = mk_item(f"{pct:.4f}".rstrip("0").rstrip(".") + "%", align_right=True, sort_key=pct)
            if pct >= 99.99:
                pct_item.setForeground(QColor("#4ade80"))
            self.tbl_direct.setItem(i, 1, pct_item)
            self.tbl_direct.setItem(i, 2, mk_item(str(mn), align_right=True, sort_key=mn))
            self.tbl_direct.setItem(i, 3, mk_item(str(mx), align_right=True, sort_key=mx))
            self.tbl_direct.setItem(i, 4, mk_item(f"+{opt}", align_right=True, sort_key=opt))
            self.tbl_direct.setItem(i, 5, mk_item(str(d["CodeName128"])))
            self.tbl_direct.setItem(i, 6, mk_item(str(iid), align_right=True, sort_key=iid))
        self.tbl_direct.setSortingEnabled(True)
        if reselect_d >= 0:
            self.tbl_direct.selectRow(reselect_d)
        elif direct:
            self.tbl_direct.selectRow(0)

        # Populate Random Drop Groups
        rnd = data["random_groups"]
        self.selected_rnd_group = None
        self.selected_group_item = None
        self.tbl_grp_items.setRowCount(0)
        self.tbl_rnd.setSortingEnabled(False)
        self.tbl_rnd.setRowCount(len(rnd))
        for i, g in enumerate(rnd):
            pct = float(g.get("DropRatio") or 0.0) * 100.0
            mn = int(g.get("DropAmountMin") or 1)
            mx = int(g.get("DropAmountMax") or 1)
            ov = "Yes" if int(g.get("Overlap") or 0) else "No"
            sv = "Yes" if int(g.get("Service") or 0) else "No"
            cnt = int(g.get("GroupItemCount") or 0)
            self.tbl_rnd.setItem(i, 0, mk_item(str(g["ItemGroupCodeName128"]), g))
            self.tbl_rnd.setItem(
                i, 1, mk_item(f"{pct:.4f}".rstrip("0").rstrip(".") + "%", align_right=True, sort_key=pct)
            )
            self.tbl_rnd.setItem(i, 2, mk_item(str(mn), align_right=True, sort_key=mn))
            self.tbl_rnd.setItem(i, 3, mk_item(str(mx), align_right=True, sort_key=mx))
            self.tbl_rnd.setItem(i, 4, mk_item(ov))
            self.tbl_rnd.setItem(i, 5, mk_item(sv))
            self.tbl_rnd.setItem(i, 6, mk_item(str(cnt), align_right=True, sort_key=cnt))
        self.tbl_rnd.setSortingEnabled(True)
        if rnd:
            self.tbl_rnd.selectRow(0)

    def _on_direct_selected(self) -> None:
        sel = self.tbl_direct.selectedItems()
        if not sel:
            self.selected_direct_drop = None
            self.lbl_sel_drop.setText("Selected Item: (none)")
            return
        d = self.tbl_direct.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_direct_drop = d
        self.lbl_sel_drop.setText(f"Selected Item: {d['ItemName']} ({d['CodeName128']} | ID {d['RefItemID']})")
        self.sp_d_pct.setValue(float(d.get("DropRatio") or 0.0) * 100.0)
        self.sp_d_min.setValue(max(1, int(d.get("DropAmountMin") or 1)))
        self.sp_d_max.setValue(max(1, int(d.get("DropAmountMax") or 1)))
        self.sp_d_opt.setValue(max(0, int(d.get("OptLevel") or 0)))

    def save_selected_direct_drop(self) -> None:
        if not self.selected_mob or not self.selected_direct_drop:
            QMessageBox.warning(self, "No Drop Selected", "Select a drop item row to edit first.")
            return
        mn = self.sp_d_min.value()
        mx = max(mn, self.sp_d_max.value())
        try:
            self.tools.upsert_monster_direct_drop(
                monster_id=int(self.selected_mob["ID"]),
                ref_item_id=int(self.selected_direct_drop["RefItemID"]),
                drop_percent=self.sp_d_pct.value(),
                min_amt=mn,
                max_amt=mx,
                opt_level=self.sp_d_opt.value(),
                drop_group_type=int(self.selected_direct_drop.get("DropGroupType") or 0),
            )
            self.refresh_drops()
            self.main_win.status_bar.showMessage(
                f"Updated drop '{self.selected_direct_drop['ItemName']}' on {self.selected_mob['DisplayName']}."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Save Drop Failed", str(exc))

    def open_add_drop_dialog(self) -> None:
        if not self.selected_mob:
            QMessageBox.warning(self, "No Monster Selected", "Select a monster first.")
            return
        catalog = getattr(self.main_win, "item_catalog", None) or []
        if not catalog:
            try:
                catalog = self.main_win.db.load_item_catalog()
                self.main_win.item_catalog = catalog
            except Exception as exc:
                QMessageBox.critical(self, "Catalog Load Failed", str(exc))
                return
        dlg = AddMonsterDropDialog(self.tools, catalog, self.selected_mob, self)
        if dlg.exec() == QDialog.Accepted:
            self.refresh_drops()
            self.refresh_monsters()
            self.main_win.status_bar.showMessage(
                f"Added/updated drop on {self.selected_mob['DisplayName']}."
            )

    def delete_selected_direct_drop(self) -> None:
        if not self.selected_mob or not self.selected_direct_drop:
            return
        d = self.selected_direct_drop
        m = self.selected_mob
        if (
            QMessageBox.question(
                self,
                "Remove Drop Item",
                f"Remove '{d['ItemName']}' from {m['DisplayName']} drops?",
            )
            != QMessageBox.Yes
        ):
            return
        try:
            self.tools.delete_monster_direct_drop(int(m["ID"]), int(d["RefItemID"]))
            self.selected_direct_drop = None
            self.refresh_drops()
            self.refresh_monsters()
            self.main_win.status_bar.showMessage(f"Removed '{d['ItemName']}' from {m['DisplayName']}.")
        except Exception as exc:
            QMessageBox.critical(self, "Remove Drop Failed", str(exc))

    def _on_rnd_selected(self) -> None:
        sel = self.tbl_rnd.selectedItems()
        if not sel:
            self.selected_rnd_group = None
            return
        g = self.tbl_rnd.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_rnd_group = g
        self.sp_g_pct.setValue(float(g.get("DropRatio") or 0.0) * 100.0)
        self.sp_g_min.setValue(max(1, int(g.get("DropAmountMin") or 1)))
        self.sp_g_max.setValue(max(1, int(g.get("DropAmountMax") or 1)))
        self.chk_g_overlap.setChecked(bool(int(g.get("Overlap") or 0)))
        self.chk_g_svc.setChecked(bool(int(g.get("Service") or 0)))

        try:
            items = self.tools.get_drop_group_items(int(g["RefItemGroupID"]))
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading group items: {exc}")
            return
        self.tbl_grp_items.setSortingEnabled(False)
        self.tbl_grp_items.setRowCount(len(items))
        for i, it in enumerate(items):
            pct = float(it.get("SelectRatio") or 0.0) * 100.0
            sv = "Yes" if int(it.get("Service") or 0) else "No"
            iid = int(it["RefItemID"])
            self.tbl_grp_items.setItem(i, 0, mk_item(str(it["ItemName"]), it))
            self.tbl_grp_items.setItem(
                i, 1, mk_item(f"{pct:.4f}".rstrip("0").rstrip(".") + "%", align_right=True, sort_key=pct)
            )
            self.tbl_grp_items.setItem(i, 2, mk_item(sv))
            self.tbl_grp_items.setItem(i, 3, mk_item(str(it["ItemCodeName"])))
            self.tbl_grp_items.setItem(i, 4, mk_item(str(iid), align_right=True, sort_key=iid))
        self.tbl_grp_items.setSortingEnabled(True)
        if items:
            self.tbl_grp_items.selectRow(0)

    def save_selected_rnd_group(self) -> None:
        if not self.selected_mob or not self.selected_rnd_group:
            return
        mn = self.sp_g_min.value()
        mx = max(mn, self.sp_g_max.value())
        try:
            self.tools.update_monster_rnd_drop(
                monster_id=int(self.selected_mob["ID"]),
                group_id=int(self.selected_rnd_group["RefItemGroupID"]),
                service=1 if self.chk_g_svc.isChecked() else 0,
                drop_percent=self.sp_g_pct.value(),
                min_amt=mn,
                max_amt=mx,
                overlap=1 if self.chk_g_overlap.isChecked() else 0,
            )
            self.refresh_drops()
            self.main_win.status_bar.showMessage("Updated random drop group rate.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Group Failed", str(exc))

    def _on_grp_item_selected(self) -> None:
        sel = self.tbl_grp_items.selectedItems()
        if not sel:
            self.selected_group_item = None
            return
        it = self.tbl_grp_items.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_group_item = it
        self.sp_gi_pct.setValue(float(it.get("SelectRatio") or 0.0) * 100.0)
        self.chk_gi_svc.setChecked(bool(int(it.get("Service") or 0)))

    def save_selected_group_item(self) -> None:
        if not self.selected_rnd_group or not self.selected_group_item:
            return
        try:
            self.tools.update_drop_group_item_ratio(
                group_id=int(self.selected_rnd_group["RefItemGroupID"]),
                ref_item_id=int(self.selected_group_item["RefItemID"]),
                service=1 if self.chk_gi_svc.isChecked() else 0,
                select_percent=self.sp_gi_pct.value(),
            )
            self._on_rnd_selected()
            self.main_win.status_bar.showMessage("Updated group item SelectRatio %.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Group Item Failed", str(exc))


class NpcClonerChatTab(QWidget):
    """Clone Shop/Potion/Teleport/Event NPCs by in-game name, add Buff Scrolls to shops, and edit NPC chat."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self.selected_npc: dict[str, Any] | None = None
        self.selected_chat_row: dict[str, Any] | None = None
        self.current_details: dict[str, Any] = {"shop_tabs": [], "shop_goods": [], "tele_links": []}
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        splitter = QSplitter(Qt.Horizontal)
        root.addWidget(splitter, 1)

        # ---- Left pane: In-game NPC Browser ----
        left = QWidget()
        ll = QVBoxLayout(left)

        sbar = QHBoxLayout()
        self.ed_npc_search = QLineEdit()
        self.ed_npc_search.setPlaceholderText(
            "Search NPC name (e.g. Herbalist, Gate, Blacksmith), CodeName, or area..."
        )
        self.ed_npc_search.returnPressed.connect(self.refresh_npcs)
        self.cmb_npc_cat = QComboBox()
        self.cmb_npc_cat.addItem("All NPCs & Gates", "all")
        self.cmb_npc_cat.addItem("Shop / Potion / Gear NPCs", "shop")
        self.cmb_npc_cat.addItem("Teleport Gates / Ferries", "teleport")
        self.cmb_npc_cat.addItem("Other / Event / Quest NPCs", "other")
        self.cmb_npc_cat.currentIndexChanged.connect(self.refresh_npcs)
        btn_search = QPushButton("Search")
        btn_search.setProperty("accent", True)
        btn_search.clicked.connect(self.refresh_npcs)
        sbar.addWidget(self.ed_npc_search, 1)
        sbar.addWidget(self.cmb_npc_cat)
        sbar.addWidget(btn_search)
        ll.addLayout(sbar)

        self.tbl_npcs = QTableWidget(0, 5)
        self.tbl_npcs.setHorizontalHeaderLabels(["In-Game Name", "Type", "Area", "DB CodeName", "ID"])
        self.tbl_npcs.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_npcs.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_npcs.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_npcs.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tbl_npcs.itemSelectionChanged.connect(self._on_npc_selected)
        ll.addWidget(self.tbl_npcs, 1)
        splitter.addWidget(left)

        # ---- Right pane: Subtabs ----
        right = QWidget()
        rl = QVBoxLayout(right)

        self.lbl_npc_header = QLabel("Select an NPC on the left to clone it, view its shop/teleports, or edit its chat.")
        self.lbl_npc_header.setWordWrap(True)
        self.lbl_npc_header.setStyleSheet("font-weight: bold; font-size: 13px; padding: 4px;")
        rl.addWidget(self.lbl_npc_header)

        top_sync = QHBoxLayout()
        lbl_warn = QLabel(
            "Important: Close sro_client.exe before patching Media.pk2, and restart server processes to spawn cloned NPCs."
        )
        lbl_warn.setStyleSheet("color: #facc15;")
        lbl_warn.setWordWrap(True)
        btn_sync = QPushButton("Sync TextData && Patch Media.pk2")
        btn_sync.setProperty("accent", True)
        btn_sync.clicked.connect(self.sync_and_patch_pk2)
        top_sync.addWidget(lbl_warn, 1)
        top_sync.addWidget(btn_sync)
        rl.addLayout(top_sync)

        self.subtabs = QTabWidget()
        rl.addWidget(self.subtabs, 1)

        # ---- Subtab 1: Clone NPC ----
        clone_scroll = QScrollArea()
        clone_scroll.setWidgetResizable(True)
        clone_w = QWidget()
        cl = QVBoxLayout(clone_w)

        grp_id = QGroupBox("1. New Cloned NPC Identity")
        f1 = QFormLayout(grp_id)
        self.ed_clone_code = QLineEdit()
        self.ed_clone_code.setPlaceholderText("e.g. NPC_CUSTOM_POTION_1 or STORE_CUSTOM_GATE_1")
        self.ed_clone_name = QLineEdit()
        self.ed_clone_name.setPlaceholderText("e.g. GM Potion Shop / VIP Teleporter / Buff NPC")
        f1.addRow("New CodeName128:", self.ed_clone_code)
        f1.addRow("New In-Game Name:", self.ed_clone_name)
        cl.addWidget(grp_id)

        grp_pos = QGroupBox("2. Spawn Position in World")
        pl = QVBoxLayout(grp_pos)
        char_row = QHBoxLayout()
        self.cmb_copy_char = QComboBox()
        btn_ref_chars = QPushButton("Reload Chars")
        btn_ref_chars.clicked.connect(self.refresh_char_positions)
        btn_use_char = QPushButton("Copy Selected Character Pos")
        btn_use_char.clicked.connect(self.copy_pos_from_char)
        btn_use_src_pos = QPushButton("Copy Source NPC Pos")
        btn_use_src_pos.clicked.connect(self.copy_pos_from_source_npc)
        char_row.addWidget(QLabel("Character:"))
        char_row.addWidget(self.cmb_copy_char, 1)
        char_row.addWidget(btn_ref_chars)
        char_row.addWidget(btn_use_char)
        char_row.addWidget(btn_use_src_pos)
        pl.addLayout(char_row)

        pos_row = QHBoxLayout()
        self.sp_reg = QSpinBox()
        self.sp_reg.setRange(-32768, 65535)
        self.sp_reg.setValue(25000)
        self.sp_px = QDoubleSpinBox()
        self.sp_px.setRange(-5000.0, 5000.0)
        self.sp_px.setDecimals(2)
        self.sp_px.setValue(969.0)
        self.sp_py = QDoubleSpinBox()
        self.sp_py.setRange(-5000.0, 5000.0)
        self.sp_py.setDecimals(2)
        self.sp_pz = QDoubleSpinBox()
        self.sp_pz.setRange(-5000.0, 5000.0)
        self.sp_pz.setDecimals(2)
        self.sp_pz.setValue(1369.0)
        self.sp_dir = QSpinBox()
        self.sp_dir.setRange(-32768, 32767)
        pos_row.addWidget(QLabel("Region:"))
        pos_row.addWidget(self.sp_reg)
        pos_row.addWidget(QLabel("X:"))
        pos_row.addWidget(self.sp_px)
        pos_row.addWidget(QLabel("Y:"))
        pos_row.addWidget(self.sp_py)
        pos_row.addWidget(QLabel("Z:"))
        pos_row.addWidget(self.sp_pz)
        pos_row.addWidget(QLabel("Dir:"))
        pos_row.addWidget(self.sp_dir)
        pl.addLayout(pos_row)
        cl.addWidget(grp_pos)

        grp_opt = QGroupBox("3. Clone Options & NPC Greeting Chat")
        ol = QVBoxLayout(grp_opt)
        chk_row = QHBoxLayout()
        self.chk_clone_shop = QCheckBox("Clone Shop (if source sells items)")
        self.chk_clone_shop.setChecked(True)
        self.chk_indep_shop = QCheckBox("Make Shop Editable Independently")
        self.chk_indep_shop.setChecked(True)
        self.chk_clone_tele = QCheckBox("Clone Teleport & Links (if source is a gate/ferry)")
        self.chk_clone_tele.setChecked(True)
        self.chk_rev_tele = QCheckBox("Add Return Link From Source Gate")
        self.chk_rev_tele.setChecked(True)
        chk_row.addWidget(self.chk_clone_shop)
        chk_row.addWidget(self.chk_indep_shop)
        chk_row.addWidget(self.chk_clone_tele)
        chk_row.addWidget(self.chk_rev_tele)
        ol.addLayout(chk_row)

        f2 = QFormLayout()
        self.ed_clone_bs = QLineEdit()
        self.ed_clone_bs.setPlaceholderText("Greeting text when talking to this NPC...")
        self.ed_clone_ps = QLineEdit()
        self.ed_clone_ps.setPlaceholderText("Closing / farewell text...")
        f2.addRow("Opening Chat (_BS):", self.ed_clone_bs)
        f2.addRow("Closing Chat (_PS):", self.ed_clone_ps)
        ol.addLayout(f2)
        cl.addWidget(grp_opt)

        btn_clone = QPushButton("Clone Selected NPC Now (Write SQL + TextData)")
        btn_clone.setProperty("accent", True)
        btn_clone.clicked.connect(self.do_clone_npc)
        cl.addWidget(btn_clone)
        cl.addStretch(1)
        clone_scroll.setWidget(clone_w)
        self.subtabs.addTab(clone_scroll, "1. Clone NPC (Potion / Teleport / Buff)")

        # ---- Subtab 2: Shop Goods & Teleports ----
        shop_w = QWidget()
        sl = QVBoxLayout(shop_w)

        tab_bar = QHBoxLayout()
        self.cmb_shop_tab = QComboBox()
        self.cmb_shop_tab.currentIndexChanged.connect(self._filter_shop_goods)
        btn_add_shop_item = QPushButton("+ Add Buff Scroll / Item to Selected Tab...")
        btn_add_shop_item.setProperty("accent", True)
        btn_add_shop_item.clicked.connect(self.open_add_shop_item_dialog)
        tab_bar.addWidget(QLabel("Shop Tab:"))
        tab_bar.addWidget(self.cmb_shop_tab, 1)
        tab_bar.addWidget(btn_add_shop_item)
        sl.addLayout(tab_bar)

        self.tbl_shop_goods = QTableWidget(0, 6)
        self.tbl_shop_goods.setHorizontalHeaderLabels(
            ["Item Name", "Slot", "Plus", "Qty/Dur", "Gold Price", "Package / Item Code"]
        )
        self.tbl_shop_goods.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_shop_goods.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
        sl.addWidget(self.tbl_shop_goods, 1)

        sl.addWidget(QLabel("Teleport Destinations (_RefTeleLink):"))
        self.tbl_tele_links = QTableWidget(0, 5)
        self.tbl_tele_links.setHorizontalHeaderLabels(
            ["Destination Name", "Target CodeName", "Fee (Gold)", "Target ID", "Restrict1"]
        )
        self.tbl_tele_links.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_tele_links.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        sl.addWidget(self.tbl_tele_links, 1)
        self.subtabs.addTab(shop_w, "2. Shop Goods && Teleports")

        # ---- Subtab 3: NPC Chat & Text Editor ----
        chat_w = QWidget()
        chl = QVBoxLayout(chat_w)

        csbar = QHBoxLayout()
        self.ed_chat_search = QLineEdit()
        self.ed_chat_search.setPlaceholderText("Filter npcchat.txt by NPC name, CodeName, or speech text...")
        self.ed_chat_search.returnPressed.connect(self.refresh_chat_list)
        btn_csearch = QPushButton("Filter Chat List")
        btn_csearch.clicked.connect(self.refresh_chat_list)
        csbar.addWidget(self.ed_chat_search, 1)
        csbar.addWidget(btn_csearch)
        chl.addLayout(csbar)

        self.tbl_chats = QTableWidget(0, 5)
        self.tbl_chats.setHorizontalHeaderLabels(
            ["NPC Name", "Owner CodeName", "Active", "Opening Chat (_BS)", "Closing Chat (_PS)"]
        )
        self.tbl_chats.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_chats.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_chats.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tbl_chats.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.tbl_chats.itemSelectionChanged.connect(self._on_chat_row_selected)
        chl.addWidget(self.tbl_chats, 1)

        cedit = QGroupBox("Edit Selected NPC Name & Chat Speech (npcchat.txt + TextQuest_Speech&Name)")
        cf = QFormLayout(cedit)
        self.ed_chat_owner = QLineEdit()
        self.ed_chat_disp = QLineEdit()
        self.chk_chat_svc = QCheckBox("Enabled (Service = 1)")
        self.chk_chat_svc.setChecked(True)
        self.ed_chat_bs_key = QLineEdit()
        self.ed_chat_ps_key = QLineEdit()
        self.txt_chat_bs = QTextEdit()
        self.txt_chat_bs.setMaximumHeight(68)
        self.txt_chat_ps = QTextEdit()
        self.txt_chat_ps.setMaximumHeight(68)

        row_top = QHBoxLayout()
        row_top.addWidget(self.ed_chat_owner, 1)
        row_top.addWidget(QLabel("In-Game Name:"))
        row_top.addWidget(self.ed_chat_disp, 1)
        row_top.addWidget(self.chk_chat_svc)
        cf.addRow("Owner CodeName:", row_top)

        row_keys = QHBoxLayout()
        row_keys.addWidget(self.ed_chat_bs_key)
        row_keys.addWidget(QLabel("_PS Key:"))
        row_keys.addWidget(self.ed_chat_ps_key)
        cf.addRow("_BS Key:", row_keys)
        cf.addRow("Opening Chat (_BS):", self.txt_chat_bs)
        cf.addRow("Closing Chat (_PS):", self.txt_chat_ps)

        btn_save_chat = QPushButton("Save NPC Name && Chat Changes")
        btn_save_chat.setProperty("accent", True)
        btn_save_chat.clicked.connect(self.save_chat_changes)
        cf.addRow("", btn_save_chat)
        chl.addWidget(cedit)
        self.subtabs.addTab(chat_w, "3. NPC Chat Editor (npcchat.txt)")

        splitter.addWidget(right)
        splitter.setSizes([470, 870])

    def refresh_npcs(self) -> None:
        term = self.ed_npc_search.text()
        cat = str(self.cmb_npc_cat.currentData() or "all")
        try:
            npcs = self.tools.list_npcs(term, category=cat)
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading NPCs: {exc}")
            return

        self.tbl_npcs.setSortingEnabled(False)
        self.tbl_npcs.setRowCount(len(npcs))
        for i, n in enumerate(npcs):
            tip = f"ID: {n['ID']} | {n['CodeName128']} | Area: {n.get('AreaName', '')}"
            self.tbl_npcs.setItem(i, 0, mk_item(str(n["DisplayName"]), n, tooltip=tip))
            self.tbl_npcs.setItem(i, 1, mk_item(str(n["NpcKind"]), tooltip=tip))
            self.tbl_npcs.setItem(i, 2, mk_item(str(n.get("AreaName") or "-"), tooltip=tip))
            self.tbl_npcs.setItem(i, 3, mk_item(str(n["CodeName128"]), tooltip=tip))
            self.tbl_npcs.setItem(i, 4, mk_item(str(n["ID"]), align_right=True, sort_key=int(n["ID"])))
        self.tbl_npcs.setSortingEnabled(True)
        if npcs:
            self.tbl_npcs.selectRow(0)
        if self.cmb_copy_char.count() == 0:
            self.refresh_char_positions()
        if self.tbl_chats.rowCount() == 0:
            self.refresh_chat_list()

    def refresh_char_positions(self) -> None:
        self.cmb_copy_char.clear()
        chars = getattr(self.main_win, "characters", None) or []
        if not chars:
            try:
                chars = self.main_win.db.list_characters("")
            except Exception:
                chars = []
        for c in chars:
            self.cmb_copy_char.addItem(
                f"{c['CharName16']} (Lv.{c['CurLevel']} | ID {c['CharID']})",
                int(c["CharID"]),
            )

    def copy_pos_from_char(self) -> None:
        cid = self.cmb_copy_char.currentData()
        if cid is None:
            return
        try:
            ext = self.tools.get_char_extended(int(cid))
            if not ext:
                return
            self.sp_reg.setValue(int(ext["LatestRegion"]))
            self.sp_px.setValue(float(ext["PosX"]))
            self.sp_py.setValue(float(ext["PosY"]))
            self.sp_pz.setValue(float(ext["PosZ"]))
            self.main_win.status_bar.showMessage(
                f"Copied position from {ext['CharName16']}: Region {ext['LatestRegion']} ({ext['PosX']:.1f}, {ext['PosY']:.1f}, {ext['PosZ']:.1f})"
            )
        except Exception as exc:
            QMessageBox.critical(self, "Copy Position Failed", str(exc))

    def copy_pos_from_source_npc(self) -> None:
        if not self.selected_npc:
            return
        n = self.selected_npc
        if int(n.get("SpawnRegionID") or 0) != 0:
            self.sp_reg.setValue(int(n["SpawnRegionID"]))
            self.sp_px.setValue(float(n["SpawnX"]))
            self.sp_py.setValue(float(n["SpawnY"]))
            self.sp_pz.setValue(float(n["SpawnZ"]))

    def _on_npc_selected(self) -> None:
        sel = self.tbl_npcs.selectedItems()
        if not sel:
            self.selected_npc = None
            return
        n = self.tbl_npcs.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_npc = n

        base_code = str(n["CodeName128"]).replace("NPC_", "").replace("STORE_", "")
        prefix = "STORE_CUSTOM_" if int(n["TypeID1"]) == 4 else "NPC_CUSTOM_"
        self.ed_clone_code.setText(f"{prefix}{base_code}_1"[:64])
        self.ed_clone_name.setText(f"Custom {n['DisplayName']}")
        self.ed_clone_bs.setText(str(n.get("BSText") or ""))
        self.ed_clone_ps.setText(str(n.get("PSText") or ""))
        self.copy_pos_from_source_npc()

        # Also sync Chat Editor fields to selected NPC
        self.ed_chat_owner.setText(str(n["CodeName128"]))
        self.ed_chat_disp.setText(str(n["DisplayName"]))
        self.chk_chat_svc.setChecked(bool(int(n.get("ChatService", 1))))
        self.ed_chat_bs_key.setText(str(n.get("BSKey") or f"SN_{n['CodeName128']}_BS"))
        self.ed_chat_ps_key.setText(str(n.get("PSKey") or f"SN_{n['CodeName128']}_PS"))
        self.txt_chat_bs.setPlainText(str(n.get("BSText") or ""))
        self.txt_chat_ps.setPlainText(str(n.get("PSText") or ""))

        try:
            details = self.tools.get_npc_details(int(n["ID"]))
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading NPC details: {exc}")
            return
        self.current_details = details

        self.lbl_npc_header.setText(
            f"{n['DisplayName']}  [{n['CodeName128']} | ID: {n['ID']}]   —   "
            f"{n['NpcKind']} | Region {n['SpawnRegionID']} ({n['SpawnX']:.1f}, {n['SpawnY']:.1f}, {n['SpawnZ']:.1f}) | "
            f"Shop Tabs: {len(details['shop_tabs'])} | Teleport Links: {len(details['tele_links'])}"
        )

        self.cmb_shop_tab.blockSignals(True)
        self.cmb_shop_tab.clear()
        self.cmb_shop_tab.addItem("All Tabs", "")
        for t in details["shop_tabs"]:
            self.cmb_shop_tab.addItem(f"{t['TabName']} ({t['TabCode']})", str(t["TabCode"]))
        self.cmb_shop_tab.blockSignals(False)
        self._filter_shop_goods()

        links = details["tele_links"]
        self.tbl_tele_links.setSortingEnabled(False)
        self.tbl_tele_links.setRowCount(len(links))
        for i, tl in enumerate(links):
            self.tbl_tele_links.setItem(i, 0, mk_item(str(tl["TargetName"]).strip(), tl))
            self.tbl_tele_links.setItem(i, 1, mk_item(str(tl["TargetCodeName"]).strip()))
            self.tbl_tele_links.setItem(
                i, 2, mk_item(f"{int(tl['Fee']):,}", align_right=True, sort_key=int(tl["Fee"]))
            )
            self.tbl_tele_links.setItem(
                i, 3, mk_item(str(tl["TargetTeleport"]), align_right=True, sort_key=int(tl["TargetTeleport"]))
            )
            self.tbl_tele_links.setItem(i, 4, mk_item(str(tl["Restrict1"]), align_right=True))
        self.tbl_tele_links.setSortingEnabled(True)

    def _filter_shop_goods(self) -> None:
        tab_filter = str(self.cmb_shop_tab.currentData() or "")
        goods = [
            g for g in self.current_details.get("shop_goods", [])
            if not tab_filter or str(g["RefTabCodeName"]) == tab_filter
        ]
        self.tbl_shop_goods.setSortingEnabled(False)
        self.tbl_shop_goods.setRowCount(len(goods))
        for i, g in enumerate(goods):
            self.tbl_shop_goods.setItem(i, 0, mk_item(str(g["ItemName"]), g))
            self.tbl_shop_goods.setItem(
                i, 1, mk_item(str(g["SlotIndex"]), align_right=True, sort_key=int(g["SlotIndex"]))
            )
            self.tbl_shop_goods.setItem(
                i, 2, mk_item(f"+{int(g['OptLevel'])}", align_right=True, sort_key=int(g["OptLevel"]))
            )
            self.tbl_shop_goods.setItem(
                i, 3, mk_item(str(g["Data"]), align_right=True, sort_key=int(g["Data"]))
            )
            self.tbl_shop_goods.setItem(
                i, 4, mk_item(f"{int(g['GoldCost']):,}", align_right=True, sort_key=int(g["GoldCost"]))
            )
            self.tbl_shop_goods.setItem(i, 5, mk_item(f"{g['RefTabCodeName']} | {g['RefPackageItemCodeName']}"))
        self.tbl_shop_goods.setSortingEnabled(True)

    def do_clone_npc(self) -> None:
        if not self.selected_npc:
            QMessageBox.warning(self, "No NPC Selected", "Select a source NPC on the left first.")
            return
        try:
            res = self.tools.clone_npc(
                source_obj_id=int(self.selected_npc["ID"]),
                new_codename=self.ed_clone_code.text(),
                new_display_name=self.ed_clone_name.text(),
                region_id=self.sp_reg.value(),
                pos_x=self.sp_px.value(),
                pos_y=self.sp_py.value(),
                pos_z=self.sp_pz.value(),
                direction=self.sp_dir.value(),
                bs_text=self.ed_clone_bs.text(),
                ps_text=self.ed_clone_ps.text(),
                clone_shop=self.chk_clone_shop.isChecked(),
                independent_shop=self.chk_indep_shop.isChecked(),
                clone_teleport=self.chk_clone_tele.isChecked(),
                add_reverse_telelink=self.chk_rev_tele.isChecked(),
            )
            self.refresh_npcs()
            self.refresh_chat_list()
            QMessageBox.information(
                self,
                "NPC Cloned",
                f"Created '{res['display_name']}' ({res['codename']}, ID {res['obj_id']}).\n"
                f"Shop: {res['shop_code'] or 'None'} | Teleport ID: {res['tele_id'] or 'None'}\n\n"
                "Next: Click 'Sync TextData & Patch Media.pk2' (with client closed) and restart the server!",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Clone NPC Failed", str(exc))

    def open_add_shop_item_dialog(self) -> None:
        tab_code = str(self.cmb_shop_tab.currentData() or "")
        if not tab_code:
            tabs = self.current_details.get("shop_tabs") or []
            if not tabs:
                QMessageBox.warning(
                    self, "No Shop Tab", "This NPC has no shop tabs. Clone a Shop/Potion NPC first."
                )
                return
            tab_code = str(tabs[0]["TabCode"])

        catalog = getattr(self.main_win, "item_catalog", None) or []
        if not catalog:
            try:
                catalog = self.main_win.db.load_item_catalog()
                self.main_win.item_catalog = catalog
            except Exception as exc:
                QMessageBox.critical(self, "Catalog Load Failed", str(exc))
                return

        dlg = QDialog(self)
        dlg.setWindowTitle(f"Add Buff Scroll / Item to Shop Tab: {tab_code}")
        dlg.resize(820, 540)
        vl = QVBoxLayout(dlg)
        ed_q = QLineEdit()
        ed_q.setPlaceholderText("Search item (e.g. Scroll, Speed, Damage, Potion, Elixir)...")
        vl.addWidget(ed_q)
        tbl = QTableWidget(0, 4)
        tbl.setHorizontalHeaderLabels(["Item Name", "CodeName128", "Lv", "ID"])
        tbl.setSelectionBehavior(QTableWidget.SelectRows)
        tbl.setSelectionMode(QTableWidget.SingleSelection)
        tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        tbl.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        vl.addWidget(tbl, 1)

        row_b = QHBoxLayout()
        sp_gold = QSpinBox()
        sp_gold.setRange(1, 2_000_000_000)
        sp_gold.setValue(1000)
        btn_add = QPushButton("Add to Shop Tab")
        btn_add.setProperty("accent", True)
        btn_cls = QPushButton("Close")
        btn_cls.clicked.connect(dlg.reject)
        row_b.addWidget(QLabel("Gold Price:"))
        row_b.addWidget(sp_gold)
        row_b.addStretch(1)
        row_b.addWidget(btn_add)
        row_b.addWidget(btn_cls)
        vl.addLayout(row_b)

        def fill():
            q = ed_q.text().strip().lower()
            hits = [
                r for r in catalog
                if int(r.get("Service") or 0) == 1
                and (not q or q in str(r["DisplayName"]).lower() or q in str(r["CodeName128"]).lower())
            ][:300]
            tbl.setRowCount(len(hits))
            for i, r in enumerate(hits):
                tbl.setItem(i, 0, mk_item(str(r["DisplayName"]), r))
                tbl.setItem(i, 1, mk_item(str(r["CodeName128"])))
                tbl.setItem(i, 2, mk_item(str(r["ReqLevel1"]), align_right=True))
                tbl.setItem(i, 3, mk_item(str(r["ID"]), align_right=True))

        def do_add():
            sel = tbl.selectedItems()
            if not sel:
                return
            r = tbl.item(sel[0].row(), 0).data(Qt.UserRole)
            try:
                self.tools.add_item_to_shop_tab(tab_code, str(r["CodeName128"]), sp_gold.value())
                dlg.accept()
            except Exception as exc:
                QMessageBox.critical(dlg, "Add Shop Item Failed", str(exc))

        ed_q.textChanged.connect(fill)
        btn_add.clicked.connect(do_add)
        fill()
        if dlg.exec() == QDialog.Accepted:
            self._on_npc_selected()
            self.main_win.status_bar.showMessage(f"Added item to shop tab {tab_code}.")

    def refresh_chat_list(self) -> None:
        term = self.ed_chat_search.text()
        try:
            chats = self.tools.list_npc_chats(term)
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading npcchat.txt: {exc}")
            return
        self.tbl_chats.setSortingEnabled(False)
        self.tbl_chats.setRowCount(len(chats))
        for i, c in enumerate(chats):
            self.tbl_chats.setItem(i, 0, mk_item(str(c["DisplayName"]), c))
            self.tbl_chats.setItem(i, 1, mk_item(str(c["OwnerCodeName"])))
            self.tbl_chats.setItem(i, 2, mk_item("Yes" if c["Service"] else "No"))
            self.tbl_chats.setItem(i, 3, mk_item(str(c["BSText"])))
            self.tbl_chats.setItem(i, 4, mk_item(str(c["PSText"])))
        self.tbl_chats.setSortingEnabled(True)

    def _on_chat_row_selected(self) -> None:
        sel = self.tbl_chats.selectedItems()
        if not sel:
            return
        c = self.tbl_chats.item(sel[0].row(), 0).data(Qt.UserRole)
        self.selected_chat_row = c
        self.ed_chat_owner.setText(str(c["OwnerCodeName"]))
        self.ed_chat_disp.setText(str(c["DisplayName"]))
        self.chk_chat_svc.setChecked(bool(int(c["Service"])))
        self.ed_chat_bs_key.setText(str(c["BSKey"]))
        self.ed_chat_ps_key.setText(str(c["PSKey"]))
        self.txt_chat_bs.setPlainText(str(c["BSText"]))
        self.txt_chat_ps.setPlainText(str(c["PSText"]))

    def save_chat_changes(self) -> None:
        owner = self.ed_chat_owner.text().strip()
        if not owner:
            QMessageBox.warning(self, "Missing Owner", "Enter or select an NPC CodeName first.")
            return
        try:
            self.tools.save_npc_chat(
                owner_code=owner,
                display_name=self.ed_chat_disp.text(),
                bs_text=self.txt_chat_bs.toPlainText(),
                ps_text=self.txt_chat_ps.toPlainText(),
                service=1 if self.chk_chat_svc.isChecked() else 0,
                bs_key=self.ed_chat_bs_key.text(),
                ps_key=self.ed_chat_ps_key.text(),
            )
            self.refresh_chat_list()
            self.refresh_npcs()
            self.main_win.status_bar.showMessage(
                f"Saved name & chat for {owner} (click 'Sync TextData & Patch Media.pk2' to update client)."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Save NPC Chat Failed", str(exc))

    def sync_and_patch_pk2(self) -> None:
        try:
            lines = self.tools.export_npc_files_and_patch_pk2(patch_pk2=True)
            QMessageBox.information(
                self,
                "Media.pk2 Patched",
                "\n".join(lines[:10]) + (f"\n... (+{len(lines)-10} files)" if len(lines) > 10 else ""),
            )
            self.main_win.status_bar.showMessage("Exported NPC/Shop/Teleport textdata and patched Media.pk2.")
        except Exception as exc:
            QMessageBox.critical(self, "Sync / Patch Media.pk2 Failed", str(exc))
