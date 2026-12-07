"""Advanced Admin Tool UI tabs: Live GM Console & Chat, Custom Item / Scroll & F10 Silk Mall Editor."""

from __future__ import annotations

import os
import subprocess
import time
from pathlib import Path
from typing import Any, Callable

import pythoncom
from PySide6.QtCore import Qt, QThread, QTimer, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

from db_tools import VsroAdminTools
from gm_bridge import (
    CHAT_ALL,
    CHAT_GLOBAL,
    CHAT_GM_PINK,
    CHAT_NOTICE,
    CHAT_WHISPER,
    SIEGE_ACTION_CODES,
)
from ui_extra_tabs import mk_item


class BridgeTaskWorker(QThread):
    """Background worker for LiveGmBridge commands so the Qt UI never blocks."""

    succeeded = Signal(object)
    failed = Signal(str)

    def __init__(self, fn: Callable[[], Any], parent=None) -> None:
        super().__init__(parent)
        self._fn = fn

    def run(self) -> None:
        pythoncom.CoInitialize()
        try:
            res = self._fn()
            self.succeeded.emit(res)
        except Exception as exc:
            self.failed.emit(str(exc))
        finally:
            pythoncom.CoUninitialize()


class CloneItemDialog(QDialog):
    """Prompt for a new CodeName128 and English display name/description when cloning an item."""

    def __init__(self, src_code: str, src_name: str, parent=None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Clone Item: {src_code}")
        self.resize(480, 210)
        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.ed_code = QLineEdit(f"{src_code}_CUSTOM")
        self.ed_code.setMaxLength(120)
        self.ed_name = QLineEdit(f"{src_name} (Custom)".strip())
        self.ed_desc = QLineEdit(f"Custom variant of {src_name or src_code}")
        form.addRow("New CodeName128:", self.ed_code)
        form.addRow("English Name:", self.ed_name)
        form.addRow("English Description:", self.ed_desc)
        layout.addLayout(form)

        note = QLabel("Tip: After cloning, run 'Sync DB -> Media.pk2' so the client displays the new item.")
        note.setWordWrap(True)
        layout.addWidget(note)

        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        layout.addWidget(btns)


class LiveGmConsoleTab(QWidget):
    """Live GM Bridge Console: Notices, Chat Monitor, Mob/Unique Spawner, Moderation, Events & Siege."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self._workers: list[BridgeTaskWorker] = []
        self._poll_worker: BridgeTaskWorker | None = None
        self._mobs: list[dict[str, Any]] = []
        self._poll_timer = QTimer(self)
        self._poll_timer.setInterval(1200)
        self._poll_timer.timeout.connect(self._poll_live_events)
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)

        # Top connection & monitor bar
        top = QHBoxLayout()
        self.lbl_status = QLabel("GM Bridge: Disconnected")
        self.lbl_status.setStyleSheet("color: #f87171; font-weight: bold;")
        self.btn_connect = QPushButton("Connect GM Bridge")
        self.btn_connect.setProperty("accent", True)
        self.btn_connect.clicked.connect(self._connect_bridge)
        self.btn_disconnect = QPushButton("Disconnect")
        self.btn_disconnect.clicked.connect(self._disconnect_bridge)
        self.chk_monitor = QCheckBox("Live Chat & Notice Monitor (Auto-Poll)")
        self.chk_monitor.toggled.connect(self._toggle_monitor)
        self.btn_invisible = QPushButton("Toggle /INVISIBLE")
        self.btn_invisible.clicked.connect(lambda: self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.toggle_invisible(cfg)))
        self.btn_invincible = QPushButton("Toggle /INVINCIBLE")
        self.btn_invincible.clicked.connect(lambda: self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.toggle_invincible(cfg)))

        top.addWidget(self.lbl_status)
        top.addSpacing(12)
        top.addWidget(self.btn_connect)
        top.addWidget(self.btn_disconnect)
        top.addSpacing(12)
        top.addWidget(self.chk_monitor)
        top.addStretch()
        top.addWidget(self.btn_invisible)
        top.addWidget(self.btn_invincible)
        root.addLayout(top)

        split = QSplitter(Qt.Horizontal)
        root.addWidget(split, 1)

        # Left pane: Notice & Live Chat Feed
        left_w = QWidget()
        ll = QVBoxLayout(left_w)

        chat_box = QGroupBox("Live Chat, Notices & GM Feed")
        cl = QVBoxLayout(chat_box)
        self.txt_feed = QPlainTextEdit()
        self.txt_feed.setReadOnly(True)
        self.txt_feed.setPlaceholderText("Connect GM Bridge (or enable Live Monitor) to stream in-game chat, whispers, and notices here...")
        cl.addWidget(self.txt_feed, 1)

        send_row = QHBoxLayout()
        self.cmb_chat_type = QComboBox()
        self.cmb_chat_type.addItem("Notice (Yellow Banner)", CHAT_NOTICE)
        self.cmb_chat_type.addItem("GM Pink Chat", CHAT_GM_PINK)
        self.cmb_chat_type.addItem("All Chat", CHAT_ALL)
        self.cmb_chat_type.addItem("Whisper (to Player)", CHAT_WHISPER)
        self.cmb_chat_type.addItem("Global Chat", CHAT_GLOBAL)
        self.cmb_chat_type.currentIndexChanged.connect(self._on_chat_type_changed)

        self.ed_whisper_target = QLineEdit()
        self.ed_whisper_target.setPlaceholderText("Whisper Target")
        self.ed_whisper_target.setMaximumWidth(150)
        self.ed_whisper_target.setVisible(False)

        self.ed_chat_msg = QLineEdit()
        self.ed_chat_msg.setPlaceholderText("Type notice or message to broadcast in-game...")
        self.ed_chat_msg.returnPressed.connect(self._send_chat_or_notice)

        btn_send = QPushButton("Send")
        btn_send.setProperty("accent", True)
        btn_send.clicked.connect(self._send_chat_or_notice)
        btn_clear_log = QPushButton("Clear")
        btn_clear_log.clicked.connect(self.txt_feed.clear)

        send_row.addWidget(self.cmb_chat_type)
        send_row.addWidget(self.ed_whisper_target)
        send_row.addWidget(self.ed_chat_msg, 1)
        send_row.addWidget(btn_send)
        send_row.addWidget(btn_clear_log)
        cl.addLayout(send_row)
        ll.addWidget(chat_box, 1)

        # Moderation & Guild Recall Box
        mod_box = QGroupBox("Live Player Moderation & World Controls")
        mf = QFormLayout(mod_box)

        p_row = QHBoxLayout()
        self.cmb_target_char = QComboBox()
        self.cmb_target_char.setEditable(True)
        btn_find = QPushButton("/FINDUSER")
        btn_find.clicked.connect(lambda: self._run_char_cmd("FINDUSER", lambda cfg, ch: self.main_win.gm_bridge.find_user(cfg, ch)))
        btn_move = QPushButton("/MOVETOUSER")
        btn_move.clicked.connect(lambda: self._run_char_cmd("MOVETOUSER", lambda cfg, ch: self.main_win.gm_bridge.move_to_user(cfg, ch)))
        btn_recall = QPushButton("/RECALLUSER")
        btn_recall.clicked.connect(lambda: self._run_char_cmd("RECALLUSER", lambda cfg, ch: self.main_win.gm_bridge.recall_user(cfg, ch)))
        btn_totown = QPushButton("/TOTOWN")
        btn_totown.clicked.connect(lambda: self._run_char_cmd("TOTOWN", lambda cfg, ch: self.main_win.gm_bridge.send_to_town(cfg, ch)))
        btn_ban = QPushButton("Kick /BAN")
        btn_ban.setProperty("danger", True)
        btn_ban.clicked.connect(self._kick_ban_char)
        for w in (self.cmb_target_char, btn_find, btn_move, btn_recall, btn_totown, btn_ban):
            p_row.addWidget(w, 1 if w is self.cmb_target_char else 0)
        mf.addRow("Target Player:", p_row)

        g_row = QHBoxLayout()
        self.ed_guild_name = QLineEdit()
        self.ed_guild_name.setPlaceholderText("Guild name...")
        btn_rec_guild = QPushButton("/RECALLGUILD")
        btn_rec_guild.clicked.connect(self._recall_guild)
        self.sp_world_hour = QSpinBox()
        self.sp_world_hour.setRange(0, 23)
        self.sp_world_hour.setValue(12)
        self.sp_world_hour.setSuffix(":00")
        btn_time = QPushButton("Set World Time")
        btn_time.clicked.connect(
            lambda: self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.set_world_time(cfg, self.sp_world_hour.value()))
        )
        g_row.addWidget(self.ed_guild_name, 1)
        g_row.addWidget(btn_rec_guild)
        g_row.addSpacing(12)
        g_row.addWidget(self.sp_world_hour)
        g_row.addWidget(btn_time)
        mf.addRow("Guild / Time:", g_row)

        ev_row = QHBoxLayout()
        for act in ("STARTREQ", "ENDREQ", "STARTWAR", "ENDWAR", "STARTTAX", "ENDTAX"):
            b = QPushButton(f"Siege {act}")
            b.clicked.connect(
                lambda _=False, a=act: self._run_bridge_action(lambda cfg, act_name=a: self.main_win.gm_bridge.siege_action(cfg, act_name))
            )
            ev_row.addWidget(b)
        btn_ev_on = QPushButton("/EVENTON")
        btn_ev_on.clicked.connect(lambda: self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.event_toggle(cfg, True, 0)))
        btn_ev_off = QPushButton("/EVENTOFF")
        btn_ev_off.clicked.connect(lambda: self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.event_toggle(cfg, False, 0)))
        ev_row.addWidget(btn_ev_on)
        ev_row.addWidget(btn_ev_off)
        mf.addRow("Siege & Events:", ev_row)
        ll.addWidget(mod_box)
        split.addWidget(left_w)

        # Right pane: Live Monster / Unique Spawner & Dropper
        right_w = QWidget()
        rl = QVBoxLayout(right_w)

        mob_box = QGroupBox("Live Monster / Unique Spawner (/LOADMONSTER)")
        ml = QVBoxLayout(mob_box)
        mbar = QHBoxLayout()
        self.ed_mob_search = QLineEdit()
        self.ed_mob_search.setPlaceholderText("Search monster / Unique (e.g. TIGERWOMAN, URUCHI, ROC, MANGYONG)...")
        self.ed_mob_search.returnPressed.connect(self.search_monsters)
        self.cmb_mob_filter = QComboBox()
        self.cmb_mob_filter.addItem("All Monsters", "all")
        self.cmb_mob_filter.addItem("Uniques Only", "unique")
        btn_msearch = QPushButton("Search Mobs")
        btn_msearch.clicked.connect(self.search_monsters)
        mbar.addWidget(self.ed_mob_search, 1)
        mbar.addWidget(self.cmb_mob_filter)
        mbar.addWidget(btn_msearch)
        ml.addLayout(mbar)

        self.tbl_mobs = QTableWidget(0, 4)
        self.tbl_mobs.setHorizontalHeaderLabels(["ID", "CodeName128", "Level", "Rarity"])
        self.tbl_mobs.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_mobs.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_mobs.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        ml.addWidget(self.tbl_mobs, 1)

        spawn_form = QFormLayout()
        self.sp_mob_count = QSpinBox()
        self.sp_mob_count.setRange(1, 250)
        self.sp_mob_count.setValue(1)
        self.cmb_spawn_where = QComboBox()
        self.cmb_spawn_where.addItem("Near Target Player (/MOVETOUSER)", "player")
        self.cmb_spawn_where.addItem("At Selected Waypoint (/WP)", "waypoint")
        self.cmb_spawn_where.addItem("At AdminBridge Current Pos", "here")
        self.cmb_spawn_wp = QComboBox()
        self._reload_waypoint_choices()

        btn_spawn = QPushButton("Spawn Selected Monster(s) Live")
        btn_spawn.setProperty("accent", True)
        btn_spawn.clicked.connect(self._spawn_selected_mob)

        srow = QHBoxLayout()
        srow.addWidget(self.sp_mob_count)
        srow.addWidget(self.cmb_spawn_where, 1)
        srow.addWidget(self.cmb_spawn_wp, 1)
        spawn_form.addRow("Count & Location:", srow)
        spawn_form.addRow(btn_spawn)
        ml.addLayout(spawn_form)
        rl.addWidget(mob_box, 1)

        item_box = QGroupBox("Live GM Drop / MakeItem (/MAKEITEM)")
        il = QFormLayout(item_box)
        self.ed_make_item_id = QLineEdit()
        self.ed_make_item_id.setPlaceholderText("Item RefObjID (numeric) or CodeName128...")
        self.sp_make_param = QSpinBox()
        self.sp_make_param.setRange(1, 255)
        self.sp_make_param.setValue(1)
        btn_make_item = QPushButton("Drop /MakeItem at Target Location")
        btn_make_item.clicked.connect(self._make_item_live)
        il.addRow("Item ID / Code:", self.ed_make_item_id)
        il.addRow("Count / Plus (1-255):", self.sp_make_param)
        il.addRow(btn_make_item)
        rl.addWidget(item_box)

        split.addWidget(right_w)
        split.setSizes([660, 560])

    def _reload_waypoint_choices(self) -> None:
        self.cmb_spawn_wp.clear()
        for label, coords in self.tools.load_waypoints().items():
            self.cmb_spawn_wp.addItem(label, coords)

    def sync_characters(self, characters: list[dict[str, Any]]) -> None:
        cur = self.cmb_target_char.currentText().strip()
        self.cmb_target_char.clear()
        for c in characters:
            self.cmb_target_char.addItem(str(c["CharName16"]))
        if cur:
            self.cmb_target_char.setCurrentText(cur)
        self._reload_waypoint_choices()

    def _append_feed(self, line: str) -> None:
        ts = time.strftime("%H:%M:%S")
        self.txt_feed.appendPlainText(f"[{ts}] {line}")

    def _on_chat_type_changed(self) -> None:
        ctype = self.cmb_chat_type.currentData()
        self.ed_whisper_target.setVisible(ctype == CHAT_WHISPER)

    def _ensure_bridge_db_ready(self):
        cfg = self.main_win.config
        self.tools.ensure_gm_bridge_ready(cfg.gm_bridge_user, cfg.gm_bridge_password, cfg.gm_bridge_char)
        return self.main_win.bridge_config(keep_connected=True)

    def _update_conn_label(self) -> None:
        if self.main_win.gm_bridge.is_connected():
            self.lbl_status.setText(f"GM Bridge: CONNECTED ({self.main_win.config.gm_bridge_char})")
            self.lbl_status.setStyleSheet("color: #4ade80; font-weight: bold;")
        else:
            self.lbl_status.setText("GM Bridge: Disconnected")
            self.lbl_status.setStyleSheet("color: #f87171; font-weight: bold;")

    def _run_bridge_action(self, fn: Callable[[Any], str]) -> None:
        def task():
            bcfg = self._ensure_bridge_db_ready()
            msg = fn(bcfg)
            events = self.main_win.gm_bridge.pop_events()
            return msg, events

        worker = BridgeTaskWorker(task, self)
        self._workers.append(worker)

        def on_ok(res):
            msg, events = res
            self._update_conn_label()
            self._append_feed(msg)
            self._render_events(events)
            self.main_win.status_bar.showMessage(msg)

        def on_err(err: str):
            self._update_conn_label()
            self._append_feed(f"ERROR: {err}")
            self.main_win.status_bar.showMessage(f"GM Bridge error: {err}")

        worker.succeeded.connect(on_ok)
        worker.failed.connect(on_err)
        worker.finished.connect(lambda: self._workers.remove(worker) if worker in self._workers else None)
        worker.start()

    def _render_events(self, events: list[dict[str, Any]]) -> None:
        for ev in events:
            kind = ev.get("kind")
            if kind == "notice":
                self._append_feed(f"[NOTICE] {ev.get('text', '')}")
            elif kind == "chat":
                self._append_feed(f"[{ev.get('label', 'Chat')}] {ev.get('sender', '')}: {ev.get('text', '')}")
            elif kind == "gm_res":
                status = "OK" if ev.get("ok") else f"ERR({ev.get('result_code')})"
                self._append_feed(f"[GM 0x{int(ev.get('cmd_id', 0)):04X}] {status}")

    def _connect_bridge(self) -> None:
        self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.test_connection(cfg))

    def _disconnect_bridge(self) -> None:
        self.chk_monitor.setChecked(False)
        self.main_win.gm_bridge.disconnect()
        self._update_conn_label()
        self._append_feed("Disconnected GM Bridge.")

    def _toggle_monitor(self, checked: bool) -> None:
        if checked:
            self._poll_timer.start()
            self._append_feed("Live Chat & Notice Monitor enabled.")
        else:
            self._poll_timer.stop()

    def _poll_live_events(self) -> None:
        if self._poll_worker is not None and self._poll_worker.isRunning():
            return

        def task():
            bcfg = self._ensure_bridge_db_ready()
            return self.main_win.gm_bridge.poll_events(bcfg, timeout=0.2)

        w = BridgeTaskWorker(task, self)
        self._poll_worker = w
        w.succeeded.connect(lambda evs: (self._update_conn_label(), self._render_events(evs)))
        w.failed.connect(lambda err: (self.chk_monitor.setChecked(False), self._update_conn_label(), self._append_feed(f"Monitor stopped: {err}")))
        w.start()

    def _send_chat_or_notice(self) -> None:
        msg = self.ed_chat_msg.text().strip()
        if not msg:
            return
        ctype = int(self.cmb_chat_type.currentData())
        tgt = self.ed_whisper_target.text().strip()
        self.ed_chat_msg.clear()
        self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.send_chat(cfg, msg, ctype, tgt))

    def _run_char_cmd(self, _label: str, fn: Callable[[Any, str], str]) -> None:
        ch = self.cmb_target_char.currentText().strip()
        if not ch:
            QMessageBox.warning(self, "No Character", "Enter or select a character name.")
            return
        self._run_bridge_action(lambda cfg: fn(cfg, ch))

    def _kick_ban_char(self) -> None:
        ch = self.cmb_target_char.currentText().strip()
        if not ch:
            QMessageBox.warning(self, "No Character", "Enter or select a character name.")
            return
        if QMessageBox.question(self, "Confirm /BAN", f"Execute /BAN on '{ch}' (kicks/bans online character)?") != QMessageBox.Yes:
            return
        self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.kick_or_ban_user(cfg, ch))

    def _recall_guild(self) -> None:
        g = self.ed_guild_name.text().strip()
        if not g:
            QMessageBox.warning(self, "No Guild", "Enter a guild name.")
            return
        self._run_bridge_action(lambda cfg: self.main_win.gm_bridge.recall_guild(cfg, g))

    def search_monsters(self) -> None:
        term = self.ed_mob_search.text().strip()
        flt = str(self.cmb_mob_filter.currentData() or "all")
        try:
            rows = self.tools.list_monsters(search=term, limit=250)
        except Exception as exc:
            QMessageBox.critical(self, "Monster Search Failed", str(exc))
            return
        if flt == "unique":
            rows = [r for r in rows if int(r.get("Rarity") or 0) in (3, 8)]
        self._mobs = rows
        self.tbl_mobs.setSortingEnabled(False)
        self.tbl_mobs.setRowCount(len(rows))
        for idx, r in enumerate(rows):
            rar = int(r.get("Rarity") or 0)
            rar_txt = {0: "Normal", 1: "Champion", 3: "Unique", 4: "Giant", 8: "Unique (Elite)"}.get(rar, str(rar))
            self.tbl_mobs.setItem(idx, 0, mk_item(str(r["ID"]), user_data=r, align_right=True, sort_key=int(r["ID"])))
            self.tbl_mobs.setItem(idx, 1, mk_item(str(r["CodeName128"])))
            self.tbl_mobs.setItem(idx, 2, mk_item(str(r.get("Lvl") or 0), align_right=True, sort_key=int(r.get("Lvl") or 0)))
            it_r = mk_item(rar_txt)
            if rar in (3, 8):
                it_r.setForeground(QColor("#fbbf24"))
            self.tbl_mobs.setItem(idx, 3, it_r)
        self.tbl_mobs.setSortingEnabled(True)

    def _resolve_spawn_target(self) -> tuple[str, tuple[int, float, float, float, int] | None]:
        mode = self.cmb_spawn_where.currentData()
        if mode == "player":
            return self.cmb_target_char.currentText().strip(), None
        if mode == "waypoint":
            return "", self.cmb_spawn_wp.currentData()
        return "", None

    def _spawn_selected_mob(self) -> None:
        sel = self.tbl_mobs.selectedItems()
        if not sel:
            QMessageBox.warning(self, "No Monster", "Search and select a monster first.")
            return
        mob = self.tbl_mobs.item(sel[0].row(), 0).data(Qt.UserRole)
        mob_id = int(mob["ID"])
        cnt = self.sp_mob_count.value()
        tgt_char, coords = self._resolve_spawn_target()
        self._run_bridge_action(
            lambda cfg: self.main_win.gm_bridge.spawn_monster(cfg, mob_id, count=cnt, target_char=tgt_char, coords=coords)
        )

    def _make_item_live(self) -> None:
        raw = self.ed_make_item_id.text().strip()
        if not raw:
            QMessageBox.warning(self, "No Item", "Enter an item RefObjID or CodeName128.")
            return
        try:
            if raw.isdigit():
                item_id = int(raw)
            else:
                shd = self.tools.db.config.db_shard
                rows = self.tools.db.query(
                    shd,
                    f"SELECT TOP 1 ID FROM [{shd}].dbo._RefObjCommon WHERE CodeName128 = ? AND TypeID1 = 3",
                    [(raw, 200, 128)],
                )
                if not rows:
                    QMessageBox.warning(self, "Not Found", f"Item '{raw}' not found in _RefObjCommon.")
                    return
                item_id = int(rows[0]["ID"])
        except Exception as exc:
            QMessageBox.critical(self, "Lookup Failed", str(exc))
            return

        param = self.sp_make_param.value()
        tgt_char, coords = self._resolve_spawn_target()
        self._run_bridge_action(
            lambda cfg: self.main_win.gm_bridge.make_item(cfg, item_id, count_or_plus=param, target_char=tgt_char, coords=coords)
        )


class ItemMallEditorTab(QWidget):
    """Custom Item / Scroll Editor (_RefObjCommon + _RefObjItem) and F10 Silk Mall Manager."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self.selected_item: dict[str, Any] | None = None
        self.selected_mall_good: dict[str, Any] | None = None
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)

        top = QHBoxLayout()
        btn_sync = QPushButton("Sync Full DB -> Media.pk2")
        btn_sync.setProperty("accent", True)
        btn_sync.clicked.connect(self.main_win.run_full_db_to_media_sync)
        lbl_tip = QLabel("Tip: Edits to items, scrolls, and F10 Silk Mall update SQL & textdata immediately; restart server + Sync Media.pk2 for client.")
        lbl_tip.setStyleSheet("color: #93c5fd;")
        top.addWidget(btn_sync)
        top.addSpacing(12)
        top.addWidget(lbl_tip, 1)
        root.addLayout(top)

        split = QSplitter(Qt.Horizontal)
        root.addWidget(split, 1)

        # Left half: Item/Scroll Editor
        left_w = QWidget()
        ll = QVBoxLayout(left_w)
        sbar = QHBoxLayout()
        self.ed_item_search = QLineEdit()
        self.ed_item_search.setPlaceholderText("Search item CodeName128, ObjName, or ID (e.g. SPEED_UP_SUPER_SCROLL)...")
        self.ed_item_search.returnPressed.connect(self.refresh_items)
        self.cmb_item_filter = QComboBox()
        self.cmb_item_filter.addItem("Scrolls", "scrolls")
        self.cmb_item_filter.addItem("Mall Cash Items", "mall")
        self.cmb_item_filter.addItem("All Items", "all")
        self.cmb_item_filter.addItem("Consumables", "consumables")
        self.cmb_item_filter.addItem("Equipment", "equip")
        btn_search = QPushButton("Search Items")
        btn_search.clicked.connect(self.refresh_items)
        sbar.addWidget(self.ed_item_search, 1)
        sbar.addWidget(self.cmb_item_filter)
        sbar.addWidget(btn_search)
        ll.addLayout(sbar)

        self.tbl_items = QTableWidget(0, 5)
        self.tbl_items.setHorizontalHeaderLabels(["ID", "CodeName128", "Display Name", "MaxStack", "Svc"])
        self.tbl_items.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_items.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_items.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_items.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tbl_items.itemSelectionChanged.connect(self._on_item_selected)
        ll.addWidget(self.tbl_items, 1)

        ed_scroll = QScrollArea()
        ed_scroll.setWidgetResizable(True)
        ed_box = QGroupBox("Edit Selected Item / Scroll Definition")
        ef = QFormLayout(ed_box)
        self.lbl_item_code = QLabel("-")
        self.ed_eng_name = QLineEdit()
        self.ed_eng_desc = QLineEdit()

        flags_row = QHBoxLayout()
        self.chk_svc = QCheckBox("Service=1")
        self.chk_cash = QCheckBox("CashItem=1")
        self.chk_trade = QCheckBox("Trade")
        self.chk_drop = QCheckBox("Drop")
        self.chk_sell = QCheckBox("Sell")
        for cb in (self.chk_svc, self.chk_cash, self.chk_trade, self.chk_drop, self.chk_sell):
            flags_row.addWidget(cb)

        num_row = QHBoxLayout()
        self.sp_max_stack = QSpinBox()
        self.sp_max_stack.setRange(1, 100000)
        self.sp_req_lvl = QSpinBox()
        self.sp_req_lvl.setRange(0, 255)
        self.sp_price = QSpinBox()
        self.sp_price.setRange(0, 2_000_000_000)
        self.sp_sell_price = QSpinBox()
        self.sp_sell_price.setRange(0, 2_000_000_000)
        num_row.addWidget(QLabel("Stack:"))
        num_row.addWidget(self.sp_max_stack)
        num_row.addWidget(QLabel("ReqLv:"))
        num_row.addWidget(self.sp_req_lvl)
        num_row.addWidget(QLabel("Price:"))
        num_row.addWidget(self.sp_price)
        num_row.addWidget(QLabel("Sell:"))
        num_row.addWidget(self.sp_sell_price)

        self.param_edits: list[tuple[QSpinBox, QLineEdit]] = []
        ef.addRow("CodeName128:", self.lbl_item_code)
        ef.addRow("English Name:", self.ed_eng_name)
        ef.addRow("English Desc:", self.ed_eng_desc)
        ef.addRow("Flags:", flags_row)
        ef.addRow("Limits & Gold:", num_row)
        for idx in range(1, 5):
            sp_p = QSpinBox()
            sp_p.setRange(-2_000_000_000, 2_000_000_000)
            ed_d = QLineEdit()
            row_l = QHBoxLayout()
            row_l.addWidget(sp_p)
            row_l.addWidget(ed_d, 1)
            ef.addRow(f"Param{idx} / Desc{idx}:", row_l)
            self.param_edits.append((sp_p, ed_d))

        act_row = QHBoxLayout()
        btn_save_item = QPushButton("Save Item Definition")
        btn_save_item.setProperty("accent", True)
        btn_save_item.clicked.connect(self._save_item_definition)
        btn_clone_item = QPushButton("Clone as Custom Item...")
        btn_clone_item.clicked.connect(self._clone_item)
        act_row.addWidget(btn_save_item)
        act_row.addWidget(btn_clone_item)
        ef.addRow(act_row)

        ed_scroll.setWidget(ed_box)
        ll.addWidget(ed_scroll, 1)
        split.addWidget(left_w)

        # Right half: F10 Silk Mall Manager
        right_w = QWidget()
        rl = QVBoxLayout(right_w)

        mtop = QHBoxLayout()
        self.cmb_mall_tab = QComboBox()
        self.cmb_mall_tab.currentIndexChanged.connect(self.refresh_mall_goods)
        btn_mref = QPushButton("Refresh F10 Mall")
        btn_mref.clicked.connect(self.refresh_mall_tabs)
        mtop.addWidget(QLabel("F10 Mall Tab:"))
        mtop.addWidget(self.cmb_mall_tab, 1)
        mtop.addWidget(btn_mref)
        rl.addLayout(mtop)

        self.tbl_mall = QTableWidget(0, 7)
        self.tbl_mall.setHorizontalHeaderLabels(["Slot", "Item Code", "Display Name", "Qty", "Silk", "Gift", "Points"])
        self.tbl_mall.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_mall.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_mall.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_mall.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tbl_mall.itemSelectionChanged.connect(self._on_mall_selected)
        rl.addWidget(self.tbl_mall, 1)

        mall_ed = QGroupBox("Edit Selected Mall Entry / Add Selected Item to Mall")
        mf = QFormLayout(mall_ed)
        self.lbl_mall_pkg = QLabel("-")
        self.sp_mall_qty = QSpinBox()
        self.sp_mall_qty.setRange(1, 100000)
        self.sp_mall_qty.setValue(1)
        self.sp_mall_silk = QSpinBox()
        self.sp_mall_silk.setRange(0, 1_000_000)
        self.sp_mall_silk.setValue(10)
        self.sp_mall_gift = QSpinBox()
        self.sp_mall_gift.setRange(0, 1_000_000)
        self.sp_mall_point = QSpinBox()
        self.sp_mall_point.setRange(0, 1_000_000)
        self.chk_mall_svc = QCheckBox("Enabled (Service=1)")
        self.chk_mall_svc.setChecked(True)

        prices_row = QHBoxLayout()
        prices_row.addWidget(QLabel("Qty:"))
        prices_row.addWidget(self.sp_mall_qty)
        prices_row.addWidget(QLabel("Silk:"))
        prices_row.addWidget(self.sp_mall_silk)
        prices_row.addWidget(QLabel("Gift:"))
        prices_row.addWidget(self.sp_mall_gift)
        prices_row.addWidget(QLabel("Points:"))
        prices_row.addWidget(self.sp_mall_point)

        mbtns = QHBoxLayout()
        btn_mall_save = QPushButton("Update Mall Price/Qty")
        btn_mall_save.setProperty("accent", True)
        btn_mall_save.clicked.connect(self._update_mall_good)
        btn_mall_add = QPushButton("Add Left-Selected Item -> Mall Tab")
        btn_mall_add.clicked.connect(self._add_selected_item_to_mall)
        btn_mall_del = QPushButton("Remove Entry")
        btn_mall_del.setProperty("danger", True)
        btn_mall_del.clicked.connect(self._remove_mall_good)
        mbtns.addWidget(btn_mall_save)
        mbtns.addWidget(btn_mall_add)
        mbtns.addWidget(btn_mall_del)

        mf.addRow("Package:", self.lbl_mall_pkg)
        mf.addRow("Pricing & Qty:", prices_row)
        mf.addRow("", self.chk_mall_svc)
        mf.addRow(mbtns)
        rl.addWidget(mall_ed)

        split.addWidget(right_w)
        split.setSizes([640, 620])

    def refresh(self) -> None:
        self.refresh_items()
        self.refresh_mall_tabs()

    def refresh_items(self) -> None:
        term = self.ed_item_search.text().strip()
        flt = str(self.cmb_item_filter.currentData() or "all")
        try:
            rows = self.tools.list_items_for_editor(search=term, filter_kind=flt, limit=300)
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading items: {exc}")
            return
        self.tbl_items.setSortingEnabled(False)
        self.tbl_items.setRowCount(len(rows))
        for idx, r in enumerate(rows):
            svc = int(r.get("Service") or 0)
            self.tbl_items.setItem(idx, 0, mk_item(str(r["ID"]), user_data=r, align_right=True, sort_key=int(r["ID"])))
            self.tbl_items.setItem(idx, 1, mk_item(str(r["CodeName128"])))
            self.tbl_items.setItem(idx, 2, mk_item(str(r.get("DisplayName") or "")))
            self.tbl_items.setItem(idx, 3, mk_item(str(r.get("MaxStack") or 1), align_right=True, sort_key=int(r.get("MaxStack") or 1)))
            it_s = mk_item("ON" if svc else "OFF")
            it_s.setForeground(QColor("#4ade80" if svc else "#f87171"))
            self.tbl_items.setItem(idx, 4, it_s)
        self.tbl_items.setSortingEnabled(True)

    def _on_item_selected(self) -> None:
        sel = self.tbl_items.selectedItems()
        if not sel:
            return
        r = self.tbl_items.item(sel[0].row(), 0).data(Qt.UserRole)
        if not r:
            return
        try:
            detail = self.tools.get_item_editor_detail(int(r["ID"]))
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading item details: {exc}")
            return
        if not detail:
            return
        self.selected_item = detail
        self.lbl_item_code.setText(f"{detail['CodeName128']} (ID={detail['ID']}, Link={detail['Link']})")
        self.ed_eng_name.setText(str(detail.get("EnglishName") or ""))
        self.ed_eng_desc.setText(str(detail.get("EnglishDesc") or ""))
        self.chk_svc.setChecked(bool(detail.get("Service")))
        self.chk_cash.setChecked(bool(detail.get("CashItem")))
        self.chk_trade.setChecked(bool(detail.get("CanTrade")))
        self.chk_drop.setChecked(bool(detail.get("CanDrop")))
        self.chk_sell.setChecked(bool(detail.get("CanSell")))
        self.sp_max_stack.setValue(max(1, int(detail.get("MaxStack") or 1)))
        self.sp_req_lvl.setValue(max(0, min(255, int(detail.get("ReqLevel1") or 0))))
        self.sp_price.setValue(max(0, int(detail.get("Price") or 0)))
        self.sp_sell_price.setValue(max(0, int(detail.get("SellPrice") or 0)))
        for idx, (sp_p, ed_d) in enumerate(self.param_edits, start=1):
            sp_p.setValue(int(detail.get(f"Param{idx}") if detail.get(f"Param{idx}") is not None else -1))
            ed_d.setText(str(detail.get(f"Desc{idx}_128") or "xxx").strip())

    def _save_item_definition(self) -> None:
        if not self.selected_item:
            return
        try:
            self.tools.update_item_definition(
                ref_obj_id=int(self.selected_item["ID"]),
                service=1 if self.chk_svc.isChecked() else 0,
                cash_item=1 if self.chk_cash.isChecked() else 0,
                can_trade=1 if self.chk_trade.isChecked() else 0,
                can_drop=1 if self.chk_drop.isChecked() else 0,
                can_sell=1 if self.chk_sell.isChecked() else 0,
                price=self.sp_price.value(),
                sell_price=self.sp_sell_price.value(),
                req_level1=self.sp_req_lvl.value(),
                max_stack=self.sp_max_stack.value(),
                param1=self.param_edits[0][0].value(),
                desc1=self.param_edits[0][1].text(),
                param2=self.param_edits[1][0].value(),
                desc2=self.param_edits[1][1].text(),
                param3=self.param_edits[2][0].value(),
                desc3=self.param_edits[2][1].text(),
                param4=self.param_edits[3][0].value(),
                desc4=self.param_edits[3][1].text(),
                english_name=self.ed_eng_name.text(),
                english_desc=self.ed_eng_desc.text(),
            )
            self.refresh_items()
            self.main_win.status_bar.showMessage(f"Saved item definition '{self.selected_item['CodeName128']}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Item Failed", str(exc))

    def _clone_item(self) -> None:
        if not self.selected_item:
            QMessageBox.warning(self, "No Item", "Select a source item to clone first.")
            return
        dlg = CloneItemDialog(
            str(self.selected_item["CodeName128"]),
            str(self.selected_item.get("EnglishName") or self.selected_item["CodeName128"]),
            self,
        )
        if dlg.exec() != QDialog.Accepted:
            return
        try:
            res = self.tools.clone_item_definition(
                src_ref_obj_id=int(self.selected_item["ID"]),
                new_codename=dlg.ed_code.text(),
                english_name=dlg.ed_name.text(),
                english_desc=dlg.ed_desc.text(),
            )
            self.ed_item_search.setText(res["codename"])
            self.cmb_item_filter.setCurrentIndex(2)
            self.refresh_items()
            self.main_win.status_bar.showMessage(f"Cloned item '{res['codename']}' (ID={res['id']}).")
        except Exception as exc:
            QMessageBox.critical(self, "Clone Item Failed", str(exc))

    def refresh_mall_tabs(self) -> None:
        try:
            tabs = self.tools.list_mall_tabs()
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading Mall tabs: {exc}")
            return
        cur = self.cmb_mall_tab.currentData()
        self.cmb_mall_tab.blockSignals(True)
        self.cmb_mall_tab.clear()
        for t in tabs:
            code = str(t["CodeName128"])
            suffix = "" if int(t.get("Service") or 0) == 1 else " [OFF]"
            self.cmb_mall_tab.addItem(f"{code}{suffix}", code)
        if cur:
            idx = self.cmb_mall_tab.findData(cur)
            if idx >= 0:
                self.cmb_mall_tab.setCurrentIndex(idx)
        self.cmb_mall_tab.blockSignals(False)
        self.refresh_mall_goods()

    def refresh_mall_goods(self) -> None:
        tab = self.cmb_mall_tab.currentData()
        if not tab:
            return
        try:
            rows = self.tools.list_mall_goods(str(tab))
        except Exception as exc:
            self.main_win.status_bar.showMessage(f"Failed loading Mall goods: {exc}")
            return
        self.tbl_mall.setSortingEnabled(False)
        self.tbl_mall.setRowCount(len(rows))
        for idx, r in enumerate(rows):
            self.tbl_mall.setItem(idx, 0, mk_item(str(r["SlotIndex"]), user_data=r, align_right=True, sort_key=int(r["SlotIndex"])))
            self.tbl_mall.setItem(idx, 1, mk_item(str(r.get("RefItemCodeName") or "")))
            self.tbl_mall.setItem(idx, 2, mk_item(str(r.get("DisplayName") or "")))
            self.tbl_mall.setItem(idx, 3, mk_item(str(r.get("Quantity") or 1), align_right=True, sort_key=int(r.get("Quantity") or 1)))
            self.tbl_mall.setItem(idx, 4, mk_item(str(r.get("SilkCost") or 0), align_right=True, sort_key=int(r.get("SilkCost") or 0)))
            self.tbl_mall.setItem(idx, 5, mk_item(str(r.get("GiftSilkCost") or 0), align_right=True, sort_key=int(r.get("GiftSilkCost") or 0)))
            self.tbl_mall.setItem(idx, 6, mk_item(str(r.get("PointCost") or 0), align_right=True, sort_key=int(r.get("PointCost") or 0)))
        self.tbl_mall.setSortingEnabled(True)

    def _on_mall_selected(self) -> None:
        sel = self.tbl_mall.selectedItems()
        if not sel:
            return
        r = self.tbl_mall.item(sel[0].row(), 0).data(Qt.UserRole)
        if not r:
            return
        self.selected_mall_good = r
        self.lbl_mall_pkg.setText(str(r["RefPackageItemCodeName"]))
        self.sp_mall_qty.setValue(max(1, int(r.get("Quantity") or 1)))
        self.sp_mall_silk.setValue(max(0, int(r.get("SilkCost") or 0)))
        self.sp_mall_gift.setValue(max(0, int(r.get("GiftSilkCost") or 0)))
        self.sp_mall_point.setValue(max(0, int(r.get("PointCost") or 0)))
        self.chk_mall_svc.setChecked(bool(r.get("Service")))

    def _update_mall_good(self) -> None:
        if not self.selected_mall_good:
            return
        try:
            self.tools.update_mall_good(
                tab_code=str(self.selected_mall_good["RefTabCodeName"]),
                pkg_code=str(self.selected_mall_good["RefPackageItemCodeName"]),
                silk_cost=self.sp_mall_silk.value(),
                gift_silk_cost=self.sp_mall_gift.value(),
                point_cost=self.sp_mall_point.value(),
                quantity=self.sp_mall_qty.value(),
                service=1 if self.chk_mall_svc.isChecked() else 0,
            )
            self.refresh_mall_goods()
            self.main_win.status_bar.showMessage("Updated F10 Mall entry.")
        except Exception as exc:
            QMessageBox.critical(self, "Update Mall Entry Failed", str(exc))

    def _add_selected_item_to_mall(self) -> None:
        if not self.selected_item:
            QMessageBox.warning(self, "No Item", "Select an item in the left Item table first.")
            return
        tab = self.cmb_mall_tab.currentData()
        if not tab:
            return
        try:
            pkg = self.tools.add_item_to_mall(
                tab_code=str(tab),
                item_codename=str(self.selected_item["CodeName128"]),
                silk_cost=self.sp_mall_silk.value(),
                gift_silk_cost=self.sp_mall_gift.value(),
                point_cost=self.sp_mall_point.value(),
                data_qty=self.sp_mall_qty.value(),
            )
            self.refresh_mall_goods()
            self.main_win.status_bar.showMessage(f"Added {pkg} to {tab} ({self.sp_mall_silk.value()} Silk).")
        except Exception as exc:
            QMessageBox.critical(self, "Add to Mall Failed", str(exc))

    def _remove_mall_good(self) -> None:
        if not self.selected_mall_good:
            return
        tab = str(self.selected_mall_good["RefTabCodeName"])
        pkg = str(self.selected_mall_good["RefPackageItemCodeName"])
        if QMessageBox.question(self, "Remove Mall Entry", f"Remove {pkg} from {tab}?") != QMessageBox.Yes:
            return
        try:
            self.tools.remove_mall_good(tab, pkg)
            self.selected_mall_good = None
            self.refresh_mall_goods()
            self.main_win.status_bar.showMessage(f"Removed {pkg} from {tab}.")
        except Exception as exc:
            QMessageBox.critical(self, "Remove Failed", str(exc))


SERVER_MODULES_WITH_PORTS: list[tuple[str, str, int | None, str]] = [
    ("1. Certification & Billing", "Replace.Certification.exe", 32000, "Account Auth & Silk Billing (Ports 32000 / 15778)"),
    ("2. GlobalManager", "GlobalManager.exe", 15880, "Master Server Coordinator (Port 15880)"),
    ("3. MachineManager", "MachineManager.exe", 25880, "Server Hardware & Node Monitor (Port 25880)"),
    ("4. DownloadServer", "DownloadServer.exe", 15881, "Game Client Patch Server (Port 15881)"),
    ("5. GatewayServer", "GatewayServer.exe", 15779, "Login Gate & Server List (Port 15779)"),
    ("6. FarmManager", "FarmManager.exe", 15882, "World Cluster Coordinator (Port 15882)"),
    ("7. SR_ShardManager", "SR_ShardManager.exe", 15883, "Characters, Items & Guilds Sync (Port 15883)"),
    ("8. AgentServer", "AgentServer.exe", 15884, "Player Connection Proxy (Port 15884)"),
    ("9. SR_GameServer", "SR_GameServer.exe", 15885, "Game World, Mobs & Combat (Port 15885)"),
    ("10. SMC", "SMC.exe", None, "Server Management Console (Start/Stop Services)"),
]


class ServerControlTab(QWidget):
    """Server Processes, Live Port Health, Fatal/Crash Log Inspector & SQL Backup/Restore."""

    def __init__(self, tools: VsroAdminTools, main_win) -> None:
        super().__init__()
        self.tools = tools
        self.main_win = main_win
        self._workers: list[BridgeTaskWorker] = []
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)

        bar = QHBoxLayout()
        btn_check = QPushButton("Refresh Processes, Ports & Logs")
        btn_check.clicked.connect(self.refresh_all)
        btn_start = QPushButton("Start Server (Ordered Launcher + Monitor)")
        btn_start.setProperty("accent", True)
        btn_start.clicked.connect(self.main_win.launch_server_bat)
        btn_stop = QPushButton("Stop All Server Processes")
        btn_stop.setProperty("danger", True)
        btn_stop.clicked.connect(self.main_win.stop_server_bat)
        btn_sync = QPushButton("Sync Full DB -> Media.pk2")
        btn_sync.clicked.connect(self.main_win.run_full_db_to_media_sync)
        bar.addWidget(btn_check)
        bar.addWidget(btn_start)
        bar.addWidget(btn_stop)
        bar.addSpacing(12)
        bar.addWidget(btn_sync)
        bar.addStretch()
        root.addLayout(bar)

        split = QSplitter(Qt.Vertical)
        root.addWidget(split, 1)

        self.tbl_procs = QTableWidget(len(SERVER_MODULES_WITH_PORTS), 5)
        self.tbl_procs.setHorizontalHeaderLabels(
            ["Startup Order / Module", "Executable", "In-Game Role & Port", "Process", "TCP Port"]
        )
        self.tbl_procs.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tbl_procs.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tbl_procs.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        split.addWidget(self.tbl_procs)

        bottom_split = QSplitter(Qt.Horizontal)

        # Left bottom: SQL Server Backups & Restore
        bak_box = QGroupBox("SQL Server Backups & Restore (All 4 vSRO DBs)")
        bl = QVBoxLayout(bak_box)
        bbar = QHBoxLayout()
        self.btn_backup_now = QPushButton("Backup All 4 Databases Now")
        self.btn_backup_now.setProperty("accent", True)
        self.btn_backup_now.clicked.connect(self._backup_now)
        btn_restore = QPushButton("Restore Selected .bak")
        btn_restore.setProperty("danger", True)
        btn_restore.clicked.connect(self._restore_selected)
        btn_open_bak = QPushButton("Open Folder")
        btn_open_bak.clicked.connect(self._open_backup_dir)
        bbar.addWidget(self.btn_backup_now)
        bbar.addWidget(btn_restore)
        bbar.addWidget(btn_open_bak)
        bbar.addStretch()
        bl.addLayout(bbar)

        self.tbl_backups = QTableWidget(0, 4)
        self.tbl_backups.setHorizontalHeaderLabels(["Snapshot", "Database", "Size (MB)", "Created"])
        self.tbl_backups.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_backups.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_backups.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        bl.addWidget(self.tbl_backups, 1)
        bottom_split.addWidget(bak_box)

        # Right bottom: Fatal Logs & Crash Dumps
        log_box = QGroupBox("Server Fatal Logs & Crash Dumps")
        ll = QVBoxLayout(log_box)
        lbar = QHBoxLayout()
        btn_clean_dmp = QPushButton("Delete Crash .dmp Files")
        btn_clean_dmp.clicked.connect(self._clean_dumps)
        lbar.addWidget(QLabel("Select a log file to inspect its latest lines:"))
        lbar.addStretch()
        lbar.addWidget(btn_clean_dmp)
        ll.addLayout(lbar)

        log_inner = QSplitter(Qt.Horizontal)
        self.tbl_srv_logs = QTableWidget(0, 3)
        self.tbl_srv_logs.setHorizontalHeaderLabels(["File", "Size", "Modified"])
        self.tbl_srv_logs.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_srv_logs.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_srv_logs.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_srv_logs.itemSelectionChanged.connect(self._on_srv_log_selected)
        self.txt_srv_log = QPlainTextEdit()
        self.txt_srv_log.setReadOnly(True)
        log_inner.addWidget(self.tbl_srv_logs)
        log_inner.addWidget(self.txt_srv_log)
        log_inner.setSizes([280, 420])
        ll.addWidget(log_inner, 1)
        bottom_split.addWidget(log_box)

        bottom_split.setSizes([560, 660])
        split.addWidget(bottom_split)
        split.setSizes([310, 360])

    def refresh_all(self) -> None:
        self.refresh_processes_and_ports()
        self.refresh_backups()
        self.refresh_logs()

    def refresh_processes_and_ports(self) -> None:
        running: set[str] = set()
        try:
            out = subprocess.check_output(
                ["tasklist", "/FO", "CSV", "/NH"],
                text=True,
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
            for line in out.splitlines():
                if line.startswith('"'):
                    running.add(line.split('"', 2)[1].lower())
        except Exception:
            pass

        ports = [p for _, _, p, _ in SERVER_MODULES_WITH_PORTS if p is not None]
        port_state = self.tools.check_tcp_ports(ports, host="127.0.0.1")

        self.tbl_procs.setSortingEnabled(False)
        for idx, (label, exe, port, desc) in enumerate(SERVER_MODULES_WITH_PORTS):
            is_up = exe.lower() in running
            self.tbl_procs.setItem(idx, 0, mk_item(label, sort_key=idx))
            self.tbl_procs.setItem(idx, 1, mk_item(exe))
            self.tbl_procs.setItem(idx, 2, mk_item(desc))
            st = mk_item("RUNNING" if is_up else "STOPPED")
            st.setForeground(QColor("#4ade80" if is_up else "#f87171"))
            self.tbl_procs.setItem(idx, 3, st)
            if port is None:
                pt = mk_item("-")
            else:
                listening = bool(port_state.get(port))
                pt = mk_item(f"{port}: OPEN" if listening else f"{port}: CLOSED")
                pt.setForeground(QColor("#4ade80" if listening else "#fbbf24" if is_up else "#f87171"))
            self.tbl_procs.setItem(idx, 4, pt)
        self.tbl_procs.setSortingEnabled(True)

    def refresh_backups(self) -> None:
        rows = self.tools.list_db_backups()
        self.tbl_backups.setSortingEnabled(False)
        self.tbl_backups.setRowCount(len(rows))
        for idx, r in enumerate(rows):
            self.tbl_backups.setItem(idx, 0, mk_item(r["folder"], user_data=r))
            self.tbl_backups.setItem(idx, 1, mk_item(r["db_name"]))
            self.tbl_backups.setItem(idx, 2, mk_item(f"{r['size_mb']:.2f}", align_right=True, sort_key=r["size_mb"]))
            self.tbl_backups.setItem(idx, 3, mk_item(r["mtime"]))
        self.tbl_backups.setSortingEnabled(True)

    def refresh_logs(self) -> None:
        info = self.tools.list_server_logs_and_dumps()
        items: list[dict[str, Any]] = []
        for lg in info["logs"]:
            items.append({"kind": "log", "name": lg["name"], "size": f"{lg['size_kb']} KB", "mtime": lg["mtime"], "path": lg["path"]})
        for dm in info["dumps"]:
            items.append({"kind": "dmp", "name": dm["name"], "size": f"{dm['size_mb']} MB", "mtime": dm["mtime"], "path": dm["path"]})
        self.tbl_srv_logs.setSortingEnabled(False)
        self.tbl_srv_logs.setRowCount(len(items))
        for idx, it in enumerate(items):
            item_cell = mk_item(it["name"], user_data=it)
            if it["kind"] == "log":
                item_cell.setForeground(QColor("#93c5fd"))
            else:
                item_cell.setForeground(QColor("#fca5a5"))
            self.tbl_srv_logs.setItem(idx, 0, item_cell)
            self.tbl_srv_logs.setItem(idx, 1, mk_item(it["size"], align_right=True))
            self.tbl_srv_logs.setItem(idx, 2, mk_item(it["mtime"]))
        self.tbl_srv_logs.setSortingEnabled(True)

    def _on_srv_log_selected(self) -> None:
        sel = self.tbl_srv_logs.selectedItems()
        if not sel:
            return
        it = self.tbl_srv_logs.item(sel[0].row(), 0).data(Qt.UserRole)
        if not it:
            return
        if it["kind"] == "dmp":
            self.txt_srv_log.setPlainText(
                f"Crash dump binary:\n{it['path']}\nSize: {it['size']}\nCreated: {it['mtime']}"
            )
        else:
            self.txt_srv_log.setPlainText(self.tools.read_text_tail(it["path"], max_lines=250) or "(Empty log file)")

    def _backup_now(self) -> None:
        self.btn_backup_now.setEnabled(False)
        self.main_win.status_bar.showMessage("Backing up all 4 SQL Server databases...")
        w = BridgeTaskWorker(lambda: self.tools.backup_all_databases(), self)
        self._workers.append(w)

        def ok(paths):
            self.btn_backup_now.setEnabled(True)
            self.refresh_backups()
            self.main_win.status_bar.showMessage(f"Backed up {len(paths)} databases successfully.")
            QMessageBox.information(self, "SQL Backup Complete", "\n".join(paths))

        def err(msg: str):
            self.btn_backup_now.setEnabled(True)
            QMessageBox.critical(self, "SQL Backup Failed", msg)

        w.succeeded.connect(ok)
        w.failed.connect(err)
        w.finished.connect(lambda: self._workers.remove(w) if w in self._workers else None)
        w.start()

    def _restore_selected(self) -> None:
        sel = self.tbl_backups.selectedItems()
        if not sel:
            QMessageBox.warning(self, "No Backup", "Select a .bak file to restore.")
            return
        bak = self.tbl_backups.item(sel[0].row(), 0).data(Qt.UserRole)
        db_name = bak["db_name"]
        if (
            QMessageBox.warning(
                self,
                "Confirm Database Restore",
                f"Overwrite database '{db_name}' with:\n{bak['path']}\n\nStop the vSRO server before restoring. Continue?",
                QMessageBox.Yes | QMessageBox.No,
            )
            != QMessageBox.Yes
        ):
            return
        self.main_win.status_bar.showMessage(f"Restoring {db_name}...")
        w = BridgeTaskWorker(lambda: self.tools.restore_database(db_name, bak["path"]), self)
        self._workers.append(w)
        w.succeeded.connect(lambda _: (self.main_win.status_bar.showMessage(f"Restored {db_name}."), self.main_win.refresh_all(False)))
        w.failed.connect(lambda msg: QMessageBox.critical(self, "Restore Failed", msg))
        w.finished.connect(lambda: self._workers.remove(w) if w in self._workers else None)
        w.start()

    def _open_backup_dir(self) -> None:
        bdir = self.tools.default_backup_dir()
        bdir.mkdir(parents=True, exist_ok=True)
        os.startfile(str(bdir))

    def _clean_dumps(self) -> None:
        sdir = Path(self.tools.db.config.server_dir)
        dmps = list(sdir.glob("*.dmp")) if sdir.is_dir() else []
        if not dmps:
            QMessageBox.information(self, "No Crash Dumps", "No .dmp files found in server folder.")
            return
        if QMessageBox.question(self, "Delete Crash Dumps", f"Delete {len(dmps)} *.dmp file(s) from {sdir}?") != QMessageBox.Yes:
            return
        deleted = 0
        for p in dmps:
            try:
                p.unlink()
                deleted += 1
            except OSError:
                pass
        self.refresh_logs()
        self.main_win.status_bar.showMessage(f"Deleted {deleted} crash dump file(s).")
