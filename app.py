"""vSRO Admin Tool - User-friendly Silkroad Online Admin GUI for Accounts, Gold, Items, and Server."""

from __future__ import annotations

import subprocess
import sys
import time
from pathlib import Path
from typing import Any

import pythoncom
from PySide6.QtCore import Qt, QThread, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QPalette
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QStatusBar,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from cache_store import AdminCacheStore
from db import (
    SECURITY_RANKS,
    DbConfig,
    VsroDatabase,
    is_valid_md5,
    md5_hex,
)
from db_tools import VsroAdminTools
from game_translator import (
    GAME_ROLES,
    HWAN_TITLES,
    MAGIC_OPT_INFO,
    STORAGE_NAMES,
    TOWN_TELEPORTS,
    decode_mag_param,
    decode_variance,
    describe_slot,
    encode_variance,
    format_char_model_name,
    format_magic_value,
    get_item_category,
    get_item_degree,
    get_item_rarity,
    get_magic_option_range,
    get_variance_kind,
    summarize_mag_params,
    summarize_variance,
)
from gm_bridge import BridgeConfig, LiveGmBridge, format_wp_command
from ui_advanced_tabs import (
    BridgeTaskWorker,
    ItemMallEditorTab,
    LiveGmConsoleTab,
    ServerControlTab,
)
from ui_extra_tabs import (
    EquipmentSetDialog,
    GameLogsTab,
    GuildsFortressTab,
    MonsterDropsTab,
    NpcClonerChatTab,
    SchedulesConfigTab,
    SkillsMasteryJobTab,
)

APP_DIR = Path(__file__).resolve().parent
CONFIG_PATH = APP_DIR / "config.json"
CACHE_PATH = APP_DIR / "cache" / "db_cache.json"
ROOT_DIR = APP_DIR.parent
SORT_KEY_ROLE = Qt.UserRole + 1


def log(msg: str) -> None:
    """Print timestamped diagnostic messages to the foreground terminal."""
    ts = time.strftime("%H:%M:%S")
    print(f"[{ts}] {msg}", flush=True)


def make_bridge_config(cfg: DbConfig, keep_connected: bool = True) -> BridgeConfig:
    """Build BridgeConfig from persisted DbConfig settings."""
    return BridgeConfig(
        gateway_host=cfg.gm_bridge_host,
        gateway_port=int(cfg.gm_bridge_port),
        locale=int(cfg.gm_bridge_locale),
        client_version=int(cfg.gm_bridge_version),
        username=cfg.gm_bridge_user,
        password=cfg.gm_bridge_password,
        char_name=cfg.gm_bridge_char,
        keep_connected=keep_connected,
    )


class LiveTeleportWorker(QThread):
    """Background worker so live GM Bridge socket teleport never stalls Qt UI."""

    succeeded = Signal(str)
    failed = Signal(str)

    def __init__(
        self,
        db_cfg: DbConfig,
        bridge: LiveGmBridge,
        char_name: str,
        town_label: str,
        reg: int,
        x: float,
        y: float,
        z: float,
        world_id: int,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.db_cfg = db_cfg
        self.bridge = bridge
        self.char_name = char_name
        self.town_label = town_label
        self.reg = reg
        self.x = x
        self.y = y
        self.z = z
        self.world_id = world_id

    def run(self) -> None:
        pythoncom.CoInitialize()
        try:
            tools = VsroAdminTools(VsroDatabase(self.db_cfg))
            tools.ensure_gm_bridge_ready(
                self.db_cfg.gm_bridge_user,
                self.db_cfg.gm_bridge_password,
                self.db_cfg.gm_bridge_char,
            )
            bcfg = make_bridge_config(self.db_cfg, keep_connected=True)
            self.bridge.teleport_live(
                bcfg, self.char_name, self.reg, self.x, self.y, self.z, self.world_id
            )
            self.succeeded.emit(
                f"Teleported '{self.char_name}' live to {self.town_label} via GM Bridge (SQL fallback also updated)."
            )
        except Exception as exc:
            self.failed.emit(str(exc))
        finally:
            pythoncom.CoUninitialize()


class RefreshWorker(QThread):
    """Background worker so SQL Server loading never freezes the Qt UI thread."""

    finished_data = Signal(dict)
    failed = Signal(str)

    def __init__(
        self,
        config: DbConfig,
        acc_search: str,
        char_search: str,
        load_catalog: bool,
        load_magic_opts: bool,
        load_char_models: bool = True,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.config = config
        self.acc_search = acc_search
        self.char_search = char_search
        self.load_catalog = load_catalog
        self.load_magic_opts = load_magic_opts
        self.load_char_models = load_char_models

    def run(self) -> None:
        pythoncom.CoInitialize()
        try:
            db = VsroDatabase(self.config)
            tools = VsroAdminTools(db)
            log(f"Connecting to SQL Server '{self.config.sql_server}'...")
            ver = db.test_connection()
            log(f"Connected: {ver}")

            accounts = db.list_accounts(self.acc_search)
            log(f"Loaded {len(accounts)} account(s).")

            characters = db.list_characters(self.char_search)
            log(f"Loaded {len(characters)} character(s).")

            catalog = None
            if self.load_catalog:
                log("Loading item catalog...")
                catalog = db.load_item_catalog()
                log(f"Loaded {len(catalog)} catalog item(s).")

            magic_opts = None
            if self.load_magic_opts:
                log("Loading Blue/Magic option definitions...")
                magic_opts = db.load_magic_options()
                log(f"Loaded {len(magic_opts)} magic option definition(s).")

            char_models = None
            if self.load_char_models:
                char_models = tools.list_char_models()

            self.finished_data.emit(
                {
                    "version": ver,
                    "accounts": accounts,
                    "characters": characters,
                    "catalog": catalog,
                    "magic_opts": magic_opts,
                    "char_models": char_models,
                }
            )
        except Exception as exc:
            log(f"ERROR during DB refresh: {exc}")
            self.failed.emit(str(exc))
        finally:
            pythoncom.CoUninitialize()


SERVER_MODULES = [
    ("1. Certification & Billing", "Replace.Certification.exe", "Account Auth & Silk Billing (Ports 32000 / 15778)"),
    ("2. GlobalManager", "GlobalManager.exe", "Master Server Coordinator (Port 15880)"),
    ("3. MachineManager", "MachineManager.exe", "Server Hardware & Node Monitor (Port 25880)"),
    ("4. DownloadServer", "DownloadServer.exe", "Game Client Patch Server (Port 15881)"),
    ("5. GatewayServer", "GatewayServer.exe", "Login Gate & Server List (Port 15779)"),
    ("6. FarmManager", "FarmManager.exe", "World Cluster Coordinator (Port 15882)"),
    ("7. SR_ShardManager", "SR_ShardManager.exe", "Characters, Items & Guilds Sync (Port 15883)"),
    ("8. AgentServer", "AgentServer.exe", "Player Connection Proxy (Port 15884)"),
    ("9. SR_GameServer", "SR_GameServer.exe", "Game World, Mobs & Combat (Port 15885)"),
    ("10. SMC", "SMC.exe", "Server Management Console (Start/Stop Services)"),
]


def apply_dark_theme(app: QApplication) -> None:
    """Apply a refined dark Fusion palette and custom QSS styling."""
    app.setStyle("Fusion")
    palette = QPalette()
    palette.setColor(QPalette.Window, QColor(24, 27, 34))
    palette.setColor(QPalette.WindowText, QColor(232, 236, 244))
    palette.setColor(QPalette.Base, QColor(18, 20, 26))
    palette.setColor(QPalette.AlternateBase, QColor(30, 34, 43))
    palette.setColor(QPalette.ToolTipBase, QColor(30, 34, 43))
    palette.setColor(QPalette.ToolTipText, QColor(232, 236, 244))
    palette.setColor(QPalette.Text, QColor(232, 236, 244))
    palette.setColor(QPalette.Button, QColor(42, 47, 59))
    palette.setColor(QPalette.ButtonText, QColor(232, 236, 244))
    palette.setColor(QPalette.BrightText, Qt.red)
    palette.setColor(QPalette.Link, QColor(88, 166, 255))
    palette.setColor(QPalette.Highlight, QColor(37, 99, 235))
    palette.setColor(QPalette.HighlightedText, Qt.white)
    app.setPalette(palette)
    app.setStyleSheet(
        """
        QMainWindow, QDialog {
            background-color: #181b22;
        }
        QToolTip {
            background-color: #1e222c;
            color: #e8ecf4;
            border: 1px solid #475569;
            padding: 5px 8px;
            border-radius: 4px;
        }
        QTabWidget::pane {
            border: 1px solid #2e3442;
            border-radius: 6px;
            background-color: #1b1f27;
            top: -1px;
        }
        QTabBar::tab {
            background-color: #232833;
            color: #9aa5b8;
            padding: 7px 12px;
            margin-right: 2px;
            border: 1px solid #2e3442;
            border-bottom: none;
            border-top-left-radius: 5px;
            border-top-right-radius: 5px;
            font-weight: 600;
        }
        QTabBar::tab:hover {
            background-color: #2b3140;
            color: #e2e8f0;
        }
        QTabBar::tab:selected {
            background-color: #1b1f27;
            color: #60a5fa;
            border-top: 2px solid #3b82f6;
        }
        QGroupBox {
            border: 1px solid #323846;
            border-radius: 6px;
            margin-top: 12px;
            padding-top: 12px;
            font-weight: bold;
            background-color: #1d212a;
        }
        QGroupBox::title {
            subcontrol-origin: margin;
            left: 10px;
            padding: 0 6px;
            color: #7dd3fc;
        }
        QLineEdit, QComboBox, QSpinBox, QTextEdit, QPlainTextEdit {
            padding: 5px 8px;
            border: 1px solid #3b4252;
            border-radius: 4px;
            background-color: #12141a;
            color: #e8ecf4;
        }
        QLineEdit:focus, QComboBox:focus, QSpinBox:focus {
            border-color: #3b82f6;
        }
        QTableWidget {
            gridline-color: #2a303d;
            border: 1px solid #323846;
            border-radius: 4px;
            selection-background-color: #2563eb;
            alternate-background-color: #1a1e26;
        }
        QPushButton {
            padding: 6px 12px;
            border: 1px solid #424a5c;
            border-radius: 4px;
            background-color: #282e3b;
            color: #e2e8f0;
        }
        QPushButton:hover {
            background-color: #343c4d;
            border-color: #5a657d;
        }
        QPushButton:pressed {
            background-color: #1f2430;
        }
        QPushButton[accent="true"] {
            background-color: #2563eb;
            border-color: #3b82f6;
            color: white;
            font-weight: bold;
        }
        QPushButton[accent="true"]:hover {
            background-color: #1d4ed8;
        }
        QPushButton[danger="true"] {
            background-color: #991b1b;
            border-color: #dc2626;
            color: white;
            font-weight: bold;
        }
        QPushButton[danger="true"]:hover {
            background-color: #b91c1c;
        }
        QHeaderView::section {
            background-color: #232834;
            color: #cbd5e1;
            padding: 6px;
            border: 1px solid #323846;
            font-weight: bold;
        }
        QStatusBar {
            background-color: #14171d;
            border-top: 1px solid #2e3442;
            color: #94a3b8;
        }
        """
    )


class SortableTableItem(QTableWidgetItem):
    """QTableWidgetItem that supports numeric/custom sort keys via SORT_KEY_ROLE."""

    def __lt__(self, other: QTableWidgetItem) -> bool:
        k1 = self.data(SORT_KEY_ROLE)
        k2 = other.data(SORT_KEY_ROLE)
        if k1 is not None and k2 is not None:
            try:
                return k1 < k2
            except TypeError:
                return str(k1).lower() < str(k2).lower()
        return self.text().lower() < other.text().lower()


def make_table_item(
    text: str,
    user_data: Any = None,
    align_right: bool = False,
    tooltip: str = "",
    sort_key: Any = None,
) -> QTableWidgetItem:
    item = SortableTableItem(text)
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


class DbConfigDialog(QDialog):
    """Dialog to edit SQL Server, file paths, and Live GM Bridge configuration."""

    def __init__(self, config: DbConfig, parent=None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Server & Database Connection Settings")
        self.resize(560, 560)
        self.config = config

        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.ed_server = QLineEdit(config.sql_server)
        self.ed_user = QLineEdit(config.sql_user)
        self.ed_pass = QLineEdit(config.sql_password)
        self.ed_pass.setEchoMode(QLineEdit.Password)
        self.ed_acc = QLineEdit(config.db_account)
        self.ed_shard = QLineEdit(config.db_shard)
        self.ed_log = QLineEdit(config.db_log)
        self.ed_cert = QLineEdit(config.db_cert)
        self.ed_srv_dir = QLineEdit(config.server_dir)
        self.ed_txt_dir = QLineEdit(config.textdata_dir)

        form.addRow("SQL Server Instance:", self.ed_server)
        form.addRow("SQL Username:", self.ed_user)
        form.addRow("SQL Password:", self.ed_pass)
        form.addRow("Accounts Database:", self.ed_acc)
        form.addRow("Game World (Shard) Database:", self.ed_shard)
        form.addRow("Logs Database:", self.ed_log)
        form.addRow("Certification Database:", self.ed_cert)
        form.addRow("Server Files Folder:", self.ed_srv_dir)
        form.addRow("Game Text Data Folder:", self.ed_txt_dir)
        layout.addLayout(form)

        gm_box = QGroupBox("Live GM Agent Bridge (Instant In-Game Teleport)")
        gf = QFormLayout(gm_box)
        self.chk_gm_enabled = QCheckBox("Enable instant in-game teleport via Gateway/Agent GM Bridge")
        self.chk_gm_enabled.setChecked(bool(config.gm_bridge_enabled))
        self.ed_gm_host = QLineEdit(config.gm_bridge_host)
        self.sp_gm_port = QSpinBox()
        self.sp_gm_port.setRange(1, 65535)
        self.sp_gm_port.setValue(int(config.gm_bridge_port))
        self.sp_gm_locale = QSpinBox()
        self.sp_gm_locale.setRange(1, 255)
        self.sp_gm_locale.setValue(int(config.gm_bridge_locale))
        self.sp_gm_ver = QSpinBox()
        self.sp_gm_ver.setRange(1, 99999)
        self.sp_gm_ver.setValue(int(config.gm_bridge_version))
        self.ed_gm_user = QLineEdit(config.gm_bridge_user)
        self.ed_gm_pass = QLineEdit(config.gm_bridge_password)
        self.ed_gm_pass.setEchoMode(QLineEdit.Password)
        self.ed_gm_char = QLineEdit(config.gm_bridge_char)

        gf.addRow(self.chk_gm_enabled)
        gf.addRow("Gateway Host / IP:", self.ed_gm_host)
        gf.addRow("Gateway Port:", self.sp_gm_port)
        gf.addRow("Locale / Version:", self._pair_row(self.sp_gm_locale, self.sp_gm_ver))
        gf.addRow("Dedicated GM Login:", self.ed_gm_user)
        gf.addRow("Dedicated GM Password:", self.ed_gm_pass)
        gf.addRow("Dedicated GM Character:", self.ed_gm_char)
        layout.addWidget(gm_box)

        btn_row = QHBoxLayout()
        btn_test = QPushButton("Test SQL Connection")
        btn_test.clicked.connect(self._test)
        btn_test_gm = QPushButton("Setup && Test GM Bridge")
        btn_test_gm.clicked.connect(self._test_gm_bridge)
        btn_row.addWidget(btn_test)
        btn_row.addWidget(btn_test_gm)
        btn_row.addStretch()

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        btn_row.addWidget(buttons)
        layout.addLayout(btn_row)

    @staticmethod
    def _pair_row(w1: QWidget, w2: QWidget) -> QWidget:
        box = QWidget()
        h = QHBoxLayout(box)
        h.setContentsMargins(0, 0, 0, 0)
        h.addWidget(w1)
        h.addWidget(w2)
        return box

    def _build_config(self) -> DbConfig:
        return DbConfig(
            sql_server=self.ed_server.text().strip(),
            sql_user=self.ed_user.text().strip(),
            sql_password=self.ed_pass.text(),
            db_account=self.ed_acc.text().strip(),
            db_shard=self.ed_shard.text().strip(),
            db_log=self.ed_log.text().strip(),
            db_cert=self.ed_cert.text().strip(),
            server_dir=self.ed_srv_dir.text().strip(),
            textdata_dir=self.ed_txt_dir.text().strip(),
            gm_bridge_enabled=self.chk_gm_enabled.isChecked(),
            gm_bridge_host=self.ed_gm_host.text().strip() or "127.0.0.1",
            gm_bridge_port=int(self.sp_gm_port.value()),
            gm_bridge_locale=int(self.sp_gm_locale.value()),
            gm_bridge_version=int(self.sp_gm_ver.value()),
            gm_bridge_user=self.ed_gm_user.text().strip() or "gmbridge",
            gm_bridge_password=self.ed_gm_pass.text() or "gmbridge123",
            gm_bridge_char=self.ed_gm_char.text().strip() or "AdminBridge",
        )

    def _test(self) -> None:
        try:
            ver = VsroDatabase(self._build_config()).test_connection()
            QMessageBox.information(self, "Connection OK", f"Connected:\n{ver}")
        except Exception as exc:
            QMessageBox.critical(self, "Connection Failed", str(exc))

    def _test_gm_bridge(self) -> None:
        try:
            cfg = self._build_config()
            tools = VsroAdminTools(VsroDatabase(cfg))
            prep = tools.ensure_gm_bridge_ready(
                cfg.gm_bridge_user, cfg.gm_bridge_password, cfg.gm_bridge_char
            )
            msg = LiveGmBridge().test_connection(make_bridge_config(cfg, keep_connected=False))
            extra = []
            if prep["created_account"]:
                extra.append(f"Created GM account '{cfg.gm_bridge_user}'")
            if prep["created_char"]:
                extra.append(f"Created GM character '{cfg.gm_bridge_char}'")
            detail = ("\n" + "\n".join(extra)) if extra else ""
            QMessageBox.information(self, "GM Bridge OK", msg + detail)
        except Exception as exc:
            QMessageBox.critical(self, "GM Bridge Failed", str(exc))

    def result_config(self) -> DbConfig:
        return self._build_config()


class NewAccountDialog(QDialog):
    """Dialog for creating a new game account."""

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Create New Game Account")
        self.resize(440, 320)

        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.ed_login = QLineEdit()
        self.ed_login.setMaxLength(25)
        self.ed_login.setPlaceholderText("In-game login username (max 25 chars)")
        self.ed_pass = QLineEdit()
        self.ed_pass.setPlaceholderText("Plain password (auto-encrypted for game)")
        self.chk_raw_md5 = QCheckBox("Advanced: Password is already MD5 encrypted")
        self.cmb_rank = QComboBox()
        for code, label in GAME_ROLES.items():
            self.cmb_rank.addItem(label, code)
        idx = self.cmb_rank.findData(3)
        if idx >= 0:
            self.cmb_rank.setCurrentIndex(idx)

        self.ed_name = QLineEdit()
        self.ed_email = QLineEdit()
        self.sp_silk = QSpinBox()
        self.sp_silk.setRange(0, 2_000_000_000)

        form.addRow("Login Username:", self.ed_login)
        form.addRow("Password:", self.ed_pass)
        form.addRow("", self.chk_raw_md5)
        form.addRow("Account Role:", self.cmb_rank)
        form.addRow("Player / Owner Name:", self.ed_name)
        form.addRow("Email:", self.ed_email)
        form.addRow("Starting Silk:", self.sp_silk)
        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)


class AddItemDialog(QDialog):
    """Searchable catalog dialog to give items to Inventory, Storage Chest, or Avatar Slots."""

    def __init__(
        self,
        db: VsroDatabase,
        catalog: list[dict],
        char_id: int,
        char_name: str,
        user_jid: int,
        account_id: str,
        default_storage: int = 0,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.db = db
        self.catalog = catalog
        self.char_id = char_id
        self.char_name = char_name
        self.user_jid = user_jid
        self.account_id = account_id
        self.filtered: list[dict] = []
        self.selected_item: dict | None = None

        self.setWindowTitle(f"Give Item to {char_name} (Account: {account_id})")
        self.resize(980, 640)

        layout = QVBoxLayout(self)

        # Search + filter bar
        filter_row = QHBoxLayout()
        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText(
            "Search item name or keyword (e.g. Glavie, Sun, Elixir, Berserk, Silk, Dress)..."
        )
        self.ed_search.textChanged.connect(self._apply_filter)

        self.cmb_cat = QComboBox()
        self.cmb_cat.addItem("All Game Items", "all")
        self.cmb_cat.addItem("Weapons, Armor, Shields & Accessories", "equip")
        self.cmb_cat.addItem("Avatars & Devil's Spirits", "avatar")
        self.cmb_cat.addItem("Potions, Scrolls & Buffs", "consume")
        self.cmb_cat.addItem("Elixirs, Stones & Alchemy", "alchemy")
        self.cmb_cat.addItem("Pets, Mounts & Transport", "pet")
        self.cmb_cat.currentIndexChanged.connect(self._apply_filter)

        self.chk_active = QCheckBox("Enabled In-Game Items Only")
        self.chk_active.setChecked(True)
        self.chk_active.toggled.connect(self._apply_filter)

        filter_row.addWidget(self.ed_search, 3)
        filter_row.addWidget(self.cmb_cat, 1)
        filter_row.addWidget(self.chk_active)
        layout.addLayout(filter_row)

        self.lbl_count = QLabel()
        layout.addWidget(self.lbl_count)

        # Catalog table
        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(
            ["Item Name", "Category", "Degree", "Rarity / Seal", "Req. Level", "Stack / Durability"]
        )
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.table.itemSelectionChanged.connect(self._on_pick)
        layout.addWidget(self.table, 1)

        # Friendly item delivery options
        opts = QGroupBox("Item Settings to Add")
        opt_grid = QHBoxLayout(opts)

        self.cmb_storage = QComboBox()
        for code, name in STORAGE_NAMES.items():
            self.cmb_storage.addItem(name, code)
        idx = self.cmb_storage.findData(default_storage)
        if idx >= 0:
            self.cmb_storage.setCurrentIndex(idx)

        self.sp_opt = QSpinBox()
        self.sp_opt.setRange(0, 255)
        self.sp_opt.setPrefix("+")

        self.lbl_qty_dur = QLabel("Quantity:")
        self.sp_data = QSpinBox()
        self.sp_data.setRange(0, 2_000_000_000)
        self.sp_data.setValue(1)

        self.cmb_white_preset = QComboBox()
        self.cmb_white_preset.addItem("0% (Base White Stats)", 0)
        self.cmb_white_preset.addItem("60% (Good White Stats)", 60)
        self.cmb_white_preset.addItem("80% (Strong White Stats)", 80)
        self.cmb_white_preset.addItem("100% (Max White Stats)", 100)
        self.cmb_white_preset.setCurrentIndex(3)

        self.ed_creater = QLineEdit()
        self.ed_creater.setPlaceholderText("Optional signature")

        opt_grid.addWidget(QLabel("Send To:"))
        opt_grid.addWidget(self.cmb_storage)
        opt_grid.addWidget(QLabel("Plus:"))
        opt_grid.addWidget(self.sp_opt)
        opt_grid.addWidget(self.lbl_qty_dur)
        opt_grid.addWidget(self.sp_data)
        opt_grid.addWidget(QLabel("White Stats:"))
        opt_grid.addWidget(self.cmb_white_preset)
        opt_grid.addWidget(QLabel("Crafted By:"))
        opt_grid.addWidget(self.ed_creater)
        layout.addWidget(opts)

        btn_row = QHBoxLayout()
        self.lbl_status = QLabel("Select an item from the list above and click Give Item.")
        btn_add = QPushButton("Give Item to Player")
        btn_add.setProperty("accent", True)
        btn_add.clicked.connect(self._add_selected)
        btn_close = QPushButton("Close")
        btn_close.clicked.connect(self.accept)
        btn_row.addWidget(self.lbl_status, 1)
        btn_row.addWidget(btn_add)
        btn_row.addWidget(btn_close)
        layout.addLayout(btn_row)

        self._apply_filter()

    def _matches_cat(self, r: dict, cat: str) -> bool:
        t2, t3 = r["TypeID2"], r["TypeID3"]
        if cat == "equip":
            return t2 == 1 and t3 not in (13, 14)
        if cat == "avatar":
            return t2 == 1 and t3 in (13, 14)
        if cat == "consume":
            return t2 == 3 and t3 != 11
        if cat == "alchemy":
            return t2 == 3 and t3 == 11
        if cat == "pet":
            return t2 == 2 and t3 == 1
        return True

    def _apply_filter(self) -> None:
        q = self.ed_search.text().strip().lower()
        cat = self.cmb_cat.currentData()
        active_only = self.chk_active.isChecked()

        matches = []
        for r in self.catalog:
            if active_only and r["Service"] != 1:
                continue
            if not self._matches_cat(r, cat):
                continue
            if q:
                cat_label = get_item_category(r).lower()
                rarity_label = get_item_rarity(r).lower()
                if (
                    q not in r["DisplayName"].lower()
                    and q not in r["CodeName128"].lower()
                    and q not in cat_label
                    and q not in rarity_label
                    and q != str(r["ID"])
                ):
                    continue
            matches.append(r)

        total = len(matches)
        shown = matches[:400]
        self.filtered = shown
        self.lbl_count.setText(
            f"Showing {len(shown)} of {total} matching items (type above to search)."
        )

        self.table.setSortingEnabled(False)
        self.table.setRowCount(len(shown))
        for row_idx, r in enumerate(shown):
            deg = get_item_degree(r)
            deg_str = f"{deg}D" if deg > 0 else "-"
            rarity = get_item_rarity(r) if r["TypeID2"] == 1 else "-"
            cat_str = get_item_category(r)
            if r["TypeID2"] == 1:
                dur = int(r["Dur_L"] or 0)
                stack_dur = f"Durability: {dur}" if dur > 0 else "Equipment"
                stack_sort = dur
            else:
                stack_sort = int(r["MaxStack"] or 1)
                stack_dur = f"Max Stack: {stack_sort}"
            tip = f"DB Code: {r['CodeName128']} | RefItemID: {r['ID']}"

            self.table.setItem(row_idx, 0, make_table_item(r["DisplayName"], r, tooltip=tip))
            self.table.setItem(row_idx, 1, make_table_item(cat_str, tooltip=tip))
            self.table.setItem(row_idx, 2, make_table_item(deg_str, align_right=True, tooltip=tip, sort_key=deg))
            rarity_item = make_table_item(rarity, tooltip=tip)
            if "Sun" in rarity or "Legend" in rarity:
                rarity_item.setForeground(QColor("#facc15"))
            elif "Moon" in rarity or "Set" in rarity:
                rarity_item.setForeground(QColor("#60a5fa"))
            elif "Star" in rarity or "Nova" in rarity:
                rarity_item.setForeground(QColor("#c084fc"))
            self.table.setItem(row_idx, 3, rarity_item)
            self.table.setItem(
                row_idx,
                4,
                make_table_item(
                    f"Lv. {r['ReqLevel1']}",
                    align_right=True,
                    tooltip=tip,
                    sort_key=int(r["ReqLevel1"] or 0),
                ),
            )
            self.table.setItem(
                row_idx, 5, make_table_item(stack_dur, align_right=True, tooltip=tip, sort_key=stack_sort)
            )
        self.table.setSortingEnabled(True)

    def _on_pick(self) -> None:
        sel = self.table.selectedItems()
        if not sel:
            self.selected_item = None
            return
        row_item = self.table.item(sel[0].row(), 0)
        r = row_item.data(Qt.UserRole) if row_item else None
        if not r:
            self.selected_item = None
            return
        self.selected_item = r
        is_eq = r["TypeID2"] == 1
        has_white = get_variance_kind(int(r["TypeID2"]), int(r["TypeID3"])) is not None
        self.sp_opt.setEnabled(is_eq)
        self.cmb_white_preset.setEnabled(has_white)
        if is_eq:
            self.lbl_qty_dur.setText("Durability:")
            self.sp_data.setValue(max(1, int(r["Dur_L"] or 1)))
        else:
            self.sp_opt.setValue(0)
            self.lbl_qty_dur.setText("Quantity:")
            self.sp_data.setValue(max(1, int(r["MaxStack"] or 1)))

    def _add_selected(self) -> None:
        if not self.selected_item:
            QMessageBox.warning(self, "No Item Selected", "Please select an item from the list.")
            return

        storage_type = int(self.cmb_storage.currentData())
        if storage_type == 1 and self.user_jid <= 0:
            QMessageBox.warning(self, "No Account", "This character has no linked account for Storage Chest.")
            return

        r = self.selected_item
        white_pct = int(self.cmb_white_preset.currentData()) if self.cmb_white_preset.isEnabled() else 0
        variance = (
            encode_variance([white_pct] * 8, int(r["TypeID2"]), int(r["TypeID3"]), 0)
            if white_pct > 0
            else 0
        )

        try:
            res = self.db.add_item(
                storage_type=storage_type,
                char_id=self.char_id,
                user_jid=self.user_jid,
                ref_item_id=int(r["ID"]),
                opt_level=self.sp_opt.value(),
                data_val=self.sp_data.value(),
                variance=variance,
                creater_name=self.ed_creater.text(),
            )
            friendly_slot = describe_slot(storage_type, res["slot"])
            self.lbl_status.setText(
                f"Sent '{r['DisplayName']}' to {friendly_slot}!"
            )
        except Exception as exc:
            QMessageBox.critical(self, "Give Item Failed", str(exc))


class AdminMainWindow(QMainWindow):
    """Main window for the vSRO Game Admin Tool."""

    def __init__(self) -> None:
        super().__init__()
        self.config = DbConfig.load(CONFIG_PATH)
        self.db = VsroDatabase(self.config)
        self.tools = VsroAdminTools(self.db)
        self.cache = AdminCacheStore(CACHE_PATH, self.config)
        self.gm_bridge = LiveGmBridge(log_fn=log)
        self._tp_worker: LiveTeleportWorker | None = None
        self._bg_workers: list[BridgeTaskWorker] = []
        self._online_chars: dict[int, str] = {}
        self.accounts: list[dict] = []
        self.characters: list[dict] = []
        self.item_catalog: list[dict] = []
        self.char_models: list[dict] = []
        self.magic_opt_by_id: dict[int, dict[str, Any]] = {}
        self.magic_opt_by_name: dict[str, list[dict[str, Any]]] = {}
        self.current_items: list[dict] = []
        self.selected_account: dict | None = None
        self.selected_char: dict | None = None
        self.selected_inv_item: dict | None = None
        self._refresh_worker: RefreshWorker | None = None
        self._populating_item_editor = False

        # Dynamic White Stat controls [(shift, label, spinbox)]
        self.white_stat_controls: list[tuple[int, QSpinBox]] = []
        # Blue Option rows [(combo, spin, info_label)]
        self.blue_rows: list[tuple[QComboBox, QSpinBox, QLabel]] = []
        # Original decoded opt IDs/names per slot so unchanged blues preserve exact DB OptID
        self._orig_blue_slot_ids: list[tuple[str, int]] = [("", 0)] * 12

        self.setWindowTitle("vSRO Server Suite — Administration Console | © Omar Hamada")
        self.resize(1380, 860)

        self._build_ui()
        QTimer.singleShot(50, self.initial_load)

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        # Top bar
        top_bar = QHBoxLayout()
        title = QLabel("vSRO Administration Console")
        title_font = QFont()
        title_font.setPointSize(13)
        title_font.setBold(True)
        title.setFont(title_font)

        self.lbl_conn = QLabel("Connecting to Game Database...")
        btn_refresh = QPushButton("Refresh All (F5)")
        btn_refresh.setShortcut("F5")
        btn_refresh.clicked.connect(lambda: self.refresh_all(force_ref_reload=False))
        btn_rebuild_cache = QPushButton("Reload Full Cache (Ctrl+F5)")
        btn_rebuild_cache.setShortcut("Ctrl+F5")
        btn_rebuild_cache.setToolTip("Re-download full item catalog & blue stat tables from SQL Server and update disk cache.")
        btn_rebuild_cache.clicked.connect(lambda: self.refresh_all(force_ref_reload=True))
        btn_sync_pk2 = QPushButton("Sync DB -> Media.pk2")
        btn_sync_pk2.setToolTip("Export SQL textdata tables (with SkillDataEncryptor) and patch Media.pk2.")
        btn_sync_pk2.clicked.connect(self.run_full_db_to_media_sync)
        btn_cfg = QPushButton("Server & DB Settings")
        btn_cfg.clicked.connect(self.open_settings)
        btn_about = QPushButton("About")
        btn_about.clicked.connect(self.open_about_dialog)

        top_bar.addWidget(title)
        top_bar.addSpacing(12)
        top_bar.addWidget(self.lbl_conn, 1)
        top_bar.addWidget(btn_refresh)
        top_bar.addWidget(btn_rebuild_cache)
        top_bar.addWidget(btn_sync_pk2)
        top_bar.addWidget(btn_cfg)
        top_bar.addWidget(btn_about)
        root.addLayout(top_bar)

        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        self.tabs.addTab(self._build_accounts_tab(), "Accounts (Login / Password / Silk)")
        self.tabs.addTab(self._build_chars_tab(), "Characters, Gold & Appearance")
        self.tabs.addTab(self._build_items_tab(), "Items & Equipment (White / Blue Stats)")
        self.tab_skills = SkillsMasteryJobTab(self.tools, self)
        self.tabs.addTab(self.tab_skills, "Skills, Masteries, Buffs & Job")
        self.tab_gm_console = LiveGmConsoleTab(self.tools, self)
        self.tabs.addTab(self.tab_gm_console, "Live GM Console & Chat")
        self.tab_mall = ItemMallEditorTab(self.tools, self)
        self.tabs.addTab(self.tab_mall, "Item / Scroll & F10 Mall")
        self.tab_guilds = GuildsFortressTab(self.tools, self)
        self.tabs.addTab(self.tab_guilds, "Guilds & Fortress War")
        self.tab_drops = MonsterDropsTab(self.tools, self)
        self.tabs.addTab(self.tab_drops, "Monster Drops & Rates")
        self.tab_npcs = NpcClonerChatTab(self.tools, self)
        self.tabs.addTab(self.tab_npcs, "NPC Cloner & Chat Editor")
        self.tab_sched = SchedulesConfigTab(self.tools, self)
        self.tabs.addTab(self.tab_sched, "Schedules & Server Config")
        self.tab_logs = GameLogsTab(self.tools, self)
        self.tabs.addTab(self.tab_logs, "Game Logs")
        self.tab_server = ServerControlTab(self.tools, self)
        self.tabs.addTab(self.tab_server, "Server, Backups & Logs")
        self.tabs.currentChanged.connect(self._on_tab_changed)

        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.lbl_copyright = QLabel(
            "Copyright \u00a9 Omar Hamada  |  WhatsApp & Telegram: +79956812813"
        )
        self.lbl_copyright.setStyleSheet("color: #94a3b8; font-weight: 600; padding-right: 8px;")
        self.status_bar.addPermanentWidget(self.lbl_copyright)
        self.status_bar.showMessage(
            "Ready. Tip: Characters edited offline pick up Gold, Silk, and Item changes on next login."
        )

    # ------------------------------------------------------------------
    # Tab 1: Accounts
    # ------------------------------------------------------------------
    def _build_accounts_tab(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)

        bar = QHBoxLayout()
        self.ed_acc_search = QLineEdit()
        self.ed_acc_search.setPlaceholderText("Search by Login Username or Account ID...")
        self.ed_acc_search.returnPressed.connect(self.load_accounts)
        btn_find = QPushButton("Search")
        btn_find.clicked.connect(self.load_accounts)
        btn_new = QPushButton("+ Create New Account")
        btn_new.setProperty("accent", True)
        btn_new.clicked.connect(self.create_account_dialog)
        bar.addWidget(self.ed_acc_search, 1)
        bar.addWidget(btn_find)
        bar.addWidget(btn_new)
        layout.addLayout(bar)

        split = QSplitter(Qt.Horizontal)
        layout.addWidget(split, 1)

        self.tbl_accounts = QTableWidget(0, 8)
        self.tbl_accounts.setHorizontalHeaderLabels(
            ["Account ID", "Login Username", "Account Role", "Silk", "Gift Silk", "Storage Gold", "Characters", "Status"]
        )
        self.tbl_accounts.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_accounts.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_accounts.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_accounts.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tbl_accounts.itemSelectionChanged.connect(self._on_account_selected)
        split.addWidget(self.tbl_accounts)

        editor_box = QGroupBox("Edit Selected Account")
        ef = QFormLayout(editor_box)

        self.lbl_acc_jid = QLabel("-")
        self.ed_acc_login = QLineEdit()
        self.ed_acc_login.setMaxLength(25)
        self.ed_acc_pass = QLineEdit()
        self.ed_acc_pass.setPlaceholderText("Enter new plain password (leave blank to keep current)")
        self.ed_acc_pass.textChanged.connect(self._update_md5_preview)

        self.chk_acc_raw_md5 = QCheckBox("Advanced: Show / Enter raw MD5 password hash")
        self.chk_acc_raw_md5.toggled.connect(self._toggle_md5_fields)
        self.lbl_md5_prev_title = QLabel("MD5 Preview:")
        self.lbl_acc_md5_preview = QLabel("-")
        self.lbl_md5_cur_title = QLabel("Stored MD5 Hash:")
        self.ed_acc_cur_md5 = QLineEdit()
        self.ed_acc_cur_md5.setReadOnly(True)

        self.cmb_acc_sec = QComboBox()
        for code, label in GAME_ROLES.items():
            self.cmb_acc_sec.addItem(label, code)
        self.sp_acc_gmrank = QSpinBox()
        self.sp_acc_gmrank.setRange(0, 255)
        self.sp_acc_gmrank.setToolTip("Extra GM permission tier (0 = Normal Player, 1+ = GM commands tier).")
        self.ed_acc_name = QLineEdit()
        self.ed_acc_email = QLineEdit()
        self.sp_silk_own = QSpinBox()
        self.sp_silk_own.setRange(0, 2_000_000_000)
        self.sp_silk_gift = QSpinBox()
        self.sp_silk_gift.setRange(0, 2_000_000_000)
        self.sp_silk_point = QSpinBox()
        self.sp_silk_point.setRange(0, 2_000_000_000)

        ef.addRow("Account ID:", self.lbl_acc_jid)
        ef.addRow("Login Username:", self.ed_acc_login)
        ef.addRow("New Password:", self.ed_acc_pass)
        ef.addRow("", self.chk_acc_raw_md5)
        ef.addRow(self.lbl_md5_prev_title, self.lbl_acc_md5_preview)
        ef.addRow(self.lbl_md5_cur_title, self.ed_acc_cur_md5)
        ef.addRow("Account Role:", self.cmb_acc_sec)
        ef.addRow("GM Command Tier:", self.sp_acc_gmrank)
        ef.addRow("Player / Owner Name:", self.ed_acc_name)
        ef.addRow("Email:", self.ed_acc_email)
        ef.addRow("Account Silk:", self.sp_silk_own)
        ef.addRow("Gift Silk:", self.sp_silk_gift)
        ef.addRow("Bonus Silk Points:", self.sp_silk_point)

        self._toggle_md5_fields(False)

        btn_row = QHBoxLayout()
        self.btn_acc_block = QPushButton("Ban Account")
        self.btn_acc_block.setProperty("danger", True)
        self.btn_acc_block.clicked.connect(self.toggle_account_block)
        btn_save_acc = QPushButton("Save Account Changes")
        btn_save_acc.setProperty("accent", True)
        btn_save_acc.clicked.connect(self.save_account)
        btn_row.addWidget(self.btn_acc_block)
        btn_row.addWidget(btn_save_acc)
        ef.addRow(btn_row)

        split.addWidget(editor_box)
        split.setSizes([780, 480])
        return w

    def _toggle_md5_fields(self, visible: bool) -> None:
        self.lbl_md5_prev_title.setVisible(visible)
        self.lbl_acc_md5_preview.setVisible(visible)
        self.lbl_md5_cur_title.setVisible(visible)
        self.ed_acc_cur_md5.setVisible(visible)
        self._update_md5_preview()

    # ------------------------------------------------------------------
    # Tab 2: Characters & Gold
    # ------------------------------------------------------------------
    def _build_chars_tab(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)

        bar = QHBoxLayout()
        self.ed_char_search = QLineEdit()
        self.ed_char_search.setPlaceholderText("Search by Character Name, Account Login, or Character ID...")
        self.ed_char_search.returnPressed.connect(self.load_characters)
        btn_find = QPushButton("Search")
        btn_find.clicked.connect(self.load_characters)
        bar.addWidget(self.ed_char_search, 1)
        bar.addWidget(btn_find)
        layout.addLayout(bar)

        split = QSplitter(Qt.Horizontal)
        layout.addWidget(split, 1)

        self.tbl_chars = QTableWidget(0, 8)
        self.tbl_chars.setHorizontalHeaderLabels(
            [
                "Char ID",
                "Character Name",
                "Account",
                "Level",
                "Carried Gold",
                "Storage Gold",
                "Skill Points (SP)",
                "Free Stat Pt",
            ]
        )
        self.tbl_chars.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_chars.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_chars.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_chars.itemSelectionChanged.connect(self._on_char_selected)
        split.addWidget(self.tbl_chars)

        editor_box = QGroupBox("Edit Selected Character, Gold & Stats")
        ef = QFormLayout(editor_box)

        self.lbl_char_info = QLabel("-")
        self.ed_char_name = QLineEdit()
        self.ed_char_name.setMaxLength(16)
        self.ed_char_name.setPlaceholderText("2-16 chars (letters, numbers, _)")
        self.ed_char_name.setToolTip("Player should be logged out / at character select before renaming.")
        self.ed_char_gold = QLineEdit()
        self.ed_storage_gold = QLineEdit()

        char_gold_btns = QHBoxLayout()
        for label, delta in (("+10M", 10_000_000), ("+100M", 100_000_000), ("+1B", 1_000_000_000), ("Zero", 0)):
            b = QPushButton(label)
            b.clicked.connect(lambda _=False, d=delta: self._adjust_gold(self.ed_char_gold, d))
            char_gold_btns.addWidget(b)

        stor_gold_btns = QHBoxLayout()
        for label, delta in (("+10M", 10_000_000), ("+100M", 100_000_000), ("+1B", 1_000_000_000), ("Zero", 0)):
            b = QPushButton(label)
            b.clicked.connect(lambda _=False, d=delta: self._adjust_gold(self.ed_storage_gold, d))
            stor_gold_btns.addWidget(b)

        self.sp_char_lvl = QSpinBox()
        self.sp_char_lvl.setRange(1, 255)
        self.sp_char_sp = QSpinBox()
        self.sp_char_sp.setRange(0, 2_000_000_000)
        self.sp_char_stat = QSpinBox()
        self.sp_char_stat.setRange(0, 32767)
        self.sp_char_str = QSpinBox()
        self.sp_char_str.setRange(1, 32767)
        self.sp_char_int = QSpinBox()
        self.sp_char_int.setRange(1, 32767)

        self.cmb_char_hwan = QComboBox()
        for code, title in HWAN_TITLES.items():
            self.cmb_char_hwan.addItem(title, code)

        ef.addRow("Character:", self.lbl_char_info)
        ef.addRow("Character Name:", self.ed_char_name)
        ef.addRow("Carried Gold (Inventory):", self.ed_char_gold)
        ef.addRow("Quick Add (Carried):", char_gold_btns)
        ef.addRow("Storage Gold (Warehouse):", self.ed_storage_gold)
        ef.addRow("Quick Add (Storage):", stor_gold_btns)
        ef.addRow("Character Level:", self.sp_char_lvl)
        ef.addRow("Skill Points (SP):", self.sp_char_sp)
        ef.addRow("Free Stat Points:", self.sp_char_stat)
        ef.addRow("Strength (STR):", self.sp_char_str)
        ef.addRow("Intelligence (INT):", self.sp_char_int)

        hwan_row = QHBoxLayout()
        hwan_row.addWidget(self.cmb_char_hwan, 2)
        self.sp_char_orbs = QSpinBox()
        self.sp_char_orbs.setRange(0, 5)
        self.sp_char_orbs.setPrefix("Orbs: ")
        self.sp_char_orbs.setToolTip("Berserk gauge orbs (0 to 5 full orbs)")
        hwan_row.addWidget(self.sp_char_orbs)
        ef.addRow("Berserk Title & Orbs:", hwan_row)

        btn_row = QHBoxLayout()
        btn_items = QPushButton("Items ->")
        btn_items.clicked.connect(self._jump_to_char_items)
        btn_skills = QPushButton("Skills / Buffs / Job ->")
        btn_skills.clicked.connect(self._jump_to_char_skills)
        btn_save = QPushButton("Save Character & Gold")
        btn_save.setProperty("accent", True)
        btn_save.clicked.connect(self.save_character)
        btn_row.addWidget(btn_items)
        btn_row.addWidget(btn_skills)
        btn_row.addWidget(btn_save)
        ef.addRow(btn_row)

        # Scrollable container on right so extra Character Tools never get cramped
        char_right_scroll = QScrollArea()
        char_right_scroll.setWidgetResizable(True)
        char_right_w = QWidget()
        char_right_lay = QVBoxLayout(char_right_w)
        char_right_lay.addWidget(editor_box)

        # 2) Gender & Appearance Box
        app_box = QGroupBox("Gender, Appearance & Auto-Convert Equipped Gear")
        af = QFormLayout(app_box)
        self.cmb_char_model = QComboBox()
        self.sp_char_scale = QSpinBox()
        self.sp_char_scale.setRange(0, 255)
        self.chk_convert_gender_gear = QCheckBox(
            "Auto-convert equipped Armor & Avatars (_M_ <-> _W_) on gender change"
        )
        self.chk_convert_gender_gear.setChecked(True)
        btn_apply_model = QPushButton("Apply Gender / Appearance")
        btn_apply_model.setProperty("accent", True)
        btn_apply_model.clicked.connect(self.apply_gender_appearance)
        af.addRow("Model & Gender:", self.cmb_char_model)
        af.addRow("Body Size / Scale (0-255):", self.sp_char_scale)
        af.addRow("", self.chk_convert_gender_gear)
        af.addRow(btn_apply_model)
        char_right_lay.addWidget(app_box)

        # 3) Bag / Chest Expansion + Teleport + Build Resets
        util_box = QGroupBox("Teleport, Storage Size & Build Tools")
        uf = QFormLayout(util_box)

        self.lbl_char_loc = QLabel("-")
        tp_row = QHBoxLayout()
        self.cmb_teleport = QComboBox()
        self._reload_waypoint_combo()
        self.btn_tp = QPushButton("Teleport Character")
        self.btn_tp.clicked.connect(self.teleport_selected_char)
        btn_copy_wp = QPushButton("Copy /WP")
        btn_copy_wp.setToolTip("Copy GM /WP command for the selected waypoint to clipboard.")
        btn_copy_wp.clicked.connect(self.copy_selected_wp)
        btn_save_wp = QPushButton("+ Save Pos")
        btn_save_wp.setToolTip("Save selected character's current coordinates as a reusable waypoint.")
        btn_save_wp.clicked.connect(self._save_custom_waypoint)
        btn_del_wp = QPushButton("Del WP")
        btn_del_wp.setToolTip("Delete selected custom waypoint.")
        btn_del_wp.clicked.connect(self._delete_custom_waypoint)
        tp_row.addWidget(self.cmb_teleport, 1)
        tp_row.addWidget(self.btn_tp)
        tp_row.addWidget(btn_copy_wp)
        tp_row.addWidget(btn_save_wp)
        tp_row.addWidget(btn_del_wp)

        self.chk_live_teleport = QCheckBox(
            "Instant In-Game Teleport (GM Bridge: warps online players immediately via /WP + /RECALLUSER)"
        )
        self.chk_live_teleport.setChecked(bool(self.config.gm_bridge_enabled))

        size_row = QHBoxLayout()
        self.cmb_inv_size = QComboBox()
        for sz, lbl in ((45, "45 (1 Page)"), (77, "77 (2 Pages)"), (109, "109 (Full 3 Pages)")):
            self.cmb_inv_size.addItem(lbl, sz)
        self.cmb_chest_size = QComboBox()
        for sz, lbl in ((150, "150 (5 Pages)"), (180, "180 (6 Pages)"), (210, "210 (7 Pages)"), (240, "240 (Full 8 Pages)")):
            self.cmb_chest_size.addItem(lbl, sz)
        btn_size = QPushButton("Apply Sizes")
        btn_size.clicked.connect(self.apply_bag_chest_size)
        size_row.addWidget(QLabel("Bag:"))
        size_row.addWidget(self.cmb_inv_size)
        size_row.addWidget(QLabel("Chest:"))
        size_row.addWidget(self.cmb_chest_size)
        size_row.addWidget(btn_size)

        reset_row = QHBoxLayout()
        btn_reset_stat = QPushButton("Reset Stats (Pure STR/INT)")
        btn_reset_stat.clicked.connect(self.reset_selected_stats)
        btn_clear_pk = QPushButton("Clear PK/Job Penalties")
        btn_clear_pk.clicked.connect(self.clear_selected_pk_job)
        btn_kick_char = QPushButton("Kick Online (/BAN)")
        btn_kick_char.setProperty("danger", True)
        btn_kick_char.clicked.connect(self._kick_selected_char)
        reset_row.addWidget(btn_reset_stat)
        reset_row.addWidget(btn_clear_pk)
        reset_row.addWidget(btn_kick_char)

        btn_test_preset = QPushButton("Apply Test Preset (Lv.110 + 10M SP + Gold + Max Skills + Buff Scrolls)")
        btn_test_preset.setProperty("accent", True)
        btn_test_preset.clicked.connect(self._apply_test_preset)

        uf.addRow("Current Location:", self.lbl_char_loc)
        uf.addRow("Waypoint / Town:", tp_row)
        uf.addRow("", self.chk_live_teleport)
        uf.addRow("Storage Capacity:", size_row)
        uf.addRow("Quick Fixes:", reset_row)
        uf.addRow("Dev Shortcut:", btn_test_preset)
        char_right_lay.addWidget(util_box)
        char_right_lay.addStretch()

        char_right_scroll.setWidget(char_right_w)
        split.addWidget(char_right_scroll)
        split.setSizes([720, 560])
        return w

    # ------------------------------------------------------------------
    # Tab 3: Items (User-Friendly Game Stats + Blue Options)
    # ------------------------------------------------------------------
    def _build_items_tab(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)

        bar = QHBoxLayout()
        self.cmb_item_char = QComboBox()
        self.cmb_item_char.currentIndexChanged.connect(self.load_storage_items)

        self.cmb_item_storage = QComboBox()
        for code, label in STORAGE_NAMES.items():
            self.cmb_item_storage.addItem(label, code)
        self.cmb_item_storage.currentIndexChanged.connect(self.load_storage_items)

        self.chk_show_raw_db = QCheckBox("Show Technical DB Codes")
        self.chk_show_raw_db.toggled.connect(self._toggle_raw_db_panel)

        btn_reload = QPushButton("Refresh Items")
        btn_reload.clicked.connect(self.load_storage_items)
        btn_add = QPushButton("+ Give New Item")
        btn_add.setProperty("accent", True)
        btn_add.clicked.connect(self.open_add_item_dialog)
        btn_give_set = QPushButton("+ Give Full Set")
        btn_give_set.setProperty("accent", True)
        btn_give_set.clicked.connect(self.open_give_set_dialog)

        bar.addWidget(QLabel("Character:"))
        bar.addWidget(self.cmb_item_char, 2)
        bar.addWidget(QLabel("Location:"))
        bar.addWidget(self.cmb_item_storage, 2)
        bar.addWidget(self.chk_show_raw_db)
        bar.addWidget(btn_reload)
        bar.addWidget(btn_add)
        bar.addWidget(btn_give_set)
        layout.addLayout(bar)

        split = QSplitter(Qt.Horizontal)
        layout.addWidget(split, 1)

        self.tbl_items = QTableWidget(0, 7)
        self.tbl_items.setHorizontalHeaderLabels(
            [
                "Location / Slot",
                "Item Name",
                "Category & Degree",
                "Plus",
                "Qty / Durability",
                "White Stats (%)",
                "Blue Options (Magic Stats)",
            ]
        )
        self.tbl_items.setSelectionBehavior(QTableWidget.SelectRows)
        self.tbl_items.setSelectionMode(QTableWidget.SingleSelection)
        self.tbl_items.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_items.horizontalHeader().setSectionResizeMode(6, QHeaderView.Stretch)
        self.tbl_items.itemSelectionChanged.connect(self._on_inv_item_selected)
        split.addWidget(self.tbl_items)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)

        # 1) Basic Item Overview
        info_box = QGroupBox("Item Overview & Basic Settings")
        ef = QFormLayout(info_box)

        self.lbl_item_slot = QLabel("-")
        self.lbl_item_name = QLabel("-")
        name_font = QFont()
        name_font.setBold(True)
        name_font.setPointSize(10)
        self.lbl_item_name.setFont(name_font)
        self.lbl_item_meta = QLabel("-")

        self.sp_item_opt = QSpinBox()
        self.sp_item_opt.setRange(0, 255)
        self.sp_item_opt.setPrefix("+")

        self.lbl_item_data_title = QLabel("Quantity / Durability:")
        data_row = QHBoxLayout()
        self.sp_item_data = QSpinBox()
        self.sp_item_data.setRange(0, 2_000_000_000)
        self.lbl_item_data_hint = QLabel("")
        data_row.addWidget(self.sp_item_data, 1)
        data_row.addWidget(self.lbl_item_data_hint)

        self.ed_item_creater = QLineEdit()
        self.ed_item_creater.setPlaceholderText("Player name stamped on item (optional)")

        ef.addRow("Slot Location:", self.lbl_item_slot)
        ef.addRow("Item Name:", self.lbl_item_name)
        ef.addRow("Type / Degree / Rarity:", self.lbl_item_meta)
        ef.addRow("Enhancement Plus (+):", self.sp_item_opt)
        ef.addRow(self.lbl_item_data_title, data_row)
        ef.addRow("Crafted By (Signature):", self.ed_item_creater)
        right_layout.addWidget(info_box)

        # 2) White Stats (%) GroupBox
        self.white_box = QGroupBox("White Stats (Equipment Quality %)")
        white_outer = QVBoxLayout(self.white_box)
        white_btn_row = QHBoxLayout()
        self.lbl_white_status = QLabel("Select an equipment piece to view/edit White Stats.")
        btn_w_max = QPushButton("Max All (100%)")
        btn_w_max.clicked.connect(lambda: self._set_all_white_stats(100))
        btn_w_zero = QPushButton("Reset (0%)")
        btn_w_zero.clicked.connect(lambda: self._set_all_white_stats(0))
        white_btn_row.addWidget(self.lbl_white_status, 1)
        white_btn_row.addWidget(btn_w_max)
        white_btn_row.addWidget(btn_w_zero)
        white_outer.addLayout(white_btn_row)

        self.white_form_widget = QWidget()
        self.white_form = QFormLayout(self.white_form_widget)
        self.white_form.setContentsMargins(0, 4, 0, 0)
        white_outer.addWidget(self.white_form_widget)
        right_layout.addWidget(self.white_box)

        # 3) Blue Options (Magic Parameters) GroupBox
        self.blue_box = QGroupBox("Blue Options (Magic Stones & Special Effects)")
        blue_outer = QVBoxLayout(self.blue_box)
        blue_btn_row = QHBoxLayout()
        self.lbl_blue_status = QLabel("Choose in-game blue options and bonus values:")
        btn_b_max = QPushButton("Set Max Values for Degree")
        btn_b_max.clicked.connect(self._maximize_selected_blues)
        btn_b_clear = QPushButton("Clear All Blues")
        btn_b_clear.clicked.connect(self._clear_all_blues)
        blue_btn_row.addWidget(self.lbl_blue_status, 1)
        blue_btn_row.addWidget(btn_b_max)
        blue_btn_row.addWidget(btn_b_clear)
        blue_outer.addLayout(blue_btn_row)

        self.blue_form = QFormLayout()
        self.blue_rows = []
        for idx in range(12):
            row_w = QWidget()
            hl = QHBoxLayout(row_w)
            hl.setContentsMargins(0, 0, 0, 0)
            cmb = QComboBox()
            cmb.addItem("(Empty Slot)", "")
            sp = QSpinBox()
            sp.setRange(0, 100_000)
            sp.setMinimumWidth(82)
            lbl_info = QLabel("")
            lbl_info.setStyleSheet("color: #9ca3af;")

            cmb.currentIndexChanged.connect(lambda _i, r_idx=idx: self._on_blue_option_changed(r_idx))
            sp.valueChanged.connect(lambda _v, r_idx=idx: self._on_blue_value_changed(r_idx))

            hl.addWidget(cmb, 2)
            hl.addWidget(sp)
            hl.addWidget(lbl_info, 1)
            self.blue_rows.append((cmb, sp, lbl_info))
            self.blue_form.addRow(f"Blue {idx + 1}:", row_w)

        blue_outer.addLayout(self.blue_form)
        right_layout.addWidget(self.blue_box)

        # 4) Optional Technical DB Details Box (hidden unless user checks Show Technical DB Codes)
        self.raw_db_box = QGroupBox("Technical DB Details (Advanced)")
        rf = QFormLayout(self.raw_db_box)
        self.lbl_item_id64 = QLabel("-")
        self.lbl_item_codename = QLabel("-")
        self.sp_item_refid = QSpinBox()
        self.sp_item_refid.setRange(1, 2_000_000_000)
        self.lbl_item_raw_variance = QLabel("0")
        self.lbl_item_raw_mags = QLabel("-")
        self.lbl_item_raw_mags.setWordWrap(True)

        rf.addRow("DB Instance ID (ID64):", self.lbl_item_id64)
        rf.addRow("CodeName128:", self.lbl_item_codename)
        rf.addRow("RefItemID:", self.sp_item_refid)
        rf.addRow("Encoded Variance:", self.lbl_item_raw_variance)
        rf.addRow("Encoded MagParam1..12:", self.lbl_item_raw_mags)
        self.raw_db_box.setVisible(False)
        right_layout.addWidget(self.raw_db_box)

        # Action Buttons
        btn_row = QHBoxLayout()
        btn_del = QPushButton("Delete Item")
        btn_del.setProperty("danger", True)
        btn_del.clicked.connect(self.delete_selected_item)
        btn_save = QPushButton("Save Item Changes to Game DB")
        btn_save.setProperty("accent", True)
        btn_save.clicked.connect(self.save_selected_item)
        btn_row.addWidget(btn_del)
        btn_row.addWidget(btn_save)
        right_layout.addLayout(btn_row)
        right_layout.addStretch()

        scroll.setWidget(right_panel)
        split.addWidget(scroll)
        split.setSizes([730, 560])
        return w

    def _toggle_raw_db_panel(self, visible: bool) -> None:
        self.raw_db_box.setVisible(visible)

    def bridge_config(self, keep_connected: bool = True) -> BridgeConfig:
        return make_bridge_config(self.config, keep_connected=keep_connected)

    def _reload_waypoint_combo(self) -> None:
        cur_text = self.cmb_teleport.currentText() if hasattr(self, "cmb_teleport") else ""
        self.cmb_teleport.clear()
        for tname, tdata in self.tools.load_waypoints().items():
            self.cmb_teleport.addItem(tname, tdata)
        if cur_text:
            idx = self.cmb_teleport.findText(cur_text)
            if idx >= 0:
                self.cmb_teleport.setCurrentIndex(idx)

    def guard_char_offline(self, char_id: int, char_name: str, action_label: str) -> bool:
        """Warn before SQL-only edits if the character appears online in SR_GameServer."""
        try:
            online = self.tools.is_char_online(int(char_id))
        except Exception:
            return True
        if not online:
            return True

        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle("Character Appears Online")
        box.setText(
            f"'{char_name}' appears to be logged into SR_GameServer right now.\n\n"
            f"SQL-only changes ({action_label}) can be overwritten by SR_GameServer when the player logs out."
        )
        btn_kick = box.addButton("Kick /BAN First, Then Apply", QMessageBox.AcceptRole)
        btn_force = box.addButton("Apply Anyway", QMessageBox.DestructiveRole)
        btn_cancel = box.addButton("Cancel", QMessageBox.RejectRole)
        box.exec()
        clicked = box.clickedButton()
        if clicked is btn_cancel:
            return False
        if clicked is btn_kick:
            try:
                cfg = self.config
                self.tools.ensure_gm_bridge_ready(cfg.gm_bridge_user, cfg.gm_bridge_password, cfg.gm_bridge_char)
                self.gm_bridge.kick_or_ban_user(self.bridge_config(True), char_name)
                time.sleep(0.8)
                self.status_bar.showMessage(f"Sent /BAN to kick '{char_name}' before {action_label}.")
            except Exception as exc:
                QMessageBox.critical(self, "Kick Failed", f"Could not kick '{char_name}': {exc}")
                return False
        return True

    def run_full_db_to_media_sync(self) -> None:
        """Export SQL tables (including SkillDataEncryptor) and patch Media.pk2 in background."""
        reply = QMessageBox.question(
            self,
            "Sync DB -> Media.pk2",
            "Export enabled SQL tables from SR_Db2Media Settings.json and inject into Media.pk2?\n\n"
            "Make sure sro_client.exe is closed first.\n"
            "Click Yes to create a timestamped Media.pk2 backup before patching (No = skip backup, Cancel = abort).",
            QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
        )
        if reply == QMessageBox.Cancel:
            return
        create_bak = reply == QMessageBox.Yes
        self.status_bar.showMessage("Exporting SQL tables and patching Media.pk2 (please wait)...")
        w = BridgeTaskWorker(
            lambda: self.tools.sync_full_db_to_media_pk2(patch_pk2=True, create_backup=create_bak),
            self,
        )
        self._bg_workers.append(w)

        def on_ok(res: list[str]):
            self.status_bar.showMessage(f"Media.pk2 sync complete ({len(res)} step(s)).")
            QMessageBox.information(self, "Sync DB -> Media.pk2 Complete", "\n".join(res[:25]))

        def on_err(msg: str):
            self.status_bar.showMessage(f"Media.pk2 sync failed: {msg}")
            QMessageBox.critical(self, "Sync DB -> Media.pk2 Failed", msg)

        w.succeeded.connect(on_ok)
        w.failed.connect(on_err)
        w.finished.connect(lambda: self._bg_workers.remove(w) if w in self._bg_workers else None)
        w.start()

    def run_siege_action(self, action_name: str) -> None:
        """Execute a live Fortress War /SIEGE command via GM Bridge."""
        def task():
            cfg = self.config
            self.tools.ensure_gm_bridge_ready(cfg.gm_bridge_user, cfg.gm_bridge_password, cfg.gm_bridge_char)
            return self.gm_bridge.siege_action(self.bridge_config(True), action_name)

        w = BridgeTaskWorker(task, self)
        self._bg_workers.append(w)
        w.succeeded.connect(lambda msg: self.status_bar.showMessage(msg))
        w.failed.connect(lambda err: QMessageBox.critical(self, f"/SIEGE {action_name} Failed", err))
        w.finished.connect(lambda: self._bg_workers.remove(w) if w in self._bg_workers else None)
        w.start()

    # ------------------------------------------------------------------
    # Data Loading, Cache & Actions
    # ------------------------------------------------------------------
    def _save_cache_safe(self) -> None:
        try:
            self.cache.save()
        except Exception as exc:
            log(f"WARN: Failed saving cache: {exc}")

    def _load_from_cache_on_startup(self) -> bool:
        if not self.cache.load():
            return False
        d = self.cache.data
        cat = d.get("catalog") or []
        mopts = d.get("magic_opts") or []
        cmodels = d.get("char_models") or []
        accs = d.get("accounts_all") or []
        chars = d.get("characters_all") or []

        if cat:
            self.item_catalog = cat
        if mopts:
            self._index_magic_options(mopts)
            self._populate_blue_dropdowns()
        if cmodels:
            self._populate_char_models(cmodels)
        if accs:
            self._populate_accounts(accs)
        if chars:
            self._populate_characters(chars)
            c = self._current_item_char()
            if c:
                st_type = int(self.cmb_item_storage.currentData())
                cached_items = self.cache.get_storage_items(st_type, int(c["CharID"]), int(c["UserJID"]))
                if cached_items is not None:
                    self._render_storage_items(cached_items, st_type)

        updated = d.get("updated_at") or "saved cache"
        self.lbl_conn.setText(f"Cached Data Ready ({updated}) — syncing live DB...")
        self.lbl_conn.setStyleSheet("color: #60a5fa; font-weight: bold;")
        log(
            f"Loaded local cache ({updated}): {len(accs)} accounts, {len(chars)} chars, "
            f"{len(cat)} catalog items, {len(self.magic_opt_by_name)} blue types."
        )
        return bool(cat or mopts or accs or chars)

    def initial_load(self) -> None:
        self.refresh_server_processes()
        self._load_from_cache_on_startup()
        self.refresh_all(force_ref_reload=False)

    def refresh_all(self, force_ref_reload: bool = False) -> None:
        if self._refresh_worker is not None and self._refresh_worker.isRunning():
            return
        if not self.accounts and not self.item_catalog:
            self.lbl_conn.setText(f"Connecting to Game Database ({self.config.sql_server})...")
            self.lbl_conn.setStyleSheet("color: #facc15; font-weight: bold;")
        self.status_bar.showMessage("Syncing live database records...")

        need_catalog = force_ref_reload or (not bool(self.item_catalog))
        need_mopts = force_ref_reload or (not bool(self.magic_opt_by_id))
        need_models = force_ref_reload or (not bool(self.char_models))

        worker = RefreshWorker(
            config=self.config,
            acc_search=self.ed_acc_search.text(),
            char_search=self.ed_char_search.text(),
            load_catalog=need_catalog,
            load_magic_opts=need_mopts,
            load_char_models=need_models,
            parent=self,
        )
        worker.finished_data.connect(self._on_refresh_done)
        worker.failed.connect(self._on_refresh_failed)
        worker.finished.connect(self._on_worker_finished)
        self._refresh_worker = worker
        worker.start()

    def _on_worker_finished(self) -> None:
        w = self._refresh_worker
        self._refresh_worker = None
        if w is not None:
            w.deleteLater()

    def _on_refresh_done(self, data: dict) -> None:
        ver = data["version"]
        self.lbl_conn.setText(f"Connected to Game Database ({self.config.sql_server})")
        self.lbl_conn.setToolTip(ver)
        self.lbl_conn.setStyleSheet("color: #4ade80; font-weight: bold;")

        if data["catalog"] is not None:
            self.item_catalog = data["catalog"]
            self.cache.data["catalog"] = data["catalog"]
        if data["magic_opts"] is not None:
            self._index_magic_options(data["magic_opts"])
            self._populate_blue_dropdowns()
            self.cache.data["magic_opts"] = data["magic_opts"]
        if data.get("char_models") is not None:
            self._populate_char_models(data["char_models"])
            self.cache.data["char_models"] = data["char_models"]

        self.cache.put_account_search(self.ed_acc_search.text(), data["accounts"])
        self.cache.put_character_search(self.ed_char_search.text(), data["characters"])
        self._populate_accounts(data["accounts"])
        self._populate_characters(data["characters"])
        self.load_storage_items()
        self._save_cache_safe()
        msg = (
            f"Ready: {len(self.accounts)} account(s), {len(self.characters)} character(s), "
            f"{len(self.item_catalog)} game items, {len(self.magic_opt_by_name)} blue option types (cached)."
        )
        self.status_bar.showMessage(msg)
        log(msg)

    def _index_magic_options(self, rows: list[dict[str, Any]]) -> None:
        self.magic_opt_by_id = {}
        self.magic_opt_by_name = {}
        for r in rows:
            opt_id = int(r["ID"])
            name = r["MOptName128"]
            self.magic_opt_by_id[opt_id] = r
            self.magic_opt_by_name.setdefault(name, []).append(r)

    def _populate_blue_dropdowns(self) -> None:
        # Order options cleanly by Game Category then Friendly Name
        group_order = {
            "Core Stats": 1,
            "Equipment Stats": 2,
            "Alchemy Protection": 3,
            "Status Resistance": 4,
            "Durability & Repair": 5,
            "Avatar Options": 6,
            "Devil's Spirit": 7,
            "Job Suit Options": 8,
            "Set Bonus Blues": 9,
            "Special": 10,
            "Other": 11,
        }
        options: list[tuple[int, str, str]] = []
        for mname in self.magic_opt_by_name:
            # Skip unrepairable raw flag duplicates unless already on an item
            friendly, _unit, grp = MAGIC_OPT_INFO.get(mname, (mname, "pts", "Other"))
            display = f"[{grp}] {friendly}"
            options.append((group_order.get(grp, 99), display, mname))
        options.sort(key=lambda x: (x[0], x[1]))

        for cmb, _sp, _lbl in self.blue_rows:
            cmb.blockSignals(True)
            cur = cmb.currentData()
            cmb.clear()
            cmb.addItem("(Empty Slot)", "")
            for _ord, display, mname in options:
                cmb.addItem(display, mname)
            if cur:
                idx = cmb.findData(cur)
                if idx >= 0:
                    cmb.setCurrentIndex(idx)
            cmb.blockSignals(False)

    def _resolve_magic_opt_row(self, opt_name: str, item_degree: int) -> dict[str, Any] | None:
        candidates = self.magic_opt_by_name.get(opt_name)
        if not candidates:
            return None
        active = [c for c in candidates if int(c.get("Service") or 0) == 1] or candidates
        if item_degree > 0:
            for c in active:
                if int(c.get("MLevel") or 0) == item_degree:
                    return c
            # Closest MLevel <= item_degree, else closest MLevel
            le = [c for c in active if int(c.get("MLevel") or 0) <= item_degree]
            if le:
                return max(le, key=lambda c: int(c.get("MLevel") or 0))
            return min(active, key=lambda c: abs(int(c.get("MLevel") or 0) - item_degree))
        return active[0]

    def _on_refresh_failed(self, err: str) -> None:
        if self.accounts or self.item_catalog:
            self.lbl_conn.setText(f"Offline / Cache Mode ({self.config.sql_server})")
            self.lbl_conn.setToolTip(err)
            self.lbl_conn.setStyleSheet("color: #f59e0b; font-weight: bold;")
            self.status_bar.showMessage(f"Live DB unreachable (showing cached data): {err}")
        else:
            self.lbl_conn.setText(f"Connection Error: {err}")
            self.lbl_conn.setStyleSheet("color: #f87171; font-weight: bold;")
            self.status_bar.showMessage(f"Database connection failed: {err}")

    def _populate_char_models(self, models: list[dict[str, Any]]) -> None:
        self.char_models = models
        self.cmb_char_model.blockSignals(True)
        cur = self.cmb_char_model.currentData()
        self.cmb_char_model.clear()
        for m in models:
            _race, _gender, label = format_char_model_name(str(m["CodeName128"]))
            self.cmb_char_model.addItem(f"{label} (ID {m['ID']})", int(m["ID"]))
        if cur is not None:
            idx = self.cmb_char_model.findData(cur)
            if idx >= 0:
                self.cmb_char_model.setCurrentIndex(idx)
        self.cmb_char_model.blockSignals(False)

    def _on_tab_changed(self, idx: int) -> None:
        w = self.tabs.widget(idx)
        if w is self.tab_mall and self.tab_mall.tbl_items.rowCount() == 0:
            self.tab_mall.refresh()
        elif w is self.tab_gm_console and self.tab_gm_console.tbl_mobs.rowCount() == 0:
            self.tab_gm_console.search_monsters()
        elif w is self.tab_guilds and self.tab_guilds.tbl_guilds.rowCount() == 0:
            self.tab_guilds.refresh()
        elif w is self.tab_drops and self.tab_drops.tbl_mobs.rowCount() == 0:
            self.tab_drops.refresh_monsters()
        elif w is self.tab_npcs and self.tab_npcs.tbl_npcs.rowCount() == 0:
            self.tab_npcs.refresh_npcs()
        elif w is self.tab_sched and self.tab_sched.tbl_sched.rowCount() == 0:
            self.tab_sched.refresh()
        elif w is self.tab_logs and self.tab_logs.tbl_item_logs.rowCount() == 0:
            self.tab_logs.refresh()
        elif w is self.tab_server:
            self.tab_server.refresh_all()

    def open_settings(self) -> None:
        dlg = DbConfigDialog(self.config, self)
        if dlg.exec() == QDialog.Accepted:
            self.gm_bridge.disconnect()
            self.config = dlg.result_config()
            self.config.save(CONFIG_PATH)
            self.chk_live_teleport.setChecked(bool(self.config.gm_bridge_enabled))
            self.db = VsroDatabase(self.config)
            self.tools = VsroAdminTools(self.db)
            self.tab_skills.tools = self.tools
            self.tab_gm_console.tools = self.tools
            self.tab_mall.tools = self.tools
            self.tab_guilds.tools = self.tools
            self.tab_drops.tools = self.tools
            self.tab_npcs.tools = self.tools
            self.tab_sched.tools = self.tools
            self.tab_logs.tools = self.tools
            self.tab_server.tools = self.tools
            self.cache.reset_for_config(self.config)
            self.item_catalog = []
            self.magic_opt_by_id = {}
            self.char_models = []
            self.refresh_all(force_ref_reload=True)

    # ------------------------------------------------------------------
    # Accounts Logic
    # ------------------------------------------------------------------
    def load_accounts(self) -> None:
        term = self.ed_acc_search.text()
        cached = self.cache.get_account_search(term)
        if cached is not None:
            self._populate_accounts(cached)
        try:
            accounts = self.db.list_accounts(term)
        except Exception as exc:
            if cached is None:
                QMessageBox.critical(self, "Error Loading Accounts", str(exc))
            else:
                self.status_bar.showMessage(f"Showing cached account search (DB unavailable: {exc})")
            return
        self.cache.put_account_search(term, accounts)
        self._save_cache_safe()
        self._populate_accounts(accounts)

    def _populate_accounts(self, accounts: list[dict]) -> None:
        self.accounts = accounts
        prev_jid = self.selected_account["JID"] if self.selected_account else None
        self.tbl_accounts.setSortingEnabled(False)
        self.tbl_accounts.setRowCount(len(self.accounts))
        for i, a in enumerate(self.accounts):
            sec_val = int(a["sec_primary"])
            rank = GAME_ROLES.get(sec_val, SECURITY_RANKS.get(sec_val, f"Role {sec_val}"))
            status = "Banned" if a["IsBlocked"] else "Active"
            self.tbl_accounts.setItem(
                i, 0, make_table_item(str(a["JID"]), a, align_right=True, sort_key=int(a["JID"]))
            )
            self.tbl_accounts.setItem(i, 1, make_table_item(a["StrUserID"]))
            self.tbl_accounts.setItem(i, 2, make_table_item(rank))
            self.tbl_accounts.setItem(
                i, 3, make_table_item(f"{a['silk_own']:,}", align_right=True, sort_key=int(a["silk_own"]))
            )
            self.tbl_accounts.setItem(
                i, 4, make_table_item(f"{a['silk_gift']:,}", align_right=True, sort_key=int(a["silk_gift"]))
            )
            self.tbl_accounts.setItem(
                i, 5, make_table_item(f"{a['StorageGold']:,}", align_right=True, sort_key=int(a["StorageGold"]))
            )
            self.tbl_accounts.setItem(
                i, 6, make_table_item(str(a["CharCount"]), align_right=True, sort_key=int(a["CharCount"]))
            )
            st_item = make_table_item(status)
            st_item.setForeground(QColor("#f87171" if a["IsBlocked"] else "#4ade80"))
            self.tbl_accounts.setItem(i, 7, st_item)

        self.tbl_accounts.setSortingEnabled(True)
        target_row = 0 if self.accounts else -1
        if prev_jid is not None:
            for row in range(self.tbl_accounts.rowCount()):
                item = self.tbl_accounts.item(row, 0)
                if item and (item.data(Qt.UserRole) or {}).get("JID") == prev_jid:
                    target_row = row
                    break
        if target_row >= 0:
            self.tbl_accounts.selectRow(target_row)

    def _on_account_selected(self) -> None:
        sel = self.tbl_accounts.selectedItems()
        if not sel:
            self.selected_account = None
            return
        row_item = self.tbl_accounts.item(sel[0].row(), 0)
        a = row_item.data(Qt.UserRole) if row_item else None
        if not a:
            self.selected_account = None
            return
        self.selected_account = a
        self.lbl_acc_jid.setText(f"{a['JID']} (DB JID)")
        self.ed_acc_login.setText(a["StrUserID"])
        self.ed_acc_pass.clear()
        self.ed_acc_cur_md5.setText(a["password"])
        self._update_md5_preview()

        sec_val = int(a["sec_primary"])
        idx = self.cmb_acc_sec.findData(sec_val)
        if idx < 0:
            self.cmb_acc_sec.addItem(f"Custom Role ({sec_val})", sec_val)
            idx = self.cmb_acc_sec.findData(sec_val)
        self.cmb_acc_sec.setCurrentIndex(idx)
        self.sp_acc_gmrank.setValue(int(a["GMrank"]))
        self.ed_acc_name.setText(a["Name"] or "")
        self.ed_acc_email.setText(a["Email"] or "")
        self.sp_silk_own.setValue(int(a["silk_own"]))
        self.sp_silk_gift.setValue(int(a["silk_gift"]))
        self.sp_silk_point.setValue(int(a["silk_point"]))
        self.btn_acc_block.setText("Unban Account" if a["IsBlocked"] else "Ban Account")

    def _update_md5_preview(self) -> None:
        txt = self.ed_acc_pass.text()
        if not txt:
            self.lbl_acc_md5_preview.setText("(unchanged)")
            return
        if self.chk_acc_raw_md5.isChecked():
            self.lbl_acc_md5_preview.setText(
                txt.strip().lower() if is_valid_md5(txt) else "If entering raw MD5, it must be 32 hex chars (or uncheck for plain password)."
            )
        else:
            self.lbl_acc_md5_preview.setText(md5_hex(txt))

    def create_account_dialog(self) -> None:
        dlg = NewAccountDialog(self)
        if dlg.exec() != QDialog.Accepted:
            return
        try:
            new_jid = self.db.create_account(
                login=dlg.ed_login.text(),
                password_input=dlg.ed_pass.text(),
                sec_primary=int(dlg.cmb_rank.currentData()),
                sec_content=int(dlg.cmb_rank.currentData()),
                name=dlg.ed_name.text(),
                email=dlg.ed_email.text(),
                silk_own=dlg.sp_silk.value(),
                raw_md5=dlg.chk_raw_md5.isChecked(),
            )
            self.cache.invalidate_dynamic_searches()
            self.load_accounts()
            self.status_bar.showMessage(f"Created account '{dlg.ed_login.text().strip()}' (Account ID {new_jid}).")
        except Exception as exc:
            QMessageBox.critical(self, "Create Account Failed", str(exc))

    def save_account(self) -> None:
        if not self.selected_account:
            return
        jid = int(self.selected_account["JID"])
        sec = int(self.cmb_acc_sec.currentData())
        pass_text = self.ed_acc_pass.text()
        # Only treat input as raw MD5 if checked AND it actually looks like an MD5 or user intended it
        use_raw_md5 = self.chk_acc_raw_md5.isChecked() and is_valid_md5(pass_text)
        try:
            self.db.update_account(
                jid=jid,
                new_login=self.ed_acc_login.text(),
                new_password_input=pass_text,
                sec_primary=sec,
                sec_content=sec,
                gm_rank=self.sp_acc_gmrank.value(),
                name=self.ed_acc_name.text(),
                email=self.ed_acc_email.text(),
                silk_own=self.sp_silk_own.value(),
                silk_gift=self.sp_silk_gift.value(),
                silk_point=self.sp_silk_point.value(),
                raw_md5=use_raw_md5,
            )
            self.cache.invalidate_dynamic_searches()
            self.load_accounts()
            self.load_characters()
            self.status_bar.showMessage(f"Saved account '{self.ed_acc_login.text().strip()}' (Account ID {jid}).")
        except Exception as exc:
            QMessageBox.critical(self, "Save Account Failed", str(exc))

    def toggle_account_block(self) -> None:
        if not self.selected_account:
            return
        jid = int(self.selected_account["JID"])
        login = self.selected_account["StrUserID"]
        currently_blocked = bool(self.selected_account["IsBlocked"])
        try:
            self.db.set_account_block(jid, login, not currently_blocked)
            self.cache.invalidate_dynamic_searches()
            self.load_accounts()
            state = "Unbanned" if currently_blocked else "Banned"
            self.status_bar.showMessage(f"{state} account '{login}' (Account ID {jid}).")
        except Exception as exc:
            QMessageBox.critical(self, "Ban Toggle Failed", str(exc))

    # ------------------------------------------------------------------
    # Characters & Gold Logic
    # ------------------------------------------------------------------
    def load_characters(self) -> None:
        term = self.ed_char_search.text()
        cached = self.cache.get_character_search(term)
        if cached is not None:
            self._populate_characters(cached)
        try:
            characters = self.db.list_characters(term)
        except Exception as exc:
            if cached is None:
                QMessageBox.critical(self, "Error Loading Characters", str(exc))
            else:
                self.status_bar.showMessage(f"Showing cached character search (DB unavailable: {exc})")
            return
        self.cache.put_character_search(term, characters)
        self._save_cache_safe()
        self._populate_characters(characters)

    def _populate_characters(self, characters: list[dict]) -> None:
        self.characters = characters
        prev_cid = self.selected_char["CharID"] if self.selected_char else None
        self.tbl_chars.setSortingEnabled(False)
        self.tbl_chars.setRowCount(len(self.characters))

        self.cmb_item_char.blockSignals(True)
        prev_item_cid = self.cmb_item_char.currentData()
        self.cmb_item_char.clear()

        for i, c in enumerate(self.characters):
            self.tbl_chars.setItem(
                i, 0, make_table_item(str(c["CharID"]), c, align_right=True, sort_key=int(c["CharID"]))
            )
            self.tbl_chars.setItem(i, 1, make_table_item(c["CharName16"]))
            self.tbl_chars.setItem(i, 2, make_table_item(c["AccountID"]))
            self.tbl_chars.setItem(
                i, 3, make_table_item(str(c["CurLevel"]), align_right=True, sort_key=int(c["CurLevel"]))
            )
            self.tbl_chars.setItem(
                i, 4, make_table_item(f"{c['RemainGold']:,}", align_right=True, sort_key=int(c["RemainGold"]))
            )
            self.tbl_chars.setItem(
                i, 5, make_table_item(f"{c['StorageGold']:,}", align_right=True, sort_key=int(c["StorageGold"]))
            )
            self.tbl_chars.setItem(
                i,
                6,
                make_table_item(
                    f"{c['RemainSkillPoint']:,}", align_right=True, sort_key=int(c["RemainSkillPoint"])
                ),
            )
            self.tbl_chars.setItem(
                i,
                7,
                make_table_item(
                    str(c["RemainStatPoint"]), align_right=True, sort_key=int(c["RemainStatPoint"])
                ),
            )

            self.cmb_item_char.addItem(
                f"{c['CharName16']} (Account: {c['AccountID']}, Lv.{c['CurLevel']})",
                c["CharID"],
            )

        if prev_item_cid is not None:
            idx = self.cmb_item_char.findData(prev_item_cid)
            if idx >= 0:
                self.cmb_item_char.setCurrentIndex(idx)
        self.cmb_item_char.blockSignals(False)

        self.tbl_chars.setSortingEnabled(True)
        target_row = 0 if self.characters else -1
        if prev_cid is not None:
            for row in range(self.tbl_chars.rowCount()):
                item = self.tbl_chars.item(row, 0)
                if item and (item.data(Qt.UserRole) or {}).get("CharID") == prev_cid:
                    target_row = row
                    break
        if target_row >= 0:
            self.tbl_chars.selectRow(target_row)
        self.tab_skills.sync_characters(self.characters, prev_cid)
        self.tab_gm_console.sync_characters(self.characters)

    def _on_char_selected(self) -> None:
        sel = self.tbl_chars.selectedItems()
        if not sel:
            self.selected_char = None
            return
        row_item = self.tbl_chars.item(sel[0].row(), 0)
        c = row_item.data(Qt.UserRole) if row_item else None
        if not c:
            self.selected_char = None
            return
        self.selected_char = c
        try:
            is_online = self.tools.is_char_online(int(c["CharID"]))
        except Exception:
            is_online = False
        online_tag = " [ONLINE]" if is_online else " [Offline]"
        self.lbl_char_info.setText(
            f"{c['CharName16']} (Account: {c['AccountID']} | Char ID {c['CharID']}){online_tag}"
        )
        self.lbl_char_info.setStyleSheet("color: #4ade80; font-weight: bold;" if is_online else "")
        self.ed_char_name.setText(c["CharName16"])
        self.ed_char_gold.setText(str(c["RemainGold"]))
        self.ed_storage_gold.setText(str(c["StorageGold"]))
        self.sp_char_lvl.setValue(int(c["CurLevel"]))
        self.sp_char_sp.setValue(int(c["RemainSkillPoint"]))
        self.sp_char_stat.setValue(int(c["RemainStatPoint"]))
        self.sp_char_str.setValue(int(c["Strength"]))
        self.sp_char_int.setValue(int(c["Intellect"]))

        hwan = int(c["HwanLevel"])
        idx = self.cmb_char_hwan.findData(hwan)
        if idx < 0:
            self.cmb_char_hwan.addItem(f"{hwan} - Custom Rank", hwan)
            idx = self.cmb_char_hwan.findData(hwan)
        self.cmb_char_hwan.setCurrentIndex(idx)

        # Load extended character data (gender model, orbs, teleport coords, bag/chest sizes)
        try:
            ext = self.tools.get_char_extended(int(c["CharID"]))
        except Exception:
            ext = None
        if ext:
            self.sp_char_orbs.setValue(max(0, min(5, int(ext.get("RemainHwanCount") or 0))))
            self.sp_char_scale.setValue(max(0, min(255, int(ext.get("Scale") or 0))))
            midx = self.cmb_char_model.findData(int(ext["RefObjID"]))
            if midx >= 0:
                self.cmb_char_model.setCurrentIndex(midx)
            reg = int(ext.get("LatestRegion") or 0)
            area = ext.get("AreaName") or f"Region {reg & 0xFFFF}"
            self.lbl_char_loc.setText(
                f"{area} (X:{int(ext.get('PosX') or 0)}, Z:{int(ext.get('PosZ') or 0)})"
            )
            inv_sz = int(ext.get("InventorySize") or 45)
            iidx = self.cmb_inv_size.findData(inv_sz)
            if iidx >= 0:
                self.cmb_inv_size.setCurrentIndex(iidx)
            ch_sz = int(ext.get("ChestSize") or 150)
            cidx = self.cmb_chest_size.findData(ch_sz)
            if cidx >= 0:
                self.cmb_chest_size.setCurrentIndex(cidx)
        else:
            self.lbl_char_loc.setText("-")

    def _adjust_gold(self, edit: QLineEdit, delta: int) -> None:
        if delta == 0:
            edit.setText("0")
            return
        try:
            cur = int(edit.text().replace(",", "").strip() or "0")
        except ValueError:
            cur = 0
        edit.setText(str(max(0, cur + delta)))

    def save_character(self) -> None:
        if not self.selected_char:
            return
        try:
            char_gold = int(self.ed_char_gold.text().replace(",", "").strip())
            stor_gold = int(self.ed_storage_gold.text().replace(",", "").strip())
        except ValueError:
            QMessageBox.warning(self, "Invalid Gold", "Gold values must be whole numbers.")
            return

        c = self.selected_char
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Edit Character & Gold"):
            return
        new_name = self.ed_char_name.text().strip()
        try:
            final_name = self.db.update_character_and_gold(
                char_id=int(c["CharID"]),
                user_jid=int(c["UserJID"]),
                account_id=str(c["AccountID"]),
                remain_gold=char_gold,
                storage_gold=stor_gold,
                level=self.sp_char_lvl.value(),
                skill_points=self.sp_char_sp.value(),
                stat_points=self.sp_char_stat.value(),
                strength=self.sp_char_str.value(),
                intellect=self.sp_char_int.value(),
                hwan_level=int(self.cmb_char_hwan.currentData()),
                new_char_name=new_name,
            )
            self.tools.set_hwan_and_orbs(
                int(c["CharID"]),
                int(self.cmb_char_hwan.currentData()),
                self.sp_char_orbs.value(),
            )
            self.cache.invalidate_dynamic_searches()
            self.load_characters()
            self.load_accounts()
            self.status_bar.showMessage(
                f"Saved '{final_name or c['CharName16']}': Carried Gold = {char_gold:,}, Storage Gold = {stor_gold:,}."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Save Character Failed", str(exc))

    def apply_gender_appearance(self) -> None:
        if not self.selected_char:
            return
        model_id = self.cmb_char_model.currentData()
        if model_id is None:
            return
        c = self.selected_char
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Gender / Model Change"):
            return
        try:
            res = self.tools.change_char_gender_or_model(
                char_id=int(c["CharID"]),
                new_ref_obj_id=int(model_id),
                scale=self.sp_char_scale.value(),
                convert_equipped_gender=self.chk_convert_gender_gear.isChecked(),
            )
            self.cache.data["storage_items"] = {}
            self.load_storage_items()
            msg = f"Updated appearance for '{c['CharName16']}' to {res['new_model']}."
            if res["converted"]:
                msg += f" Converted {len(res['converted'])} equipped item(s) to match gender."
            self.status_bar.showMessage(msg)
            if res["converted"] or res["skipped"]:
                details = "\n".join(res["converted"])
                if res["skipped"]:
                    details += "\nSkipped (no opposite-gender match):\n" + "\n".join(res["skipped"])
                QMessageBox.information(self, "Appearance & Gear Updated", details)
        except Exception as exc:
            QMessageBox.critical(self, "Appearance Update Failed", str(exc))

    def apply_bag_chest_size(self) -> None:
        if not self.selected_char:
            return
        c = self.selected_char
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Resize Bag/Chest"):
            return
        try:
            inv_sz = int(self.cmb_inv_size.currentData())
            ch_sz = int(self.cmb_chest_size.currentData())
            self.tools.set_inventory_and_chest_size(int(c["CharID"]), int(c["UserJID"]), inv_sz, ch_sz)
            self.cache.invalidate_dynamic_searches()
            self.load_characters()
            self.status_bar.showMessage(f"Set '{c['CharName16']}' Bag={inv_sz} slots, Storage Chest={ch_sz} slots.")
        except Exception as exc:
            QMessageBox.critical(self, "Resize Failed", str(exc))

    def _save_custom_waypoint(self) -> None:
        if not self.selected_char:
            QMessageBox.warning(self, "No Character", "Select a character whose position you want to bookmark.")
            return
        ext = self.tools.get_char_extended(int(self.selected_char["CharID"]))
        if not ext:
            return
        reg = int(ext.get("LatestRegion") or 0) & 0xFFFF
        x = float(ext.get("PosX") or 0.0)
        y = float(ext.get("PosY") or 0.0)
        z = float(ext.get("PosZ") or 0.0)
        w = int(ext.get("WorldID") or 1)
        area = str(ext.get("AreaName") or f"Region {reg}")
        default_name = f"{area} ({int(x)}, {int(z)})"
        name, ok = QInputDialog.getText(
            self,
            "Save Waypoint Bookmark",
            f"Bookmark current coordinates of '{self.selected_char['CharName16']}':\nRegion={reg}, X={x:.1f}, Y={y:.1f}, Z={z:.1f}",
            text=default_name,
        )
        if not ok or not name.strip():
            return
        try:
            self.tools.save_custom_waypoint(name.strip(), reg, x, y, z, w)
            self._reload_waypoint_combo()
            self.cmb_teleport.setCurrentText(name.strip())
            self.tab_gm_console._reload_waypoint_choices()
            self.status_bar.showMessage(f"Saved waypoint '{name.strip()}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Save Waypoint Failed", str(exc))

    def _delete_custom_waypoint(self) -> None:
        name = self.cmb_teleport.currentText().strip()
        if not name:
            return
        try:
            removed = self.tools.delete_custom_waypoint(name)
            if removed:
                self._reload_waypoint_combo()
                self.tab_gm_console._reload_waypoint_choices()
                self.status_bar.showMessage(f"Deleted waypoint '{name}'.")
        except Exception as exc:
            QMessageBox.warning(self, "Cannot Delete Waypoint", str(exc))

    def _kick_selected_char(self) -> None:
        if not self.selected_char:
            return
        char_name = str(self.selected_char["CharName16"])
        if QMessageBox.question(self, "Kick Online Player", f"Execute /BAN on '{char_name}' to disconnect them from SR_GameServer?") != QMessageBox.Yes:
            return

        def task():
            cfg = self.config
            self.tools.ensure_gm_bridge_ready(cfg.gm_bridge_user, cfg.gm_bridge_password, cfg.gm_bridge_char)
            return self.gm_bridge.kick_or_ban_user(self.bridge_config(True), char_name)

        w = BridgeTaskWorker(task, self)
        self._bg_workers.append(w)
        w.succeeded.connect(lambda msg: (self.status_bar.showMessage(msg), QTimer.singleShot(700, self._on_char_selected)))
        w.failed.connect(lambda err: QMessageBox.critical(self, "Kick Failed", err))
        w.finished.connect(lambda: self._bg_workers.remove(w) if w in self._bg_workers else None)
        w.start()

    def _apply_test_preset(self) -> None:
        if not self.selected_char:
            return
        c = self.selected_char
        char_name = str(c["CharName16"])
        if QMessageBox.question(
            self,
            "Apply Test Character Preset",
            f"Configure '{char_name}' with:\n"
            "- Level 110, 10,000,000 SP, 1B Carried / 5B Storage Gold\n"
            "- Knighthood Rank 6 + 5 Berserk Orbs\n"
            "- Full Bag (109) & Chest (240)\n"
            "- Maxed Skills for active masteries + Super Speed/Damage/Return Scrolls\n\nContinue?",
        ) != QMessageBox.Yes:
            return
        if not self.guard_char_offline(int(c["CharID"]), char_name, "Apply Test Preset"):
            return
        try:
            res = self.tools.apply_test_character_preset(
                char_id=int(c["CharID"]),
                user_jid=int(c["UserJID"]),
                account_id=str(c["AccountID"]),
            )
            self.cache.invalidate_dynamic_searches()
            self.load_characters()
            self.load_accounts()
            self.load_storage_items()
            self.status_bar.showMessage(
                f"Test preset applied to '{char_name}': {res['skills'].get('learned_or_upgraded', 0)} skill(s) updated, {len(res['scrolls_added'])} scroll stack(s) added."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Apply Preset Failed", str(exc))

    def copy_selected_wp(self) -> None:
        reg, x, y, z, _ = self.cmb_teleport.currentData()
        cmd = format_wp_command(reg, x, y, z)
        QApplication.clipboard().setText(cmd)
        self.status_bar.showMessage(f"Copied '{cmd}' to clipboard.")

    def teleport_selected_char(self) -> None:
        if not self.selected_char:
            return
        if self._tp_worker is not None and self._tp_worker.isRunning():
            return
        c = self.selected_char
        char_name = str(c["CharName16"])
        town_label = self.cmb_teleport.currentText()
        reg, x, y, z, w = self.cmb_teleport.currentData()
        try:
            self.tools.teleport_character(int(c["CharID"]), reg, x, y, z, w)
            self._on_char_selected()
        except Exception as exc:
            QMessageBox.critical(self, "Teleport Failed", str(exc))
            return

        if not self.chk_live_teleport.isChecked():
            self.status_bar.showMessage(
                f"Teleported '{char_name}' to {town_label} in SQL (relog if online)."
            )
            return

        self.btn_tp.setEnabled(False)
        self.status_bar.showMessage(
            f"Teleporting '{char_name}' live to {town_label} via GM Bridge..."
        )
        worker = LiveTeleportWorker(
            self.config, self.gm_bridge, char_name, town_label, reg, x, y, z, w, self
        )
        self._tp_worker = worker
        worker.succeeded.connect(lambda msg: self._on_live_tp_done(msg, ok=True))
        worker.failed.connect(
            lambda err: self._on_live_tp_done(
                f"SQL updated for '{char_name}' (relog if online). Live GM Bridge unavailable: {err}",
                ok=False,
            )
        )
        worker.start()

    def _on_live_tp_done(self, msg: str, ok: bool) -> None:
        self.btn_tp.setEnabled(True)
        self.status_bar.showMessage(msg)
        if not ok:
            log(msg)

    def reset_selected_stats(self) -> None:
        if not self.selected_char:
            return
        c = self.selected_char
        if QMessageBox.question(
            self, "Reset Stats", f"Reset STR & INT to pure base for '{c['CharName16']}' (Lv.{c['CurLevel']}) and refund free Stat Points?"
        ) != QMessageBox.Yes:
            return
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Reset Stats"):
            return
        try:
            res = self.tools.reset_char_stats(int(c["CharID"]))
            self.cache.invalidate_dynamic_searches()
            self.load_characters()
            self.status_bar.showMessage(
                f"Reset '{c['CharName16']}': STR={res['strength']}, INT={res['intellect']}, StatPt={res['stat_points']}."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Stat Reset Failed", str(exc))

    def clear_selected_pk_job(self) -> None:
        if not self.selected_char:
            return
        c = self.selected_char
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Clear PK/Job Penalties"):
            return
        try:
            self.tools.clear_pk_and_job_penalties(int(c["CharID"]))
            self.status_bar.showMessage(f"Cleared PK & Job cooldown penalties for '{c['CharName16']}'.")
        except Exception as exc:
            QMessageBox.critical(self, "Clear Penalties Failed", str(exc))

    def _jump_to_char_skills(self) -> None:
        if not self.selected_char:
            return
        self.tab_skills.sync_characters(self.characters, int(self.selected_char["CharID"]))
        self.tabs.setCurrentWidget(self.tab_skills)

    def _jump_to_char_items(self) -> None:
        if not self.selected_char:
            return
        idx = self.cmb_item_char.findData(self.selected_char["CharID"])
        if idx >= 0:
            self.cmb_item_char.setCurrentIndex(idx)
        self.tabs.setCurrentIndex(2)

    def open_give_set_dialog(self) -> None:
        c = self._current_item_char()
        if not c:
            QMessageBox.warning(self, "No Character", "Select a character first.")
            return
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Give Full Gear Set"):
            return
        ext = self.tools.get_char_extended(int(c["CharID"]))
        code = str((ext or {}).get("ModelCodeName") or "")
        race = "EU" if "_EU_" in code else "CH"
        gender = "W" if "_WOMAN_" in code else "M"
        dlg = EquipmentSetDialog(
            tools=self.tools,
            magic_opt_by_name=self.magic_opt_by_name,
            char_id=int(c["CharID"]),
            char_name=c["CharName16"],
            user_jid=int(c["UserJID"]),
            default_storage=int(self.cmb_item_storage.currentData()),
            default_race=race,
            default_gender=gender,
            parent=self,
        )
        dlg.exec()
        self.load_storage_items()

    # ------------------------------------------------------------------
    # Items, White Stats & Blue Options Logic
    # ------------------------------------------------------------------
    def _current_item_char(self) -> dict | None:
        cid = self.cmb_item_char.currentData()
        if cid is None:
            return None
        for c in self.characters:
            if c["CharID"] == cid:
                return c
        return None

    def load_storage_items(self) -> None:
        c = self._current_item_char()
        if not c:
            self.tbl_items.setRowCount(0)
            self.current_items = []
            return
        storage_type = int(self.cmb_item_storage.currentData())
        cid = int(c["CharID"])
        jid = int(c["UserJID"])
        cached = self.cache.get_storage_items(storage_type, cid, jid)
        if cached is not None:
            self._render_storage_items(cached, storage_type)
        try:
            items = self.db.get_storage_items(
                storage_type=storage_type,
                char_id=cid,
                user_jid=jid,
            )
        except Exception as exc:
            if cached is None:
                QMessageBox.critical(self, "Error Loading Items", str(exc))
            else:
                self.status_bar.showMessage(f"Showing cached inventory items (DB unavailable: {exc})")
            return
        self.cache.put_storage_items(storage_type, cid, jid, items)
        self._save_cache_safe()
        self._render_storage_items(items, storage_type)

    def _render_storage_items(self, items: list[dict[str, Any]], storage_type: int) -> None:
        self.current_items = items
        prev_id64 = self.selected_inv_item.get("ID64") if self.selected_inv_item else None
        self.tbl_items.setSortingEnabled(False)
        self.tbl_items.setRowCount(len(self.current_items))
        for i, it in enumerate(self.current_items):
            slot = int(it["Slot"])
            t2 = int(it.get("TypeID2") or 0)
            t3 = int(it.get("TypeID3") or 0)
            slot_str = describe_slot(storage_type, slot)
            deg = get_item_degree(it)
            cat = get_item_category(it)
            rarity = get_item_rarity(it)
            cat_deg = f"{deg}D {cat}" if deg > 0 else cat
            name_str = it["DisplayName"]
            if t2 == 1 and rarity != "Normal":
                name_str = f"{name_str} [{rarity}]"

            if t2 == 1:
                qty_dur = f"Dur: {it['Data']}" if int(it.get("Dur_L") or 0) > 0 else f"Val: {it['Data']}"
                plus_str = f"+{it['OptLevel']}"
                plus_sort = int(it["OptLevel"] or 0)
            else:
                qty_dur = f"x{it['Data']}"
                plus_str = "-"
                plus_sort = -1

            white_str = summarize_variance(int(it["Variance"] or 0), t2, t3)
            blue_str = summarize_mag_params(it, self.magic_opt_by_id) if t2 == 1 else "-"
            tip = f"DB Code: {it['CodeName128']} | RefID: {it['RefItemID']} | ID64: {it['ID64']} | Slot {slot}"

            slot_item = make_table_item(slot_str, it, tooltip=tip, sort_key=slot)
            if storage_type == 0 and slot < 13:
                slot_item.setForeground(QColor("#93c5fd"))
            name_item = make_table_item(name_str, tooltip=tip)
            if "Sun" in rarity or "Legend" in rarity:
                name_item.setForeground(QColor("#facc15"))
            elif "Moon" in rarity or "Set" in rarity:
                name_item.setForeground(QColor("#60a5fa"))
            elif "Star" in rarity or "Nova" in rarity:
                name_item.setForeground(QColor("#c084fc"))

            self.tbl_items.setItem(i, 0, slot_item)
            self.tbl_items.setItem(i, 1, name_item)
            self.tbl_items.setItem(i, 2, make_table_item(cat_deg, tooltip=tip))
            self.tbl_items.setItem(i, 3, make_table_item(plus_str, align_right=True, tooltip=tip, sort_key=plus_sort))
            self.tbl_items.setItem(
                i, 4, make_table_item(qty_dur, align_right=True, tooltip=tip, sort_key=int(it["Data"] or 0))
            )
            self.tbl_items.setItem(i, 5, make_table_item(white_str, tooltip=tip))
            self.tbl_items.setItem(i, 6, make_table_item(blue_str, tooltip=tip))

        self.tbl_items.setSortingEnabled(True)
        if self.current_items:
            target_row = 0
            if prev_id64 is not None:
                for row in range(self.tbl_items.rowCount()):
                    item = self.tbl_items.item(row, 0)
                    if item and (item.data(Qt.UserRole) or {}).get("ID64") == prev_id64:
                        target_row = row
                        break
            self.tbl_items.selectRow(target_row)
        else:
            self.selected_inv_item = None
            self._clear_item_editor()

    def _clear_item_editor(self) -> None:
        self._populating_item_editor = True
        self.lbl_item_slot.setText("-")
        self.lbl_item_name.setText("-")
        self.lbl_item_meta.setText("-")
        self.lbl_item_id64.setText("-")
        self.lbl_item_codename.setText("-")
        self.lbl_item_raw_variance.setText("0")
        self.lbl_item_raw_mags.setText("-")
        self.sp_item_opt.setValue(0)
        self.sp_item_data.setValue(0)
        self.lbl_item_data_hint.setText("")
        self.ed_item_creater.clear()
        self._rebuild_white_stat_controls(0, 0, 0)
        for cmb, sp, lbl in self.blue_rows:
            cmb.setCurrentIndex(0)
            sp.setValue(0)
            lbl.setText("")
        self.blue_box.setEnabled(False)
        self._populating_item_editor = False

    def _rebuild_white_stat_controls(self, variance: int, type_id2: int, type_id3: int) -> None:
        while self.white_form.rowCount() > 0:
            self.white_form.removeRow(0)
        self.white_stat_controls = []

        decoded = decode_variance(variance, type_id2, type_id3)
        if not decoded:
            self.white_box.setEnabled(False)
            self.lbl_white_status.setText(
                "White stats (%) only apply to Weapons, Shields, Armor, and Accessories."
            )
            return

        self.white_box.setEnabled(True)
        self.lbl_white_status.setText("Set stat percentages (0% = base, 100% = full blue/max white):")
        layout_def = get_variance_kind(type_id2, type_id3)
        from game_translator import VARIANCE_LAYOUTS

        shifts = VARIANCE_LAYOUTS[layout_def]
        for (label, pct, _raw5), (_lbl2, shift) in zip(decoded, shifts):
            sp = QSpinBox()
            sp.setRange(0, 100)
            sp.setSuffix("%")
            sp.setValue(pct)
            sp.valueChanged.connect(self._sync_raw_preview_labels)
            self.white_stat_controls.append((shift, sp))
            self.white_form.addRow(f"{label}:", sp)

    def _set_all_white_stats(self, pct: int) -> None:
        for _shift, sp in self.white_stat_controls:
            sp.setValue(pct)

    def _on_inv_item_selected(self) -> None:
        sel = self.tbl_items.selectedItems()
        if not sel:
            self.selected_inv_item = None
            return
        row_item = self.tbl_items.item(sel[0].row(), 0)
        it = row_item.data(Qt.UserRole) if row_item else None
        if not it:
            self.selected_inv_item = None
            return
        self.selected_inv_item = it
        storage_type = int(self.cmb_item_storage.currentData())

        self._populating_item_editor = True
        try:
            t2 = int(it.get("TypeID2") or 0)
            t3 = int(it.get("TypeID3") or 0)
            deg = get_item_degree(it)
            cat = get_item_category(it)
            rarity = get_item_rarity(it)
            req_lvl = int(it.get("ReqLevel1") or 0)

            self.lbl_item_slot.setText(describe_slot(storage_type, int(it["Slot"])))
            self.lbl_item_name.setText(it["DisplayName"])
            if t2 == 1:
                meta_parts = [f"{deg}th Degree" if deg > 0 else "Equipment", cat, rarity, f"Req Lv. {req_lvl}"]
            else:
                meta_parts = [cat, f"Req Lv. {req_lvl}" if req_lvl > 0 else "Any Level"]
            self.lbl_item_meta.setText(" — ".join(meta_parts))

            self.sp_item_refid.setValue(int(it["RefItemID"]))
            self.sp_item_opt.setValue(int(it["OptLevel"]))
            self.sp_item_opt.setEnabled(t2 == 1)

            if t2 == 1:
                dur_l = int(it.get("Dur_L") or 0)
                self.lbl_item_data_title.setText("Current Durability:")
                self.lbl_item_data_hint.setText(f"(Base Max: {dur_l})" if dur_l > 0 else "")
            else:
                self.lbl_item_data_title.setText("Stack Quantity:")
                self.lbl_item_data_hint.setText(f"(Max Stack: {it.get('MaxStack', 1)})")

            self.sp_item_data.setValue(int(it["Data"]))
            self.ed_item_creater.setText(it["CreaterName"] or "")
            self.lbl_item_id64.setText(str(it["ID64"]))
            self.lbl_item_codename.setText(it["CodeName128"] or "-")

            # White Stats
            self._rebuild_white_stat_controls(int(it["Variance"] or 0), t2, t3)

            # Blue Options
            is_equip = t2 == 1
            self.blue_box.setEnabled(is_equip)
            self.lbl_blue_status.setText(
                f"Edit Blue Options (matched for {deg}D):" if (is_equip and deg > 0)
                else ("Edit Blue Options:" if is_equip else "Blue options only apply to equipment / avatars / Devil's Spirits.")
            )
            self._orig_blue_slot_ids = [("", 0)] * 12

            for idx, (cmb, sp, lbl) in enumerate(self.blue_rows):
                raw_mag = int(it.get(f"MagParam{idx + 1}") or 0)
                cmb.blockSignals(True)
                sp.blockSignals(True)
                if raw_mag and is_equip:
                    dec = decode_mag_param(raw_mag, self.magic_opt_by_id)
                    opt_name = dec["opt_name"]
                    opt_id = dec["opt_id"]
                    val = dec["value"]
                    self._orig_blue_slot_ids[idx] = (opt_name, opt_id)
                    cidx = cmb.findData(opt_name)
                    if cidx < 0 and opt_name:
                        cmb.addItem(f"[DB] {dec['friendly_name']}", opt_name)
                        cidx = cmb.findData(opt_name)
                    elif cidx < 0 and opt_id:
                        key = f"__ID_{opt_id}"
                        cmb.addItem(f"Unknown Option #{opt_id}", key)
                        cidx = cmb.findData(key)
                    cmb.setCurrentIndex(max(0, cidx))
                    sp.setEnabled(True)
                    sp.setValue(val)
                    self._update_blue_hint_label(idx)
                else:
                    cmb.setCurrentIndex(0)
                    sp.setValue(0)
                    sp.setEnabled(False)
                    lbl.setText("")
                cmb.blockSignals(False)
                sp.blockSignals(False)

            self._sync_raw_preview_labels()
        finally:
            self._populating_item_editor = False

    def _on_blue_option_changed(self, row_idx: int) -> None:
        if self._populating_item_editor or not self.selected_inv_item:
            return
        cmb, sp, lbl = self.blue_rows[row_idx]
        opt_name = cmb.currentData() or ""
        if not opt_name:
            sp.blockSignals(True)
            sp.setValue(0)
            sp.setEnabled(False)
            sp.blockSignals(False)
            lbl.setText("")
            self._sync_raw_preview_labels()
            return

        sp.setEnabled(True)
        deg = get_item_degree(self.selected_inv_item)
        ref = self._resolve_magic_opt_row(opt_name, deg)
        if sp.value() == 0:
            _mn, mx = get_magic_option_range(ref)
            sp.blockSignals(True)
            sp.setValue(mx)
            sp.blockSignals(False)
        self._update_blue_hint_label(row_idx)
        self._sync_raw_preview_labels()

    def _on_blue_value_changed(self, row_idx: int) -> None:
        if self._populating_item_editor:
            return
        self._update_blue_hint_label(row_idx)
        self._sync_raw_preview_labels()

    def _update_blue_hint_label(self, row_idx: int) -> None:
        if not self.selected_inv_item:
            return
        cmb, sp, lbl = self.blue_rows[row_idx]
        opt_name = cmb.currentData() or ""
        if not opt_name:
            lbl.setText("")
            return
        if opt_name.startswith("__ID_"):
            lbl.setText(f"Value: {sp.value()}")
            return
        deg = get_item_degree(self.selected_inv_item)
        orig_name, orig_id = self._orig_blue_slot_ids[row_idx]
        ref = self.magic_opt_by_id.get(orig_id) if (orig_name == opt_name and orig_id) else self._resolve_magic_opt_row(opt_name, deg)
        mn, mx = get_magic_option_range(ref)
        val_txt = format_magic_value(opt_name, sp.value())
        deg_txt = f"{deg}D normal: {mn}–{mx}" if deg > 0 else f"Normal: {mn}–{mx}"
        lbl.setText(f"{val_txt}  ({deg_txt})")

    def _maximize_selected_blues(self) -> None:
        if not self.selected_inv_item:
            return
        deg = get_item_degree(self.selected_inv_item)
        for idx, (cmb, sp, _lbl) in enumerate(self.blue_rows):
            opt_name = cmb.currentData() or ""
            if not opt_name or opt_name.startswith("__ID_"):
                continue
            orig_name, orig_id = self._orig_blue_slot_ids[idx]
            ref = self.magic_opt_by_id.get(orig_id) if (orig_name == opt_name and orig_id) else self._resolve_magic_opt_row(opt_name, deg)
            _mn, mx = get_magic_option_range(ref)
            sp.setValue(mx)

    def _clear_all_blues(self) -> None:
        for cmb, _sp, _lbl in self.blue_rows:
            cmb.setCurrentIndex(0)

    def _collect_encoded_variance_and_mags(self) -> tuple[int, list[int]]:
        it = self.selected_inv_item
        if not it:
            return (0, [0] * 12)
        t2 = int(it.get("TypeID2") or 0)
        t3 = int(it.get("TypeID3") or 0)
        base_var = int(it.get("Variance") or 0)
        if self.white_stat_controls and get_variance_kind(t2, t3):
            pcts = [sp.value() for _shift, sp in self.white_stat_controls]
            variance = encode_variance(pcts, t2, t3, base_var)
        else:
            variance = base_var

        deg = get_item_degree(it)
        mags: list[int] = []
        for idx, (cmb, sp, _lbl) in enumerate(self.blue_rows):
            opt_name = cmb.currentData() or ""
            if not opt_name or t2 != 1:
                continue
            val = sp.value()
            if opt_name.startswith("__ID_"):
                opt_id = int(opt_name.split("_")[-1])
            else:
                orig_name, orig_id = self._orig_blue_slot_ids[idx]
                if orig_name == opt_name and orig_id:
                    opt_id = orig_id
                else:
                    ref = self._resolve_magic_opt_row(opt_name, deg)
                    if not ref:
                        continue
                    opt_id = int(ref["ID"])
            mags.append((int(val) << 32) | int(opt_id))

        padded_mags = (mags + [0] * 12)[:12]
        return (variance, padded_mags)

    def _sync_raw_preview_labels(self) -> None:
        if not self.selected_inv_item:
            return
        variance, mags = self._collect_encoded_variance_and_mags()
        self.lbl_item_raw_variance.setText(str(variance))
        active = [str(m) for m in mags if m != 0]
        self.lbl_item_raw_mags.setText(", ".join(active) if active else "None (0)")

    def open_add_item_dialog(self) -> None:
        c = self._current_item_char()
        if not c:
            QMessageBox.warning(self, "No Character", "Select a character first.")
            return
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Spawn Item"):
            return
        if not self.item_catalog:
            self.item_catalog = self.db.load_item_catalog()
        dlg = AddItemDialog(
            db=self.db,
            catalog=self.item_catalog,
            char_id=int(c["CharID"]),
            char_name=c["CharName16"],
            user_jid=int(c["UserJID"]),
            account_id=c["AccountID"],
            default_storage=int(self.cmb_item_storage.currentData()),
            parent=self,
        )
        dlg.exec()
        self.load_storage_items()

    def save_selected_item(self) -> None:
        c = self._current_item_char()
        it = self.selected_inv_item
        if not c or not it:
            return
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Save Item Stats"):
            return
        variance, mags = self._collect_encoded_variance_and_mags()
        storage_type = int(self.cmb_item_storage.currentData())
        try:
            self.db.edit_item(
                storage_type=storage_type,
                char_id=int(c["CharID"]),
                user_jid=int(c["UserJID"]),
                slot=int(it["Slot"]),
                item_id64=int(it["ID64"]),
                ref_item_id=self.sp_item_refid.value(),
                opt_level=self.sp_item_opt.value(),
                variance=variance,
                data_val=self.sp_item_data.value(),
                creater_name=self.ed_item_creater.text(),
                mag_params=mags,
            )
            self.load_storage_items()
            self.status_bar.showMessage(
                f"Saved '{it['DisplayName']}' ({describe_slot(storage_type, int(it['Slot']))})."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Save Item Failed", str(exc))

    def delete_selected_item(self) -> None:
        c = self._current_item_char()
        it = self.selected_inv_item
        if not c or not it:
            return
        if not self.guard_char_offline(int(c["CharID"]), str(c["CharName16"]), "Delete Item"):
            return
        storage_type = int(self.cmb_item_storage.currentData())
        owner_name = c["AccountID"] if storage_type == 1 else c["CharName16"]
        slot_desc = describe_slot(storage_type, int(it["Slot"]))
        reply = QMessageBox.question(
            self,
            "Delete Item",
            f"Delete '{it['DisplayName']}' from {slot_desc}?",
        )
        if reply != QMessageBox.Yes:
            return
        try:
            self.db.delete_item(storage_type, owner_name, int(it["Slot"]))
            self.load_storage_items()
            self.status_bar.showMessage(f"Deleted '{it['DisplayName']}' from {slot_desc}.")
        except Exception as exc:
            QMessageBox.critical(self, "Delete Item Failed", str(exc))

    # ------------------------------------------------------------------
    # Server Processes
    # ------------------------------------------------------------------
    def refresh_server_processes(self) -> None:
        self.tab_server.refresh_processes_and_ports()

    def launch_server_bat(self) -> None:
        bat = ROOT_DIR / "Start_VSRO_Server.bat"
        if not bat.is_file():
            QMessageBox.warning(self, "Missing File", f"Could not find {bat}")
            return
        subprocess.Popen(["cmd.exe", "/c", "start", "", str(bat)], cwd=str(ROOT_DIR))
        self.status_bar.showMessage("Launched Start_VSRO_Server.bat.")

    def stop_server_bat(self) -> None:
        bat = ROOT_DIR / "Stop_VSRO_Server.bat"
        if not bat.is_file():
            QMessageBox.warning(self, "Missing File", f"Could not find {bat}")
            return
        if QMessageBox.question(self, "Stop Server", "Stop all running vSRO server processes?") != QMessageBox.Yes:
            return
        self.gm_bridge.disconnect()
        subprocess.Popen(["cmd.exe", "/c", "start", "", str(bat)], cwd=str(ROOT_DIR))
        QTimer.singleShot(2500, self.refresh_server_processes)

    def open_about_dialog(self) -> None:
        QMessageBox.about(
            self,
            "About vSRO Administration Console",
            "<h3>vSRO Server Suite — Administration Console</h3>"
            "<p>Complete desktop management suite for vSRO 1.188 private servers: "
            "Accounts, Characters, Equipment &amp; Blues, Skills, Live GM Bridge, "
            "Item Mall (F10), Guilds &amp; Fortress, Drop Rates, NPCs, Schedules, "
            "Game Logs, and Server/Database Backups.</p>"
            "<hr>"
            "<p><b>Copyright &copy; Omar Hamada</b><br>"
            "Support / Contact (WhatsApp &amp; Telegram): <b>+79956812813</b></p>",
        )

    def closeEvent(self, event) -> None:
        self.tab_gm_console.chk_monitor.setChecked(False)
        if self._tp_worker is not None and self._tp_worker.isRunning():
            self._tp_worker.wait(2000)
        for w in list(self._bg_workers):
            if w.isRunning():
                w.wait(2000)
        self.gm_bridge.disconnect()
        super().closeEvent(event)


def main() -> int:
    log("Launching vSRO Admin Tool UI...")
    app = QApplication(sys.argv)
    apply_dark_theme(app)
    win = AdminMainWindow()
    win.show()
    log("Main window visible. Press Ctrl+C in terminal or close window to exit.")
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
