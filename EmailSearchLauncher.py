from __future__ import annotations

import configparser
import json
import os
import shutil
import sys
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client
from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
)


def get_app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def get_user_data_dir() -> Path:
    local_app_data = os.getenv("LOCALAPPDATA")
    base_dir = Path(local_app_data) if local_app_data else Path.home() / "AppData" / "Local"
    return base_dir / "ShippingEmailSearch"


def get_config_path() -> Path:
    if not getattr(sys, "frozen", False):
        return get_app_dir() / "config.ini"

    user_config_path = get_user_data_dir() / "config.ini"
    if not user_config_path.exists():
        user_config_path.parent.mkdir(parents=True, exist_ok=True)
        bundled_config_paths = (
            get_app_dir() / "config.ini",
            Path(getattr(sys, "_MEIPASS", get_app_dir())) / "config.ini",
        )
        for bundled_path in bundled_config_paths:
            if bundled_path.exists():
                shutil.copy2(bundled_path, user_config_path)
                break
    return user_config_path


CONFIG_PATH = get_config_path()
APP_VERSION = "0.0.1"
DEFAULT_CONFIG = """
[ScanSettings]
max_days_back = 0
max_emails_per_sync = 0
skip_folders = deleted items, junk email, drafts, outbox
skip_attachment_extraction = false
max_worker_threads = 4

[Database]
path = %LOCALAPPDATA%/ShippingEmailSearch/Shipping_Email_Search.db

[FolderSelection]
mode = all
selected_folders = []

[App]
first_run_complete = false

[Logging]
level = INFO
"""


def load_config() -> configparser.ConfigParser:
    config = configparser.ConfigParser(interpolation=None)
    if CONFIG_PATH.exists():
        config.read(CONFIG_PATH, encoding="utf-8")
    else:
        config.read_string(DEFAULT_CONFIG)
    for section in ("ScanSettings", "Database", "FolderSelection", "App", "Logging"):
        if not config.has_section(section):
            config.add_section(section)
    return config


def save_config(config: configparser.ConfigParser) -> None:
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    with CONFIG_PATH.open("w", encoding="utf-8") as config_file:
        config.write(config_file)


class SettingsWindow(QDialog):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(f"Shipping Email Search Settings - Version {APP_VERSION}")
        self.resize(760, 720)
        self.config = load_config()
        self.skipped_folder_names = {
            name.strip().casefold()
            for name in self.config.get(
                "ScanSettings", "skip_folders", fallback=""
            ).split(",")
            if name.strip()
        }
        self.folder_items: list[tuple[QTreeWidgetItem, tuple[str, str]]] = []
        self.folder_tree_loaded = False
        self.saved_folder_mode = self.config.get(
            "FolderSelection", "mode", fallback="all"
        ).casefold()
        try:
            self.saved_folder_keys = {
                (str(value[0]), str(value[1]))
                for value in json.loads(
                    self.config.get("FolderSelection", "selected_folders", fallback="[]")
                )
                if len(value) == 2
            }
        except (TypeError, ValueError, IndexError):
            self.saved_folder_mode = "all"
            self.saved_folder_keys = set()

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Outlook folders to include"))

        folder_actions = QHBoxLayout()
        self.refresh_folders_button = QPushButton("Refresh Outlook folders")
        self.refresh_folders_button.clicked.connect(self._refresh_folders)
        folder_actions.addWidget(self.refresh_folders_button)
        self.select_all_button = QPushButton("Select all")
        self.select_all_button.clicked.connect(lambda: self._set_all_folders(True))
        folder_actions.addWidget(self.select_all_button)
        self.select_none_button = QPushButton("Select none")
        self.select_none_button.clicked.connect(lambda: self._set_all_folders(False))
        folder_actions.addWidget(self.select_none_button)
        folder_actions.addStretch(1)
        layout.addLayout(folder_actions)

        self.folder_tree = QTreeWidget()
        self.folder_tree.setHeaderHidden(True)
        self.folder_tree.setUniformRowHeights(True)
        layout.addWidget(self.folder_tree, 1)
        self.outlook_status = QLabel("Loading Outlook folders...")
        self.outlook_status.setWordWrap(True)
        layout.addWidget(self.outlook_status)

        layout.addWidget(QLabel("Import settings"))
        settings_row = QHBoxLayout()
        settings_row.addWidget(QLabel("Days back (0 = all):"))
        self.days_back_spin = QSpinBox()
        self.days_back_spin.setRange(0, 9999)
        self.days_back_spin.setValue(self.config.getint("ScanSettings", "max_days_back", fallback=0))
        settings_row.addWidget(self.days_back_spin)

        settings_row.addWidget(QLabel("Max emails (0 = unlimited):"))
        self.max_emails_spin = QSpinBox()
        self.max_emails_spin.setRange(0, 9_999_999)
        self.max_emails_spin.setValue(
            self.config.getint("ScanSettings", "max_emails_per_sync", fallback=0)
        )
        settings_row.addWidget(self.max_emails_spin)

        settings_row.addWidget(QLabel("Folder workers:"))
        self.workers_spin = QSpinBox()
        self.workers_spin.setRange(1, 16)
        self.workers_spin.setValue(
            self.config.getint("ScanSettings", "max_worker_threads", fallback=4)
        )
        settings_row.addWidget(self.workers_spin)
        layout.addLayout(settings_row)
        layout.addWidget(QLabel(
            "Attachment text extraction remains enabled. Configured system folders are excluded."
        ))

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        self.open_search_button = QPushButton("Save Settings")
        self.open_search_button.setDefault(True)
        self.open_search_button.clicked.connect(self._save_and_close)
        buttons.addWidget(self.open_search_button)
        self.exit_button = QPushButton("Exit")
        self.exit_button.clicked.connect(self.reject)
        buttons.addWidget(self.exit_button)
        layout.addLayout(buttons)

        self._refresh_folders()

    def _folder_key(self, folder: Any, store_id: str) -> tuple[str, str]:
        return store_id, str(getattr(folder, "EntryID", "") or "")

    def _add_folder(self, parent: QTreeWidgetItem | None, folder: Any, store_id: str) -> None:
        name = str(getattr(folder, "Name", "Outlook folder"))
        if name.casefold() in self.skipped_folder_names:
            return
        item = QTreeWidgetItem([name])
        item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsAutoTristate)
        key = self._folder_key(folder, store_id)
        item.setData(0, Qt.ItemDataRole.UserRole, key)
        if parent is None:
            self.folder_tree.addTopLevelItem(item)
        else:
            parent.addChild(item)

        is_checked = self.saved_folder_mode != "selected" or key in self.saved_folder_keys
        item.setCheckState(
            0,
            Qt.CheckState.Checked if is_checked else Qt.CheckState.Unchecked,
        )
        self.folder_items.append((item, key))

        try:
            children = folder.Folders
            for index in range(1, children.Count + 1):
                self._add_folder(item, children.Item(index), store_id)
        except Exception:
            pass

    def _refresh_folders(self) -> None:
        self.folder_tree.clear()
        self.folder_items.clear()
        self.folder_tree_loaded = False
        self.outlook_status.setText("Reading Outlook folder list...")
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            stores = namespace.Stores
            for index in range(1, stores.Count + 1):
                store = stores.Item(index)
                root = store.GetRootFolder()
                store_id = str(getattr(store, "StoreID", "") or getattr(root, "StoreID", "") or "")
                self._add_folder(None, root, store_id)
            self.folder_tree_loaded = True
            self.outlook_status.setText(
                f"{len(self.folder_items):,} eligible folders found. All are selected by default."
            )
            self.folder_tree.expandToDepth(1)
        except Exception as error:
            self.outlook_status.setText(f"Could not read Outlook folders: {error}")
        finally:
            pythoncom.CoUninitialize()

    def _set_all_folders(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        self.folder_tree.blockSignals(True)
        for item, _ in self.folder_items:
            item.setCheckState(0, state)
        self.folder_tree.blockSignals(False)

    def _save_settings(self) -> bool:
        self.config.set("ScanSettings", "max_days_back", str(self.days_back_spin.value()))
        self.config.set("ScanSettings", "max_emails_per_sync", str(self.max_emails_spin.value()))
        self.config.set("ScanSettings", "max_worker_threads", str(self.workers_spin.value()))
        self.config.set("ScanSettings", "skip_attachment_extraction", "false")

        if self.folder_tree_loaded:
            selected_keys = [
                list(key)
                for item, key in self.folder_items
                if item.checkState(0) == Qt.CheckState.Checked and all(key)
            ]
            if not selected_keys:
                QMessageBox.warning(self, "No folders selected", "Select at least one Outlook folder.")
                return False
            if len(selected_keys) == len(self.folder_items):
                self.config.set("FolderSelection", "mode", "all")
                self.config.set("FolderSelection", "selected_folders", "[]")
            else:
                self.config.set("FolderSelection", "mode", "selected")
                self.config.set(
                    "FolderSelection", "selected_folders", json.dumps(selected_keys)
                )

        self.config.set("App", "first_run_complete", "true")
        save_config(self.config)
        return True

    def _save_and_close(self) -> None:
        if not self._save_settings():
            return
        self.accept()


def main() -> None:
    app = QApplication(sys.argv)
    app.setFont(QFont("Segoe UI", 9))
    window = SettingsWindow()
    window.exec()


if __name__ == "__main__":
    main()
