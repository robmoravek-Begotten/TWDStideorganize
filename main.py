import sys
import os
import json
import shutil
import urllib.request
from datetime import datetime
from PyQt6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QPushButton,
    QLabel, QInputDialog, QFileDialog, QComboBox, QMessageBox,
    QListWidget, QListWidgetItem, QMenu, QDialog, QFrame
)
from PyQt6.QtCore import Qt, QSize, QTimer
from PyQt6.QtGui import QFont, QColor, QBrush, QPixmap, QCursor, QAction
import xlsxwriter

APP_DIR = getattr(sys, '_MEIPASS', os.path.abspath(os.path.dirname(__file__)))
TRANSLATION_FILE = os.path.join(APP_DIR, "translations.json")
BACKUP_DIR = os.path.join(APP_DIR, "backups")
LOGO_PATH = os.path.join(APP_DIR, "logo_twds.png")
LOGO_URL = "https://twds.wiki/uploads/images/gallery/2023-02/twdslogo.png"
SETTINGS_FILE = os.path.join(APP_DIR, "level_manager_settings.json")
MIN_COLUMNS = 3
MAX_COLUMNS = 9
MAX_BACKUPS = 20

def ensure_logo():
    if not os.path.exists(LOGO_PATH):
        try:
            urllib.request.urlretrieve(LOGO_URL, LOGO_PATH)
        except Exception:
            pass

def load_translations(lang="cz"):
    if not os.path.exists(TRANSLATION_FILE):
        return {}
    with open(TRANSLATION_FILE, encoding="utf-8") as f:
        all_trans = json.load(f)
    return all_trans.get(lang, {})

def rating_color(rating):
    scale = (5 - rating) / 4
    r = int(60 + (255-60)*(1-scale))
    g = int(230*scale + 30*(1-scale))
    b = int(70*scale + 40*(1-scale))
    return QColor(r, g, b)

class RatingDialog(QDialog):
    def __init__(self, player_name, current_rating, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Hodnocení / Kvalita hráče")
        self.selected = None
        self.setStyleSheet("background: #23272e; color: #fff;")
        vbox = QVBoxLayout(self)
        vbox.addWidget(QLabel(f"Nastavit hodnocení/kvalitu pro: {player_name}", self))
        hbox = QHBoxLayout()
        for i in range(1, 6):
            btn = QPushButton(str(i))
            btn.setFixedSize(70, 70)
            btn.setStyleSheet(
                f"font-size:32px; font-weight:bold; border-radius:18px; margin:8px;"
                + ("background:#fa5252;" if i == current_rating else "background:#444;")
            )
            btn.clicked.connect(lambda checked, val=i: self.set_rating(val))
            hbox.addWidget(btn)
        vbox.addLayout(hbox)
    def set_rating(self, val):
        self.selected = val
        self.accept()

class PlayerItem(QListWidgetItem):
    def __init__(self, name, rating=3):
        super().__init__()
        self.setData(Qt.ItemDataRole.UserRole, {"name": name, "rating": rating})
        self.update_text()
    def update_text(self):
        d = self.data(Qt.ItemDataRole.UserRole)
        color = rating_color(d["rating"])
        font = QFont("Arial Unicode MS, Segoe UI", 15, QFont.Weight.Bold)
        self.setFont(font)
        self.setText(f"{d['name']}   {d['rating']}")
        self.setForeground(QBrush(color))
    @property
    def name(self):
        return self.data(Qt.ItemDataRole.UserRole)["name"]
    @property
    def rating(self):
        return self.data(Qt.ItemDataRole.UserRole)["rating"]
    @rating.setter
    def rating(self, value):
        d = self.data(Qt.ItemDataRole.UserRole)
        d["rating"] = value
        self.setData(Qt.ItemDataRole.UserRole, d)
        self.update_text()
    @name.setter
    def name(self, value):
        d = self.data(Qt.ItemDataRole.UserRole)
        d["name"] = value
        self.setData(Qt.ItemDataRole.UserRole, d)
        self.update_text()

class PlayerListWidget(QListWidget):
    def __init__(self, level_idx, main_window=None, parent=None):
        super().__init__(parent)
        self.level_idx = level_idx
        self.main_window = main_window
        self.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.setAcceptDrops(True)
        self.setDragEnabled(True)
        self.setDropIndicatorShown(True)
        self.setDragDropMode(QListWidget.DragDropMode.DragDrop)
        self.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.setFont(QFont("Arial Unicode MS, Segoe UI", 15, QFont.Weight.Bold))
        self.setStyleSheet("""
            QListWidget { background: #23272e; color: #eee; font-size: 15px; border-radius: 8px;}
            QListWidget::item:selected { background: #42495a; color: #fa5252;}
        """)
    def dragEnterEvent(self, event): event.acceptProposedAction()
    def dragMoveEvent(self, event): event.acceptProposedAction()
    def dropEvent(self, event):
        source_widget = event.source()
        if source_widget is not self:
            selected_items = [source_widget.item(i) for i in range(source_widget.count()) if source_widget.item(i).isSelected()]
            current_names = set(self.get_players_name_set())
            for item in selected_items:
                player = item.data(Qt.ItemDataRole.UserRole)
                if player["name"] not in current_names:
                    self.add_player(player["name"], player["rating"])
                    current_names.add(player["name"])
            for item in selected_items:
                source_widget.takeItem(source_widget.row(item))
        else:
            super().dropEvent(event)
        self.update_row_colors()
        if self.main_window:
            self.main_window.sync_players_from_widgets()
            self.main_window.update_columns_combobox()
    def get_players_name_set(self):
        return [self.item(i).data(Qt.ItemDataRole.UserRole)["name"] for i in range(self.count())]
    def update_row_colors(self):
        for i in range(self.count()):
            item = self.item(i)
            bg_col = QColor("#2b2f35") if i % 2 == 0 else QColor("#23272e")
            item.setBackground(QBrush(bg_col))
    def add_player(self, name, rating=3):
        item = PlayerItem(name, rating)
        self.addItem(item)
        self.update_row_colors()
    def set_players(self, players):
        self.clear()
        for pl in players:
            self.add_player(pl["name"], pl.get("rating", 3))
        self.update_row_colors()
    def get_players(self):
        out = []
        for i in range(self.count()):
            item = self.item(i)
            d = item.data(Qt.ItemDataRole.UserRole)
            out.append({"name": d["name"], "rating": d["rating"]})
        return out

class LevelColumn(QWidget):
    def __init__(self, level_idx, col_name, parent, translations):
        super().__init__()
        self.level_idx = level_idx
        self.parent = parent
        self.translations = translations
        self.setMinimumWidth(220)
        self.layout = QVBoxLayout(self)
        self.layout.setContentsMargins(8, 8, 8, 8)
        self.label = QLabel(col_name)
        self.label.setFont(QFont("Segoe UI", 17, QFont.Weight.Bold))
        self.label.setStyleSheet("color: #fff; margin-bottom: 2px; letter-spacing:1px;")
        self.label.setCursor(Qt.CursorShape.IBeamCursor)
        self.label.mouseDoubleClickEvent = self.rename_column
        self.layout.addWidget(self.label)
        self.sort_box = QComboBox()
        self.sort_box.setFont(QFont("Segoe UI", 13))
        self.sort_box.addItems([translations.get("sort_by_name", "Name"), translations.get("sort_by_activity", "Rating")])
        self.sort_box.currentIndexChanged.connect(self.sort_players)
        self.layout.addWidget(self.sort_box)
        self.player_list = PlayerListWidget(level_idx, main_window=parent)
        self.layout.addWidget(self.player_list)
    def rename_column(self, event):
        new, ok = QInputDialog.getText(self, self.translations.get("rename", "Rename"), self.translations.get("rename", "Rename"))
        if ok and new:
            self.label.setText(new)
            self.parent.col_names[self.level_idx] = new
            self.parent.save_and_backup()
    def set_players(self, players):
        self.player_list.set_players(players)
        self.sort_players()
    def get_players(self):
        return self.player_list.get_players()
    def sort_players(self):
        players = self.get_players()
        if self.sort_box.currentIndex() == 0:
            arr = sorted(players, key=lambda x: x["name"].lower())
        else:
            arr = sorted(players, key=lambda x: x["rating"])
        self.player_list.set_players(arr)

class MainWindow(QWidget):
    def generate_hell_names(self, count):
        start = 8
        return [f"HELL {start - i}" for i in range(count)]

    def __init__(self):
        super().__init__()
        ensure_logo()
        self.lang = "cz"
        self.translations = load_translations(self.lang)
        self.players_by_level = [[] for _ in range(MAX_COLUMNS)]
        self.col_names = []

        self.setWindowTitle("HELL Manager")
        self.setMinimumSize(1300, 740)
        self.setStyleSheet("background: #181a1e; color: #eee;")
        self.layout = QVBoxLayout(self)
        self.topbar = QHBoxLayout()
        self.layout.addLayout(self.topbar)

        self.logo_label = QLabel()
        if os.path.exists(LOGO_PATH):
            pix = QPixmap(LOGO_PATH)
            self.logo_label.setPixmap(pix.scaledToHeight(72, Qt.TransformationMode.SmoothTransformation))
        self.logo_label.setContentsMargins(0, 6, 28, 6)
        self.topbar.addWidget(self.logo_label, 0, Qt.AlignmentFlag.AlignVCenter)

        self.btn_add = QPushButton(self.translations.get("add_names", "Přidat hráče"))
        self.btn_add.setFont(QFont("Segoe UI", 18, QFont.Weight.Bold))
        self.btn_add.setMinimumWidth(200)
        self.btn_add.setFixedHeight(56)
        self.btn_add.setStyleSheet("background:#434b5a;color:#fff;border-radius:12px;")
        self.btn_add.clicked.connect(self.add_names)
        self.topbar.addWidget(self.btn_add)
        self.topbar.addSpacing(1)

        self.btn_export = QPushButton("Export XLSX")
        self.btn_export.setFont(QFont("Segoe UI", 18, QFont.Weight.Bold))
        self.btn_export.setFixedSize(160, 56)
        self.btn_export.setStyleSheet("background:#f4b006;color:#232323;border-radius:12px;")
        self.btn_export.clicked.connect(self.export_xlsx)
        self.topbar.addWidget(self.btn_export)
        self.topbar.addSpacing(1)

        self.btn_backup = QPushButton(self.translations.get("backup", "Záloha"))
        self.btn_backup.setFont(QFont("Segoe UI", 18, QFont.Weight.Bold))
        self.btn_backup.setFixedSize(130, 56)
        self.btn_backup.setStyleSheet("background:#d37434;color:#fff;border-radius:12px;")
        self.btn_backup.clicked.connect(self.backup_manual)
        self.topbar.addWidget(self.btn_backup)
        self.topbar.addSpacing(1)

        self.btn_help = QPushButton(self.translations.get("help_btn", "Nápověda"))
        self.btn_help.setFont(QFont("Segoe UI", 18, QFont.Weight.Bold))
        self.btn_help.setFixedSize(130, 56)
        self.btn_help.setStyleSheet("background:#7d4ac8;color:#fff;border-radius:12px;")
        self.btn_help.clicked.connect(self.show_help)
        self.topbar.addWidget(self.btn_help)
        self.topbar.addSpacing(20)

        self.topbar_label_columns = QLabel(self.translations.get("columns_label", "Počet HELL:"))
        self.topbar_label_columns.setFont(QFont("Segoe UI", 14))
        self.topbar.addWidget(self.topbar_label_columns)
        self.topbar.addSpacing(5)

        self.cb_columns = QComboBox()
        self.cb_columns.setFont(QFont("Segoe UI", 14, QFont.Weight.Bold))
        self.cb_columns.setFixedHeight(28)
        self.cb_columns.setMinimumWidth(70)
        self.cb_columns.setStyleSheet("QComboBox { font-size:14px; background:#444; color:#fff; border-radius:8px; padding:3px;}")
        for n in range(MIN_COLUMNS, MAX_COLUMNS + 1):
            self.cb_columns.addItem(str(n))
        self.cb_columns.currentIndexChanged.connect(self.change_columns)
        self.topbar.addWidget(self.cb_columns)
        self.topbar.addSpacing(20)

        self.topbar_label_lang = QLabel(self.translations.get("lang", "Jazyk:"))
        self.topbar_label_lang.setFont(QFont("Segoe UI", 14))
        self.topbar.addWidget(self.topbar_label_lang)
        self.topbar.addSpacing(5)

        self.cb_lang = QComboBox()
        self.cb_lang.setFont(QFont("Segoe UI", 14))
        self.cb_lang.setFixedHeight(28)
        self.cb_lang.setMinimumWidth(70)
        self.cb_lang.addItems(["cz", "en", "pt"])
        self.cb_lang.currentTextChanged.connect(self.set_lang)
        self.topbar.addWidget(self.cb_lang)

        self.topbar.addStretch()

        self.cols_widget = QHBoxLayout()
        self.layout.addLayout(self.cols_widget)

        self.load_settings()

        idx = self.col_count - MIN_COLUMNS
        if idx < 0:
            idx = 0
        self.cb_columns.setCurrentIndex(idx)
        self.cb_lang.setCurrentText(self.lang)

        self.setup_columns()

        self.installEventFilter(self)
        QTimer.singleShot(100, self.adjust_window_width)

    def adjust_window_width(self):
        width = self.topbar.sizeHint().width() + 100
        if width < 1300:
            width = 1300
        self.resize(width, self.height())

    def sync_players_from_widgets(self):
        if not hasattr(self, "columns"):
            return
        for i, col in enumerate(self.columns):
            self.players_by_level[i] = col.get_players()

    def update_columns_combobox(self):
        current_val = getattr(self, "col_count", MIN_COLUMNS)
        if not hasattr(self, "cb_columns"):
            return
        self.cb_columns.blockSignals(True)
        self.cb_columns.clear()
        for n in range(MIN_COLUMNS, MAX_COLUMNS + 1):
            self.cb_columns.addItem(str(n))
        idx = current_val - MIN_COLUMNS
        if idx < 0:
            idx = 0
        self.cb_columns.setCurrentIndex(idx)
        self.cb_columns.blockSignals(False)

    def closeEvent(self, event):
        self.sync_players_from_widgets()
        self.save_and_backup()
        event.accept()

    def save_and_backup(self):
        self.save_settings()
        self.backup_auto()

    def setup_columns(self):
        for i in reversed(range(self.cols_widget.count())):
            w = self.cols_widget.itemAt(i).widget()
            if w:
                w.deleteLater()
        self.columns = []
        for i in range(self.col_count):
            col = LevelColumn(i, self.col_names[i], self, self.translations)
            col.player_list.itemDoubleClicked.connect(lambda item, c=col: self.edit_rating(item, c))
            col.player_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            col.player_list.customContextMenuRequested.connect(lambda pos, c=col: self.player_context_menu(pos, c))
            self.columns.append(col)
            self.cols_widget.addWidget(col)
            if i < self.col_count - 1:
                line = QFrame()
                line.setFrameShape(QFrame.Shape.VLine)
                line.setFrameShadow(QFrame.Shadow.Sunken)
                line.setStyleSheet("color: #666666;")
                self.cols_widget.addWidget(line)
        self.refresh_all()

    def refresh_all(self):
        if not hasattr(self, "columns"):
            return
        for i, col in enumerate(self.columns):
            col.set_players(self.players_by_level[i])
            col.label.setText(self.col_names[i])
        self.update_columns_combobox()

    def add_names(self):
        text, ok = QInputDialog.getMultiLineText(self, self.translations.get("add_names", "Přidat hráče"), self.translations.get("add_names", "Přidat hráče"))
        if ok and text:
            names = [n.strip() for n in text.replace("\r\n", "\n").replace("\r", "\n").split("\n") if n.strip()]
            for name in names:
                self.players_by_level[0].append({"name": name, "rating": 3})
            self.refresh_all()
            self.save_and_backup()

    def edit_rating(self, item, column):
        if not isinstance(item, PlayerItem):
            return
        dlg = RatingDialog(item.name, item.rating, self)
        if dlg.exec():
            if dlg.selected is not None:
                item.rating = dlg.selected
                item.update_text()
                self.sync_players_from_widgets()
                self.save_and_backup()
                column.player_list.update_row_colors()
                self.refresh_all()

    def player_context_menu(self, pos, column):
        menu = QMenu()
        sel = column.player_list.selectedItems()
        if not sel:
            return
        move_menu = menu.addMenu(self.translations.get("move", "Přesunout do"))
        for idx, col in enumerate(self.columns):
            if idx == column.level_idx:
                continue
            act = QAction(self.col_names[idx], self)
            act.triggered.connect(lambda checked, idx=idx: self.move_selected_players(column, idx))
            move_menu.addAction(act)
        del_act = QAction(self.translations.get("delete", "Smazat"), self)
        del_act.triggered.connect(lambda: self.delete_selected_players(column))
        menu.addAction(del_act)
        menu.exec(QCursor.pos())

    def move_selected_players(self, src_col, dest_col_idx):
        dest_col = self.columns[dest_col_idx]
        sel = src_col.player_list.selectedItems()
        items = [item for item in sel if isinstance(item, PlayerItem)]
        for item in items:
            dest_col.player_list.add_player(item.name, item.rating)
        for item in reversed(items):
            src_col.player_list.takeItem(src_col.player_list.row(item))
        self.sync_players_from_widgets()
        self.save_and_backup()
        self.refresh_all()

    def delete_selected_players(self, column):
        sel = column.player_list.selectedItems()
        items = [item for item in sel if isinstance(item, PlayerItem)]
        for item in reversed(items):
            column.player_list.takeItem(column.player_list.row(item))
        self.sync_players_from_widgets()
        self.save_and_backup()
        self.refresh_all()

    def change_columns(self, idx):
        val_text = self.cb_columns.currentText()
        if not val_text or not val_text.isdigit():
            return
        val = int(val_text)
        for i in range(val, MAX_COLUMNS):
            if self.players_by_level[i]:
                lvl_name = self.col_names[i]
                msg = self.translations.get("cannot_reduce_levels",
                    "Ve sloupci {lvl} jsou hráči, nelze snížit počet HELL pod {lvl}!\nNejdřív odeber hráče z vyšších sloupců.")
                QMessageBox.warning(self, "Warning", msg.format(lvl=lvl_name))
                self.update_columns_combobox()
                return
        self.col_count = val
        self.col_names = self.generate_hell_names(self.col_count)
        self.setup_columns()
        self.save_and_backup()
        self.update_columns_combobox()

    def set_lang(self, lang):
        self.lang = lang
        self.translations = load_translations(lang)
        self.btn_add.setText(self.translations.get("add_names", "Přidat hráče"))
        self.btn_backup.setText(self.translations.get("backup", "Záloha"))
        self.btn_help.setText(self.translations.get("help_btn", "Nápověda"))
        self.topbar_label_columns.setText(self.translations.get("columns_label", "Počet HELL:"))
        self.topbar_label_lang.setText(self.translations.get("lang", "Jazyk:"))
        if hasattr(self, "columns"):
            for col in self.columns:
                col.sort_box.clear()
                col.sort_box.addItems([self.translations.get("sort_by_name", "Dle jména"), self.translations.get("sort_by_activity", "Dle aktivity")])
                col.label.setText(self.col_names[col.level_idx])
        self.refresh_all()
        self.save_settings()

    def show_help(self):
        help_text = self.translations.get("help", "Help text is missing.")
        QMessageBox.information(self, "Help", help_text)

    def save_settings(self):
        self.sync_players_from_widgets()
        data = {
            "col_count": self.col_count,
            "col_names": self.col_names,
            "data": self.players_by_level,
            "lang": self.lang,
        }
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    def load_settings(self):
        if os.path.exists(SETTINGS_FILE):
            try:
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                self.col_count = data.get("col_count", MIN_COLUMNS)
                self.col_names = data.get("col_names", self.generate_hell_names(self.col_count))
                raw_data = data.get("data", [[] for _ in range(self.col_count)])
                self.players_by_level = [[] for _ in range(MAX_COLUMNS)]
                for i in range(min(len(raw_data), MAX_COLUMNS)):
                    self.players_by_level[i] = raw_data[i]
                self.lang = data.get("lang", "cz")
                self.translations = load_translations(self.lang)
            except Exception as e:
                print("Load error:", e)
        else:
            self.col_count = MIN_COLUMNS
            self.col_names = self.generate_hell_names(self.col_count)
            self.players_by_level = [[] for _ in range(MAX_COLUMNS)]

    def backup_manual(self):
        fname, _ = QFileDialog.getSaveFileName(self, self.translations.get("backup", "Záloha"), "", "JSON (*.json)")
        if fname:
            self.save_settings()
            shutil.copy(SETTINGS_FILE, fname)
            QMessageBox.information(self, "Backup", "Záloha vytvořena.")

    def backup_auto(self):
        os.makedirs(BACKUP_DIR, exist_ok=True)
        now = datetime.now().strftime("%Y%m%d_%H%M%S")
        fname = os.path.join(BACKUP_DIR, f"settings_{now}.json")
        try:
            shutil.copy(SETTINGS_FILE, fname)
            all_bk = sorted([f for f in os.listdir(BACKUP_DIR) if f.startswith("settings_") and f.endswith(".json")])
            if len(all_bk) > MAX_BACKUPS:
                for f in all_bk[:-MAX_BACKUPS]:
                    os.remove(os.path.join(BACKUP_DIR, f))
        except Exception as e:
            print("Backup error:", e)

    def export_xlsx(self):
        fname, _ = QFileDialog.getSaveFileName(self, "Export XLSX", "", "Excel Files (*.xlsx)")
        if fname:
            workbook = xlsxwriter.Workbook(fname)
            worksheet = workbook.add_worksheet("HELL Export")
            bold = workbook.add_format({'bold': True, 'font_color': 'black', 'font_size': 14, 'align': 'center'})
            cell = workbook.add_format({'font_name': 'Arial Unicode MS', 'font_size': 12})
            for col_idx, col in enumerate(self.columns):
                worksheet.write(0, col_idx, col.label.text(), bold)
            max_rows = max([col.player_list.count() for col in self.columns]) if self.columns else 0
            for col_idx, col in enumerate(self.columns):
                for row_idx in range(col.player_list.count()):
                    item = col.player_list.item(row_idx)
                    name = item.data(Qt.ItemDataRole.UserRole)["name"]
                    rating = item.data(Qt.ItemDataRole.UserRole)["rating"]
                    worksheet.write(row_idx+1, col_idx, f"{name} ({rating})", cell)
            for col_idx in range(len(self.columns)):
                worksheet.set_column(col_idx, col_idx, 22)
            workbook.close()
            QMessageBox.information(self, "Export", "Export do XLSX dokončen!")

def main():
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
