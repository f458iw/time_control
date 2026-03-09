"""
工数入力ファイル（xlsm）からExcelシートを読み込み、
月単位のカレンダー形式で日別の工数合計を視覚的に表示するGUIアプリケーション。
タスク内容の初回/変更/手戻の内訳も確認可能。PySide6を使用。
【EXE化用リリース版】
"""

import sys
import os
import datetime as dt
from dataclasses import dataclass
from typing import Dict, List

import calendar
import openpyxl

from PySide6.QtCore import Qt, QDate, QObject, Signal, QThread, QSettings
from PySide6.QtGui import QColor, QBrush
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QTableWidget, QTableWidgetItem,
    QLabel, QComboBox, QPushButton, QFileDialog, QLineEdit,
    QProgressDialog, QMessageBox, QHeaderView
)


def get_app_data_dir() -> str:
    """EXE/スクリプト両対応のアプリデータディレクトリを取得"""
    if getattr(sys, 'frozen', False):
        # PyInstallerでEXE化されている場合
        base = os.path.dirname(sys.executable)
    else:
        # スクリプト実行時
        base = os.path.dirname(os.path.abspath(__file__))
    
    app_dir = os.path.join(base, 'app_data')
    os.makedirs(app_dir, exist_ok=True)
    return app_dir


# ======================
# MonthGrid（統合カレンダー）
# ======================
class MonthGrid(QTableWidget):
    """月のカレンダー表（7列×6行）に日別合計工数を表示する（端日も表示）"""
    dateSelected = Signal(QDate)  # セルクリックで日付を通知

    def __init__(self, parent=None):
        super().__init__(6, 7, parent)
        self.day_total: Dict[dt.date, float] = {}
        self._current_year: int | None = None
        self._current_month: int | None = None

        # 見た目設定
        self.setHorizontalHeaderLabels(["月", "火", "水", "木", "金", "土", "日"])
        self.verticalHeader().setVisible(False)
        # 各列を均等に広げる（最後の列だけ伸ばす設定は削除）
        self.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.horizontalHeader().setDefaultSectionSize(90)
        self.setEditTriggers(QTableWidget.NoEditTriggers)
        self.setSelectionMode(QTableWidget.SingleSelection)
        self.setSelectionBehavior(QTableWidget.SelectItems)

        # クリックで日付を返す
        self.cellClicked.connect(self._on_cell_clicked)

        # セル内に date を保持するためのマップ
        self._cell_date = [[None for _ in range(7)] for _ in range(6)]

    def set_day_total(self, day_total: dict):
        self.day_total = day_total or {}
        if self._current_year and self._current_month:
            self.render_month(self._current_year, self._current_month)

    def render_month(self, year: int, month: int):
        """指定年月を描画（端日も表示）"""
        self._current_year, self._current_month = year, month

        self.clearContents()
        self._cell_date = [[None for _ in range(7)] for _ in range(6)]

        cal = calendar.Calendar(firstweekday=0)  # 0=月曜開始
        weeks = cal.monthdatescalendar(year, month)  # 週ごとのdate配列（4〜6週）

        # 必ず6週に揃える：端日も常に埋めるため、最後の週の+7日で増やす
        while len(weeks) < 6:
            last = weeks[-1]
            next_week = [d + dt.timedelta(days=7) for d in last]
            weeks.append(next_week)

        for r in range(6):
            for c in range(7):
                d: dt.date = weeks[r][c]
                qd = QDate(d.year, d.month, d.day)
                self._cell_date[r][c] = qd

                in_month = (d.month == month)
                tot = float(self.day_total.get(d, 0.0))

                # 0のときは時間表示しない（"0.0h" を出さない）
                text = f"{d.day}\n{tot:.1f}h" if tot > 0 else f"{d.day}\n"
                item = QTableWidgetItem(text)
                item.setTextAlignment(Qt.AlignLeft | Qt.AlignTop)

                # 端日は文字を薄灰色（工数色は付ける方針）
                if not in_month:
                    item.setForeground(QBrush(QColor("#999999")))

                # 土日ベース色（任意）→ 工数色があれば後で上書き
                if c == 5:
                    item.setBackground(QColor("#f2f2ff"))  # 土
                elif c == 6:
                    item.setBackground(QColor("#fff2f2"))  # 日

                # 工数に応じた色付け（★端日でも色付けする）
                if tot >= 8.0:
                    item.setBackground(QColor("#ffb3b3"))
                elif tot >= 4.0:
                    item.setBackground(QColor("#ffe0b3"))
                elif tot > 0:
                    item.setBackground(QColor("#d6f5d6"))

                # ツールチップ
                if tot > 0:
                    item.setToolTip(f"{d.isoformat()} 合計 {tot:.1f} h")
                else:
                    item.setToolTip(d.isoformat())

                self.setItem(r, c, item)

    def highlight_date(self, qdate: QDate):
        """指定日を選択状態にする（見た目同期用）"""
        for r in range(6):
            for c in range(7):
                if self._cell_date[r][c] == qdate:
                    self.setCurrentCell(r, c)
                    return

    def _on_cell_clicked(self, row: int, col: int):
        qd = self._cell_date[row][col]
        if qd is not None:
            self.dateSelected.emit(qd)


# ======================
# データ構造
# ======================
@dataclass
class RowEntry:
    task_no: str
    ident_no: str
    init: float
    change: float
    rework: float

    @property
    def total(self) -> float:
        return self.init + self.change + self.rework


def excel_serial_to_date(serial: float) -> dt.date:
    base = dt.date(1899, 12, 30)
    return base + dt.timedelta(days=int(serial))


def safe_float(v) -> float:
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0


# ======================
# 読み取りロジック（あなたの現行版）
# ======================
def load_timesheet(xlsm_path: str, sheet_mode: str):
    wb_v = openpyxl.load_workbook(xlsm_path, keep_vba=True, data_only=True)
    wb_f = openpyxl.load_workbook(xlsm_path, keep_vba=True, data_only=False)

    def get_sheets(wb):
        if sheet_mode == "両方":
            return [wb[s] for s in ("任意A", "任意B") if s in wb.sheetnames]
        else:
            return [wb[sheet_mode]] if sheet_mode in wb.sheetnames else []

    sheets_v = get_sheets(wb_v)
    sheets_f = get_sheets(wb_f)

    day_total = {}
    day_rows = {}

    for ws_v, ws_f in zip(sheets_v, sheets_f):

        subhdr_row = None
        for r in range(1, 40):
            vals = [ws_f.cell(r, c).value for c in range(1, min(ws_f.max_column, 400) + 1)]
            if vals.count("初回") >= 5 and vals.count("変更") >= 5 and vals.count("手戻") >= 5:
                subhdr_row = r
                break
        if subhdr_row is None:
            continue

        date_row = subhdr_row - 1

        start_col0 = None
        max_c = min(ws_f.max_column, 400)
        for c in range(1, max_c - 2):
            if (ws_f.cell(subhdr_row, c).value == "初回" and
                ws_f.cell(subhdr_row, c + 1).value == "変更" and
                ws_f.cell(subhdr_row, c + 2).value == "手戻"):
                start_col0 = c
                break
        if start_col0 is None:
            continue

        first_v = ws_v.cell(date_row, start_col0).value
        first_f = ws_f.cell(date_row, start_col0).value

        if isinstance(first_v, (int, float)):
            d0 = excel_serial_to_date(first_v)
        elif isinstance(first_v, (dt.datetime, dt.date)):
            d0 = first_v.date() if isinstance(first_v, dt.datetime) else first_v
        elif isinstance(first_f, (int, float)):
            d0 = excel_serial_to_date(first_f)
        elif isinstance(first_f, (dt.datetime, dt.date)):
            d0 = first_f.date() if isinstance(first_f, dt.datetime) else first_f
        else:
            continue

        date_col_starts = []
        i = 0
        while True:
            col = start_col0 + 3 * i
            if col + 2 > max_c:
                break
            if not (ws_f.cell(subhdr_row, col).value == "初回" and
                    ws_f.cell(subhdr_row, col + 1).value == "変更" and
                    ws_f.cell(subhdr_row, col + 2).value == "手戻"):
                break
            date_col_starts.append((d0 + dt.timedelta(days=i), col))
            i += 1

        if not date_col_starts:
            continue

        data_start = subhdr_row + 1
        for r in range(subhdr_row + 1, subhdr_row + 80):
            if ws_v.cell(r, 2).value is not None:
                data_start = r
                break

        blank_streak = 0
        for r in range(data_start, ws_v.max_row + 1):
            task = ws_v.cell(r, 2).value
            ident = ws_v.cell(r, 7).value

            if task is None and ident is None:
                blank_streak += 1
                if blank_streak >= 50:
                    break
                continue
            blank_streak = 0

            task_no = "" if task is None else str(task).strip()
            ident_no = "" if ident is None else str(ident).strip()

            for d, col in date_col_starts:
                init_v = safe_float(ws_v.cell(r, col).value)
                chg_v  = safe_float(ws_v.cell(r, col + 1).value)
                rew_v  = safe_float(ws_v.cell(r, col + 2).value)
                tot = init_v + chg_v + rew_v
                if tot == 0.0:
                    continue

                day_total[d] = day_total.get(d, 0.0) + tot
                day_rows.setdefault(d, []).append(RowEntry(task_no, ident_no, init_v, chg_v, rew_v))

    return day_total, day_rows


class LoadWorker(QObject):
    finished = Signal(object, object)   # dict を object として渡す
    error = Signal(str)

    def __init__(self, path: str, mode: str):
        super().__init__()
        self.path = path
        self.mode = mode

    def run(self):
        try:
            day_total, day_rows = load_timesheet(self.path, self.mode)
            self.finished.emit(day_total, day_rows)
        except Exception as e:
            self.error.emit(str(e))


# ======================
# GUI（統合版・EXE化対応）
# ======================
class CalendarViewer(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("工数カレンダー（表示のみ）")

        # EXE化対応：アプリデータディレクトリを使用
        app_data_dir = get_app_data_dir()
        self.settings = QSettings(app_data_dir, "TimeCalendarSettings")

        # --- 上部：ファイル選択 ---
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText("xlsm を選択してください")
        self.browse_btn = QPushButton("参照...")
        self.sheet_combo = QComboBox()
        self.sheet_combo.addItems(["任意A", "任意B", "両方"])
        self.reload_btn = QPushButton("読み込み")

        self.thread = None
        self.worker = None
        self.progress = None

        top = QHBoxLayout()
        top.addWidget(QLabel("ファイル:"))
        top.addWidget(self.path_edit, 1)
        top.addWidget(self.browse_btn)
        top.addWidget(QLabel("対象:"))
        top.addWidget(self.sheet_combo)
        top.addWidget(self.reload_btn)

        # 前回選択ファイルを復元
        last_path = self.settings.value("last_xlsm_path", "", type=str)
        if last_path and os.path.exists(last_path):
            self.path_edit.setText(last_path)

        # --- 中段：月移動バー（QCalendarWidget削除の代替） ---
        self.prev_btn = QPushButton("◀")
        self.next_btn = QPushButton("▶")
        self.month_label = QLabel("----/--")
        self.month_label.setAlignment(Qt.AlignCenter)

        month_bar = QHBoxLayout()
        month_bar.addWidget(self.prev_btn)
        month_bar.addWidget(self.month_label, 1)
        month_bar.addWidget(self.next_btn)

        # --- 統合カレンダー：MonthGridのみ ---
        self.month_grid = MonthGrid()

        # --- 下段：選択日表示＋明細 ---
        self.total_label = QLabel("選択日: -")
        self.detail = QTableWidget(0, 6)
        self.detail.setHorizontalHeaderLabels(["タスクNo", "識別No", "初回", "変更", "手戻", "合計"])
        self.detail.horizontalHeader().setStretchLastSection(True)

        # 全体レイアウト（上：カレンダー、下：明細）
        root = QVBoxLayout()
        root.addLayout(top)
        root.addLayout(month_bar)
        root.addWidget(self.month_grid, 2)
        root.addWidget(self.total_label)
        root.addWidget(self.detail, 3)
        self.setLayout(root)

        # データ
        self.day_total: Dict[dt.date, float] = {}
        self.day_rows: Dict[dt.date, List[RowEntry]] = {}

        # 表示中の年月（MonthGridのページ状態）
        today = dt.date.today()
        self.view_year = today.year
        self.view_month = today.month
        self._render_current_month()

        # イベント接続
        self.browse_btn.clicked.connect(self.browse)
        self.reload_btn.clicked.connect(self.reload)
        self.prev_btn.clicked.connect(self.on_prev_month)
        self.next_btn.clicked.connect(self.on_next_month)
        self.month_grid.dateSelected.connect(self.on_month_grid_selected)

    # ---- 月ページ制御 ----
    def _set_month_title(self, year: int, month: int):
        self.month_label.setText(f"{year}/{month:02d}")

    def _add_month(self, year: int, month: int, delta: int):
        m = month + delta
        y = year + (m - 1) // 12
        m = (m - 1) % 12 + 1
        return y, m

    def _render_current_month(self):
        self.month_grid.render_month(self.view_year, self.view_month)
        self._set_month_title(self.view_year, self.view_month)

    def on_prev_month(self):
        self.view_year, self.view_month = self._add_month(self.view_year, self.view_month, -1)
        self._render_current_month()

    def on_next_month(self):
        self.view_year, self.view_month = self._add_month(self.view_year, self.view_month, +1)
        self._render_current_month()

    # ---- ファイル選択 ----
    def browse(self):
        path, _ = QFileDialog.getOpenFileName(self, "工数入力ファイルを選択", "", "Excel Macro (*.xlsm)")
        if path:
            self.path_edit.setText(path)
            self.settings.setValue("last_xlsm_path", path)

    # ---- MonthGridクリック ----
    def on_month_grid_selected(self, qdate: QDate):
        # 端日（前月/翌月）クリックなら、その月へ自動ページ移動
        y, m = qdate.year(), qdate.month()
        if (y != self.view_year) or (m != self.view_month):
            self.view_year, self.view_month = y, m
            self._render_current_month()

        self.month_grid.highlight_date(qdate)
        self.on_date_selected(qdate)

    # ---- 読み込み ----
    def reload(self):
        path = self.path_edit.text().strip()
        if not path:
            QMessageBox.warning(self, "エラー", "ファイルを選択してください")
            return

        if not os.path.exists(path):
            QMessageBox.warning(self, "エラー", f"ファイルが見つかりません:\n{path}")
            return

        # 手入力変更も保存
        self.settings.setValue("last_xlsm_path", path)

        # 現状運用：常に両方
        mode = "両方"

        self.progress = QProgressDialog("読み込み中…（任意A＋任意B）", None, 0, 0, self)
        self.progress.setWindowTitle("工数カレンダー")
        self.progress.setWindowModality(Qt.ApplicationModal)
        self.progress.setCancelButton(None)
        self.progress.show()

        self.reload_btn.setEnabled(False)
        self.browse_btn.setEnabled(False)

        self.thread = QThread()
        self.worker = LoadWorker(path, mode)
        self.worker.moveToThread(self.thread)

        self.thread.started.connect(self.worker.run)
        self.worker.finished.connect(self.on_load_finished)
        self.worker.error.connect(self.on_load_error)

        self.worker.finished.connect(self.thread.quit)
        self.worker.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)

        self.worker.error.connect(self.thread.quit)
        self.worker.error.connect(self.worker.deleteLater)

        self.thread.start()

    def on_load_finished(self, day_total, day_rows):
        self.day_total = day_total or {}
        self.day_rows = day_rows or {}

        if self.progress:
            self.progress.close()
            self.progress = None

        self.reload_btn.setEnabled(True)
        self.browse_btn.setEnabled(True)

        # MonthGridに反映（色・表示）
        self.month_grid.set_day_total(self.day_total)
        self._render_current_month()

        # 初期選択：今日（表示月と違う場合は表示月1日）
        today = dt.date.today()
        if today.year == self.view_year and today.month == self.view_month:
            qd = QDate(today.year, today.month, today.day)
        else:
            qd = QDate(self.view_year, self.view_month, 1)

        self.month_grid.highlight_date(qd)
        self.on_date_selected(qd)

    def on_load_error(self, msg: str):
        if self.progress:
            self.progress.close()
            self.progress = None

        self.reload_btn.setEnabled(True)
        self.browse_btn.setEnabled(True)

        self.total_label.setText(f"読み込み失敗：{msg}")
        self.detail.setRowCount(0)
        QMessageBox.critical(self, "読み込みエラー", f"ファイルの読み込みに失敗しました:\n{msg}")

    # ---- 日付選択（明細更新）----
    def on_date_selected(self, qdate: QDate):
        d = dt.date(qdate.year(), qdate.month(), qdate.day())
        tot = float(self.day_total.get(d, 0.0))
        rows = self.day_rows.get(d, [])

        # 0工数の日は明細を非表示
        if tot <= 0.0 or not rows:
            self.total_label.setText(f"選択日: {d.isoformat()} / 入力なし")
            self.detail.setRowCount(0)
            return

        self.total_label.setText(f"選択日: {d.isoformat()} / 合計: {tot:.1f} h / 件数: {len(rows)}")

        self.detail.setRowCount(0)
        for entry in rows:
            r = self.detail.rowCount()
            self.detail.insertRow(r)
            self.detail.setItem(r, 0, QTableWidgetItem(entry.task_no))
            self.detail.setItem(r, 1, QTableWidgetItem(entry.ident_no))
            self.detail.setItem(r, 2, QTableWidgetItem(f"{entry.init:.1f}"))
            self.detail.setItem(r, 3, QTableWidgetItem(f"{entry.change:.1f}"))
            self.detail.setItem(r, 4, QTableWidgetItem(f"{entry.rework:.1f}"))
            self.detail.setItem(r, 5, QTableWidgetItem(f"{entry.total:.1f}"))


def main():
    """メインエントリーポイント"""
    app = QApplication(sys.argv)
    
    try:
        w = CalendarViewer()
        w.resize(1100, 650)
        w.show()
        sys.exit(app.exec())
    except Exception as e:
        print(f"エラーが発生しました: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
