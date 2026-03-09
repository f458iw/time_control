import sys
import datetime as dt
from dataclasses import dataclass
from typing import Dict, List, Tuple, Optional

from PySide6.QtCore import Qt, QDate
from PySide6.QtGui import QColor, QTextCharFormat
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QCalendarWidget, QTableWidget, QTableWidgetItem,
    QLabel, QComboBox, QPushButton, QFileDialog, QLineEdit
)
from PySide6.QtCore import QObject, Signal, QThread
from PySide6.QtWidgets import QProgressDialog

import openpyxl

import calendar
from PySide6.QtCore import Signal
from PySide6.QtWidgets import QTableWidget, QTableWidgetItem
from PySide6.QtGui import QBrush

class MonthGrid(QTableWidget):
    """月のカレンダー表（7列×最大6行）に日別合計工数を表示する"""
    dateSelected = Signal(QDate)  # セルクリックで日付を通知

    def __init__(self, parent=None):
        super().__init__(6, 7, parent)
        self.day_total = {}  # Dict[datetime.date, float]
        self._current_year = None
        self._current_month = None

        # 見た目設定
        self.setHorizontalHeaderLabels(["月", "火", "水", "木", "金", "土", "日"])
        self.verticalHeader().setVisible(False)
        self.horizontalHeader().setStretchLastSection(True)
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
        # 表示中の月があれば再描画
        if self._current_year and self._current_month:
            self.render_month(self._current_year, self._current_month)

    def render_month(self, year: int, month: int):
        """指定年月を描画"""
        self._current_year, self._current_month = year, month

        # クリア
        self.clearContents()
        self._cell_date = [[None for _ in range(7)] for _ in range(6)]

        cal = calendar.Calendar(firstweekday=0)  # 0=月曜開始
        weeks = cal.monthdatescalendar(year, month)  # 週ごとのdate配列（最大6週）

        # 表示用（必ず6行に揃える）
        while len(weeks) < 6:
            weeks.append([None]*7)

        for r in range(6):
            if weeks[r] is None or weeks[r][0] is None:
                continue
            for c in range(7):
                d = weeks[r][c]
                if d is None:
                    continue

                # 当月以外（前月/翌月）は薄く表示（任意）
                in_month = (d.month == month)

                # 合計工数
                tot = float(self.day_total.get(d, 0.0))

                # セルの表示テキスト：2行
                # 例: "25\n6.5h"
                text = f"{d.day}\n{tot:.1f}h" if tot > 0 else f"{d.day}\n"

                item = QTableWidgetItem(text)
                item.setTextAlignment(Qt.AlignLeft | Qt.AlignTop)

                # ツールチップ（任意）
                if tot > 0:
                    item.setToolTip(f"{d.isoformat()} 合計 {tot:.1f} h")
                else:
                    item.setToolTip(d.isoformat())

                # 当月外はグレー
                if not in_month:
                    item.setForeground(QBrush(QColor("#999999")))

                # 土日を薄く色付け（任意）
                if c == 5:  # 土
                    item.setBackground(QColor("#f2f2ff"))
                elif c == 6:  # 日
                    item.setBackground(QColor("#fff2f2"))

                # 工数に応じて追加の強調（任意）
                if tot >= 8.0:
                    item.setBackground(QColor("#ffb3b3"))
                elif tot >= 4.0:
                    item.setBackground(QColor("#ffe0b3"))
                elif tot > 0:
                    item.setBackground(QColor("#d6f5d6"))

                self.setItem(r, c, item)
                self._cell_date[r][c] = QDate(d.year, d.month, d.day)

    def highlight_date(self, qdate: QDate):
        """選択日を表側でも見えるようにしたい場合の補助（任意）"""
        # デフォルト選択に任せるなら無くてもOK
        # ここでは「該当セルを選択状態にする」だけ
        for r in range(6):
            for c in range(7):
                if self._cell_date[r][c] == qdate:
                    self.setCurrentCell(r, c)
                    return

    def _on_cell_clicked(self, row: int, col: int):
        qd = self._cell_date[row][col]
        if qd is not None:
            self.dateSelected.emit(qd)



# ====== データ構造 ======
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
    # Excel 1900-date-system (openpyxlもこの前提)
    base = dt.date(1899, 12, 30)
    return base + dt.timedelta(days=int(serial))


def safe_float(v) -> float:
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0


# ====== 読み取りロジック ======
def load_timesheet(xlsm_path: str, sheet_mode: str):
    """
    returns:
      day_total[date] = sum(hours) across all tasks
      day_rows[date]  = list of RowEntry (only rows with any >0 on that day)
    sheet_mode: "任意A" / "任意B" / "両方"
    """

    # 値取得用（工数は手入力の数値なので data_only=True でOK）
    wb_v = openpyxl.load_workbook(xlsm_path, keep_vba=True, data_only=True)
    # ヘッダ解析用（数式が必要なら data_only=False 側も見る）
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

        # ---- 1) 「初回/変更/手戻」が繰り返し出る行を探す（サブヘッダ行）
        subhdr_row = None
        for r in range(1, 40):
            vals = [ws_f.cell(r, c).value for c in range(1, min(ws_f.max_column, 400) + 1)]
            if vals.count("初回") >= 5 and vals.count("変更") >= 5 and vals.count("手戻") >= 5:
                subhdr_row = r
                break
        if subhdr_row is None:
            continue

        date_row = subhdr_row - 1

        # ---- 2) 「初回/変更/手戻」が連続する最初の列（=工数の開始列）を探す
        start_col0 = None
        max_c = min(ws_f.max_column, 400)
        for c in range(1, max_c - 2):
            if (ws_f.cell(subhdr_row, c).value == "初回" and
                ws_f.cell(subhdr_row, c+1).value == "変更" and
                ws_f.cell(subhdr_row, c+2).value == "手戻"):
                start_col0 = c
                break
        if start_col0 is None:
            continue

        # ---- 3) 最初の日付を取得（値が無ければここで失敗するので、エラー原因が見える）
        first_v = ws_v.cell(date_row, start_col0).value
        first_f = ws_f.cell(date_row, start_col0).value

        # 日付セルが数値/日付で取れる場合
        if isinstance(first_v, (int, float)):
            d0 = excel_serial_to_date(first_v)
        elif isinstance(first_v, (dt.datetime, dt.date)):
            d0 = first_v.date() if isinstance(first_v, dt.datetime) else first_v
        elif isinstance(first_f, (int, float)):
            d0 = excel_serial_to_date(first_f)
        elif isinstance(first_f, (dt.datetime, dt.date)):
            d0 = first_f.date() if isinstance(first_f, dt.datetime) else first_f
        else:
            # ここに来る場合は「日付セルが数式で、キャッシュ値が無い」可能性が高い
            # → Excelで開いて再計算→保存すると改善することが多い
            continue

        # ---- 4) 3列(初回/変更/手戻)単位で日付列グループを構築
        date_col_starts = []  # (date, start_col)
        i = 0
        while True:
            col = start_col0 + 3 * i
            if col + 2 > max_c:
                break
            if not (ws_f.cell(subhdr_row, col).value == "初回" and
                    ws_f.cell(subhdr_row, col+1).value == "変更" and
                    ws_f.cell(subhdr_row, col+2).value == "手戻"):
                break
            date_col_starts.append((d0 + dt.timedelta(days=i), col))
            i += 1

        if not date_col_starts:
            continue

        # ---- 5) データ開始行（B列=タスクNoが入る最初の行）
        data_start = subhdr_row + 1
        for r in range(subhdr_row + 1, subhdr_row + 80):
            if ws_v.cell(r, 2).value is not None:
                data_start = r
                break

        # ---- 6) 行走査（空行が続いたら打ち切り）
        blank_streak = 0
        for r in range(data_start, ws_v.max_row + 1):
            task = ws_v.cell(r, 2).value  # B列: タスクNo
            ident = ws_v.cell(r, 7).value # G列: 識別No（運用通りならここ）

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
                chg_v  = safe_float(ws_v.cell(r, col+1).value)
                rew_v  = safe_float(ws_v.cell(r, col+2).value)
                tot = init_v + chg_v + rew_v
                if tot == 0.0:
                    continue

                day_total[d] = day_total.get(d, 0.0) + tot
                day_rows.setdefault(d, []).append(RowEntry(task_no, ident_no, init_v, chg_v, rew_v))

    return day_total, day_rows

class LoadWorker(QObject):
    finished = Signal(object, object)  # dict, dict を Python object として渡す
    error = Signal(str)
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

# ====== GUI ======
class CalendarViewer(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("工数カレンダー（表示のみ）")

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

        self.calendar = QCalendarWidget()
        self.calendar.setGridVisible(True)

        self.detail = QTableWidget(0, 6)
        self.detail.setHorizontalHeaderLabels(["タスクNo", "識別No", "初回", "変更", "手戻", "合計"])
        self.detail.horizontalHeader().setStretchLastSection(True)
        self.month_grid = MonthGrid()

        self.total_label = QLabel("選択日: - / 合計: -")

        main = QHBoxLayout()
        main.addWidget(self.calendar, 1)
        right = QVBoxLayout()
        right.addWidget(self.month_grid, 1)   # ★追加（上段）
        right.addWidget(self.total_label)
        right.addWidget(self.detail, 2)
        main.addLayout(right, 2)

        root = QVBoxLayout()
        root.addLayout(top)
        root.addLayout(main)
        self.setLayout(root)

        self.day_total: Dict[dt.date, float] = {}
        self.day_rows: Dict[dt.date, List[RowEntry]] = {}

        self.browse_btn.clicked.connect(self.browse)
        self.reload_btn.clicked.connect(self.reload)
        self.calendar.clicked.connect(self.on_date_clicked)
        self.calendar.currentPageChanged.connect(self.on_calendar_page_changed)
        self.month_grid.dateSelected.connect(self.on_month_grid_selected)


    def browse(self):
        path, _ = QFileDialog.getOpenFileName(self, "工数入力ファイルを選択", "", "Excel Macro (*.xlsm)")
        if path:
            self.path_edit.setText(path)

    def on_calendar_page_changed(self, year: int, month: int):
        # 表示中の月を月グリッドへ反映
        self.month_grid.render_month(year, month)
        # 選択日のハイライト連携（任意）
        self.month_grid.highlight_date(self.calendar.selectedDate())

    def on_month_grid_selected(self, qdate: QDate):
        # 月グリッドでクリックした日付をカレンダー側へ反映
        self.calendar.setSelectedDate(qdate)
        self.on_date_clicked(qdate)
        # 月グリッド側の選択も合わせる（任意）
        self.month_grid.highlight_date(qdate)

    def reload(self):
        path = self.path_edit.text().strip()
        if not path:
            return

        # B案：常に「両方」を使う（任意A＋任意Bを合算）[1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B84802042-01EE-4775-BFE5-08787FFF90D0%7D&file=%E3%80%9020260101R1%E3%80%91%E5%B7%A5%E6%95%B0%E5%85%A5%E5%8A%9B%E3%83%95%E3%82%A9%E3%83%BC%E3%83%A0_C7095.xlsm&action=default&mobileredirect=true)
        mode = "両方"

        # 読込中表示（不定進捗）
        self.progress = QProgressDialog("読み込み中…（任意A＋任意B）", None, 0, 0, self)
        self.progress.setWindowTitle("工数カレンダー")
        self.progress.setWindowModality(Qt.ApplicationModal)
        self.progress.setCancelButton(None)   # キャンセル不要なら非表示
        self.progress.show()

        # ボタン無効化（連打防止）
        self.reload_btn.setEnabled(False)
        self.browse_btn.setEnabled(False)

        # 別スレッド開始
        self.thread = QThread()
        self.worker = LoadWorker(path, mode)
        self.worker.moveToThread(self.thread)

        self.thread.started.connect(self.worker.run)
        self.worker.finished.connect(self.on_load_finished)
        self.worker.error.connect(self.on_load_error)

        # 後始末
        self.worker.finished.connect(self.thread.quit)
        self.worker.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)

        self.worker.error.connect(self.thread.quit)
        self.worker.error.connect(self.worker.deleteLater)

        self.thread.start()
    
    def on_load_finished(self, day_total, day_rows):
       self.day_total = day_total
       self.day_rows = day_rows
       # 読込中ダイアログを閉じる
       if self.progress:
            self.progress.close()
            self.progress = None

        # UI復帰
       self.reload_btn.setEnabled(True)
       self.browse_btn.setEnabled(True)

        # カレンダー反映
       self.apply_day_formats()
       self.on_date_clicked(self.calendar.selectedDate())



        # 完了表示（件数など）
       day_count = len(self.day_total)
       grand_total = sum(self.day_total.values()) if self.day_total else 0.0
       self.total_label.setText(f"読み込み完了：{day_count}日分 / 総計 {grand_total:.1f} h（任意A＋任意B）") 
        # [1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B84802042-01EE-4775-BFE5-08787FFF90D0%7D&file=%E3%80%9020260101R1%E3%80%91%E5%B7%A5%E6%95%B0%E5%85%A5%E5%8A%9B%E3%83%95%E3%82%A9%E3%83%BC%E3%83%A0_C7095.xlsm&action=default&mobileredirect=true)
    
                                    # 月グリッドへ合計データを渡す
       self.month_grid.set_day_total(self.day_total)

        # 現在表示中の年月で描画
       y = self.calendar.yearShown()
       m = self.calendar.monthShown()
       self.month_grid.render_month(y, m)

       # 選択日の同期（任意）
       self.month_grid.highlight_date(self.calendar.selectedDate())


    def on_load_error(self, msg: str):
        if self.progress:
            self.progress.close()
            self.progress = None

        self.reload_btn.setEnabled(True)
        self.browse_btn.setEnabled(True)

        self.total_label.setText(f"読み込み失敗：{msg}")

    def apply_day_formats(self):
        # いったん全日リセット（簡易）
        self.calendar.setDateTextFormat(QDate(), QTextCharFormat())

        # 当月表示の範囲だけ色付けしても良いが、ここでは全日付に対して適用
        for d, tot in self.day_total.items():
            qd = QDate(d.year, d.month, d.day)
            fmt = QTextCharFormat()

            # 工数に応じて薄→濃（例）
            if tot >= 8.0:
                fmt.setBackground(QColor("#ffb3b3"))  # 赤系
            elif tot >= 4.0:
                fmt.setBackground(QColor("#ffe0b3"))  # オレンジ系
            else:
                fmt.setBackground(QColor("#d6f5d6"))  # 緑系

            fmt.setToolTip(f"合計 {tot:.1f} h")
            self.calendar.setDateTextFormat(qd, fmt)

    def on_date_clicked(self, qdate: QDate):
        d = dt.date(qdate.year(), qdate.month(), qdate.day())
        tot = self.day_total.get(d, 0.0)
        rows = self.day_rows.get(d, [])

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


if __name__ == "__main__":
    app = QApplication(sys.argv)
    w = CalendarViewer()
    w.resize(1100, 650)
    w.show()
    sys.exit(app.exec())
