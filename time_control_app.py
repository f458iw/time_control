import sys
import csv
import os
import re
import datetime as dt
from pathlib import Path
from typing import Optional, Tuple, Dict, List

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.datetime import from_excel
from openpyxl.utils.cell import column_index_from_string

from PySide6.QtCore import Qt, QDate, QSettings, QStandardPaths
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QComboBox, QPushButton, QTextEdit,
    QTableWidget, QTableWidgetItem, QRadioButton, QButtonGroup,
    QDateEdit, QDoubleSpinBox, QCompleter
)

from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QComboBox, QPushButton, QTextEdit,
    QTableWidget, QTableWidgetItem, QRadioButton, QButtonGroup,
    QDateEdit, QDoubleSpinBox, QCompleter,
    QDialog, QFileDialog, QMessageBox, QLineEdit
)

# -------------------------
# 定数
# -------------------------
CATEGORY_OFFSET = {"初回": 0, "変更": 1, "手戻": 2}

# =DATE(2026,3,5) だけ救済パース
_date_formula_re = re.compile(
    r"^\s*=\s*DATE\s*\(\s*(\d{4})\s*,\s*(\d{1,2})\s*,\s*(\d{1,2})\s*\)\s*$",
    re.IGNORECASE
)

# '=L1' のような単一セル参照
_formula_ref_re = re.compile(r"^\s*=\s*\$?([A-Za-z]{1,3})\$?(\d+)\s*$")


# -------------------------
# exe化向け：保存先（ユーザー領域）
# -------------------------
def get_app_data_dir() -> Path:
    base = Path(QStandardPaths.writableLocation(QStandardPaths.AppDataLocation))
    base.mkdir(parents=True, exist_ok=True)
    return base

def get_queue_path() -> Path:
    return get_app_data_dir() / "pending_entries.csv"


# -------------------------
# マスター読み込み
# -------------------------
def load_id_master_pairs(id_master_xlsx: str) -> List[Tuple[str, str]]:
    """
    識別No表の1枚目から (id_no, display) を作る。
    「識別No.」「製品群」「製品」がある前提。
    """
    df = pd.read_excel(id_master_xlsx, sheet_name=0, engine="openpyxl")
    df = df.rename(columns=lambda c: str(c).strip())

    required = ["識別No.", "製品群", "製品"]
    for col in required:
        if col not in df.columns:
            raise KeyError(f"識別No表に列「{col}」が見つかりません。列名をご確認ください。")

    df = df[df["識別No."].notna()].copy()
    df["識別No."] = df["識別No."].astype(str).str.strip().str.upper()

    df["display"] = (
        df["識別No."] + " | " +
        df["製品群"].astype(str).fillna("") + " | " +
        df["製品"].astype(str).fillna("")
    )
    return list(zip(df["識別No."].tolist(), df["display"].tolist()))


def load_task_master_pairs(task_master_xlsm: str) -> Tuple[List[Tuple[str, str]], Dict[str, Dict[str, str]]]:
    """
    タスクNo一覧表（1枚目固定）から (pairs, details) を返す。
    見出し行が先頭ではない/2段ヘッダの可能性に対応。
    """
    # 1) 先頭だけ読んで「タスクNo.」がある行を探す
    preview = pd.read_excel(task_master_xlsm, sheet_name=0, engine="openpyxl", header=None, nrows=30)

    def is_task_header_row(row) -> bool:
        s = row.astype(str).str.strip()
        return s.eq("タスクNo.").any() or s.eq("タスクNo").any()

    header_row_candidates = preview.index[preview.apply(is_task_header_row, axis=1)].tolist()
    if not header_row_candidates:
        raise KeyError("タスクNo一覧表に見出し「タスクNo.」行が見つかりません（形式が想定と異なる可能性）。")

    header_row = header_row_candidates[0]

    # 2) 2段ヘッダ合成（上段が空なら下段を採用）
    header_top = preview.iloc[header_row].tolist()
    header_sub = preview.iloc[header_row + 1].tolist() if header_row + 1 < len(preview) else [None] * len(header_top)

    cols = []
    for h, s in zip(header_top, header_sub):
        name = h if pd.notna(h) and str(h).strip() != "nan" else s
        name = "" if pd.isna(name) else str(name).strip()
        cols.append(name)

    # 3) データ本体（ヘッダ2行分をスキップ）
    df = pd.read_excel(
        task_master_xlsm,
        sheet_name=0,
        engine="openpyxl",
        header=None,
        skiprows=header_row + 2
    )

    # 列数合わせ
    df = df.iloc[:, :len(cols)]
    df.columns = cols

    task_col = "タスクNo." if "タスクNo." in df.columns else "タスクNo"
    needed = ["大分類", "中分類", "アウトプット", "小分類（タスク）"]
    for c in needed:
        if c not in df.columns:
            df[c] = ""

    # タスクNoが空の行を除去
    df = df[df[task_col].notna()].copy()
    df[task_col] = df[task_col].astype(str).str.strip()

    # GUI表示用
    df["display"] = (
        df[task_col].astype(str)
        + " | " + df["大分類"].astype(str).fillna("")
        + " | " + df["中分類"].astype(str).fillna("")
        + " | " + df["アウトプット"].astype(str).fillna("")
        + " | " + df["小分類（タスク）"].astype(str).fillna("")
    )

    pairs = list(zip(df[task_col].tolist(), df["display"].tolist()))

    details: Dict[str, Dict[str, str]] = {}
    for _, r in df.iterrows():
        t = str(r[task_col]).strip()
        details[t] = {
            "大分類": "" if pd.isna(r["大分類"]) else str(r["大分類"]),
            "中分類": "" if pd.isna(r["中分類"]) else str(r["中分類"]),
            "アウトプット": "" if pd.isna(r["アウトプット"]) else str(r["アウトプット"]),
            "小分類（タスク）": "" if pd.isna(r["小分類（タスク）"]) else str(r["小分類（タスク）"]),
        }

    return pairs, details


# -------------------------
# 検索可能コンボ（部分一致）
# -------------------------
def setup_searchable_combo(combo: QComboBox):
    combo.setEditable(True)
    combo.setInsertPolicy(QComboBox.NoInsert)

    completer = QCompleter(combo.model(), combo)
    completer.setCompletionMode(QCompleter.PopupCompletion)
    completer.setFilterMode(Qt.MatchContains)   # 部分一致
    completer.setCaseSensitivity(Qt.CaseInsensitive)
    combo.setCompleter(completer)

    combo.lineEdit().textEdited.connect(lambda _: completer.complete())


# -------------------------
# Excel 日付系ユーティリティ
# -------------------------
def _coerce_date_from_formula(formula: str) -> Optional[dt.date]:
    if not isinstance(formula, str):
        return None
    m = _date_formula_re.match(formula)
    if not m:
        return None
    y, mo, d = map(int, m.groups())
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


def coerce_to_date(value, fallback_year: Optional[int] = None) -> Optional[dt.date]:
    """Excelセルの値を dt.date に寄せる（失敗したら None）"""
    if value is None:
        return None

    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value

    if isinstance(value, (int, float)):
        try:
            d = from_excel(value)
            return d.date() if isinstance(d, dt.datetime) else d
        except Exception:
            return None

    if isinstance(value, str):
        s = value.strip()
        fmts = (
            "%m/%d/%Y", "%m/%d/%y",
            "%Y/%m/%d", "%Y-%m-%d",
            "%m-%d-%Y", "%m-%d-%y",
            "%m/%d", "%m-%d"
        )
        for fmt in fmts:
            try:
                d = dt.datetime.strptime(s, fmt)
                if fmt in ("%m/%d", "%m-%d"):
                    if fallback_year is None:
                        return None
                    return dt.date(fallback_year, d.month, d.day)
                return d.date()
            except ValueError:
                pass
        return None

    return None


def get_topleft_cell(ws, row, col):
    """結合セルなら結合範囲の左上セル（Cell）を返す"""
    cell = ws.cell(row=row, column=col)
    for rng in ws.merged_cells.ranges:
        if cell.coordinate in rng:
            return ws.cell(rng.min_row, rng.min_col)
    return cell


def get_merged_topleft_value(ws, row, col):
    """結合セルなら結合範囲の左上セルの値を返す"""
    cell = ws.cell(row=row, column=col)
    for rng in ws.merged_cells.ranges:
        if cell.coordinate in rng:
            return ws.cell(rng.min_row, rng.min_col).value
    return cell.value


def normalize_mmdd(value) -> Optional[Tuple[int, int]]:
    if value is None:
        return None

    if isinstance(value, (dt.datetime, dt.date)):
        return (value.month, value.day)

    if isinstance(value, (int, float)):
        try:
            d = from_excel(value)
            return (d.month, d.day)
        except Exception:
            return None

    if isinstance(value, str):
        s = value.strip()
        for fmt in ("%m/%d", "%m-%d", "%m/%d/%Y", "%m/%d/%y", "%Y/%m/%d", "%Y-%m-%d"):
            try:
                d = dt.datetime.strptime(s, fmt)
                return (d.month, d.day)
            except ValueError:
                pass
        return None

    return None


def normalize_date_headers_using_cached_values(
    ws_write,
    ws_cached,
    date_row: int = 1,
    max_col: int = 1000,
    year_hint: Optional[int] = None,
    date_format: str = "m/d"
) -> int:
    """
    日付行(date_row)の各セルについて：
    - 数式なら ws_cached（data_only=True）側の計算結果を使って日付型へ置換
    - 文字列/シリアル等も coerce_to_date で日付型へ置換
    結合セルは左上セルのみ更新
    戻り値：置換したセル数
    """
    changed = 0

    for c in range(1, max_col + 1):
        cell_w = get_topleft_cell(ws_write, date_row, c)

        # 結合範囲途中をスキップ（左上セルのみ処理）
        if cell_w.row != date_row or cell_w.column != c:
            continue

        v = cell_w.value

        # 1) 数式 → cached値で日付化
        if isinstance(v, str) and v.lstrip().startswith("="):
            cell_c = get_topleft_cell(ws_cached, date_row, c)
            cached_val = cell_c.value

            d = coerce_to_date(cached_val, fallback_year=year_hint)
            if d is None:
                d = _coerce_date_from_formula(v)
            if d is None:
                continue

            cell_w.value = dt.datetime(d.year, d.month, d.day)
            cell_w.number_format = date_format
            changed += 1
            continue

        # 2) 数式以外 → 文字列/シリアル等を日付化
        d = coerce_to_date(v, fallback_year=year_hint)
        if d is None:
            continue
        if isinstance(v, (dt.date, dt.datetime)):
            continue

        cell_w.value = dt.datetime(d.year, d.month, d.day)
        cell_w.number_format = date_format
        changed += 1

    return changed


def find_date_block_start(ws, target_date: dt.date, date_row: int = 1, max_col: int = 1000) -> int:
    target = (target_date.month, target_date.day)

    for c in range(1, max_col + 1):
        v = get_merged_topleft_value(ws, date_row, c)
        mmdd = normalize_mmdd(v)
        if mmdd == target:
            cc = c
            while cc > 1:
                v_prev = get_merged_topleft_value(ws, date_row, cc - 1)
                if normalize_mmdd(v_prev) != target:
                    break
                cc -= 1
            return cc

    raise LookupError(f"日付 {target_date.month}/{target_date.day} の列が見つかりません")


def find_rows_by_task_and_id(ws, task_no: str, id_no: str, start_row: int = 3):
    """
    任意AのB列=タスクNo、G列=識別No で候補行を返す。
    候補表示には J列アウトプット / K列小分類も載せる。
    """
    task_no = str(task_no).strip()
    id_no = str(id_no).strip().upper()

    results = []
    for r in range(start_row, ws.max_row + 1):
        v_task = ws.cell(row=r, column=2).value  # B
        v_id   = ws.cell(row=r, column=7).value  # G
        if v_task is None or v_id is None:
            continue

        if str(v_task).strip() == task_no and str(v_id).strip().upper() == id_no:
            results.append({
                "row": r,
                "task_no": v_task,
                "id_no": v_id,
                "output_J": ws.cell(row=r, column=10).value,  # J
                "small_K": ws.cell(row=r, column=11).value,   # K
            })
    return results


def convert_formula_dates_right_of_M_inplace(
    ws,
    date_row: int = 1,
    start_col: int = 13,     # M列
    max_col: int = 1000,
    year_hint: Optional[int] = None,
    date_format: str = "m/d"
) -> int:
    """
    M1以降の右側セルで、 '=L1' のような「単一セル参照の数式」になっている日付を
    参照元セルの値で置換して「日付型の値」にする（ws を直接書き換える）。
    """
    changed = 0

    for c in range(start_col, max_col + 1):
        cell = ws.cell(row=date_row, column=c)
        v = cell.value

        if not isinstance(v, str) or not v.startswith("="):
            continue

        m = _formula_ref_re.match(v)
        if not m:
            continue

        col_letters, row_str = m.group(1), m.group(2)
        ref_col = column_index_from_string(col_letters.upper())
        ref_row = int(row_str)

        ref_val = ws.cell(row=ref_row, column=ref_col).value
        d = coerce_to_date(ref_val, fallback_year=year_hint)
        if d is None:
            continue

        cell.value = dt.datetime(d.year, d.month, d.day)
        cell.number_format = date_format
        changed += 1

    return changed


def write_hours_xlsm(path_xlsm: str, target_date: dt.date, category: str, hours: float, selected_row: int):
    # 書込み用（数式保持）
    wb_w = load_workbook(path_xlsm, keep_vba=True, data_only=False)
    ws_w = wb_w["任意A"]

    # 読み取り用（計算結果キャッシュ参照）
    wb_c = load_workbook(path_xlsm, keep_vba=True, data_only=True)
    ws_c = wb_c["任意A"]

    max_col = max(ws_w.max_column, 1000)

    # 日付ヘッダを日付型に統一
    normalize_date_headers_using_cached_values(
        ws_write=ws_w,
        ws_cached=ws_c,
        date_row=1,
        max_col=max_col,
        year_hint=target_date.year,
        date_format="m/d"
    )

    # （任意）M列以降の '=L1' 参照等を値化したい場合
    convert_formula_dates_right_of_M_inplace(
        ws_w, date_row=1, start_col=13, max_col=max_col,
        year_hint=target_date.year, date_format="m/d"
    )

    start_col = find_date_block_start(ws_w, target_date, date_row=1, max_col=max_col)
    col = start_col + CATEGORY_OFFSET[category]
    ws_w.cell(row=selected_row, column=col).value = hours

    wb_w.save(path_xlsm)


# -------------------------
# 待避キュー（CSV）
# -------------------------
def enqueue_pending(entry: dict, queue_path: Path):
    file_exists = queue_path.exists()
    queue_path.parent.mkdir(parents=True, exist_ok=True)

    with queue_path.open("a", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(entry.keys()))
        if not file_exists:
            w.writeheader()
        w.writerow(entry)

def load_pending(queue_path: Path):
    if not queue_path.exists():
        return []
    with queue_path.open("r", newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))

def save_pending(rows, queue_path: Path):
    if not rows:
        if queue_path.exists():
            queue_path.unlink()
        return
    with queue_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)

class StartupDialog(QDialog):
    """
    起動時に3つのファイルパスを指定するダイアログ
    - 前回値をQSettingsから復元
    - OKで保存して閉じる
    """
    def __init__(self, settings: QSettings, parent=None):
        super().__init__(parent)
        self.settings = settings

        self.setWindowTitle("初期設定（ファイル指定）")
        self.resize(820, 180)

        # 入力欄
        self.xlsm_edit = QLineEdit()
        self.task_edit = QLineEdit()
        self.id_edit = QLineEdit()

        # 前回値復元
        self.xlsm_edit.setText(self.settings.value("paths/xlsm_path", "", type=str))
        self.task_edit.setText(self.settings.value("paths/task_master_xlsm", "", type=str))
        self.id_edit.setText(self.settings.value("paths/id_master_xlsx", "", type=str))

        # 参照ボタン
        btn_xlsm = QPushButton("参照...")
        btn_task = QPushButton("参照...")
        btn_id = QPushButton("参照...")

        btn_xlsm.clicked.connect(lambda: self.pick_file(self.xlsm_edit, "工数入力フォーム（.xlsm）", "Excel Macro (*.xlsm)"))
        btn_task.clicked.connect(lambda: self.pick_file(self.task_edit, "タスクNo一覧表（.xlsm）", "Excel Macro (*.xlsm)"))
        btn_id.clicked.connect(lambda: self.pick_file(self.id_edit, "識別No表（.xlsx）", "Excel (*.xlsx)"))

        # OK/キャンセル
        ok_btn = QPushButton("OK")
        cancel_btn = QPushButton("キャンセル")
        ok_btn.clicked.connect(self.on_ok)
        cancel_btn.clicked.connect(self.reject)

        # レイアウト
        root = QVBoxLayout()

        def add_row(title: str, edit: QLineEdit, btn: QPushButton):
            row = QHBoxLayout()
            row.addWidget(QLabel(title))
            row.addWidget(edit, 1)
            row.addWidget(btn)
            root.addLayout(row)

        add_row("工数入力フォーム（xlsm）", self.xlsm_edit, btn_xlsm)
        add_row("タスクNo一覧表（xlsm）", self.task_edit, btn_task)
        add_row("識別No表（xlsx）", self.id_edit, btn_id)

        row_btn = QHBoxLayout()
        row_btn.addStretch(1)
        row_btn.addWidget(ok_btn)
        row_btn.addWidget(cancel_btn)
        root.addLayout(row_btn)

        self.setLayout(root)

    def pick_file(self, target_edit: QLineEdit, caption: str, file_filter: str):
        path, _ = QFileDialog.getOpenFileName(self, caption, target_edit.text(), file_filter)
        if path:
            target_edit.setText(path)

    def on_ok(self):
        xlsm_path = self.xlsm_edit.text().strip()
        task_master_xlsm = self.task_edit.text().strip()
        id_master_xlsx = self.id_edit.text().strip()

        # 入力チェック（存在確認）
        missing = []
        if not xlsm_path or not Path(xlsm_path).exists():
            missing.append("工数入力フォーム（xlsm）")
        if not task_master_xlsm or not Path(task_master_xlsm).exists():
            missing.append("タスクNo一覧表（xlsm）")
        if not id_master_xlsx or not Path(id_master_xlsx).exists():
            missing.append("識別No表（xlsx）")

        if missing:
            QMessageBox.warning(
                self,
                "入力エラー",
                "以下が未指定/存在しません。\n\n- " + "\n- ".join(missing)
            )
            return

        # QSettingsに保存
        self.settings.setValue("paths/xlsm_path", xlsm_path)
        self.settings.setValue("paths/task_master_xlsm", task_master_xlsm)
        self.settings.setValue("paths/id_master_xlsx", id_master_xlsx)
        self.settings.sync()

        self.accept()

    def get_paths(self):
        return (
            self.xlsm_edit.text().strip(),
            self.task_edit.text().strip(),
            self.id_edit.text().strip(),
        )


# -------------------------
# GUI
# -------------------------
class TimesheetApp(QWidget):
    def __init__(self, xlsm_path: str, task_master_xlsm: str, id_master_xlsx: str):
        super().__init__()

        self.settings = QSettings("TokaiRika", "TimeControl")
        self.queue_path = get_queue_path()

        self.xlsm_path = xlsm_path
        self.task_master_xlsm = task_master_xlsm
        self.id_master_xlsx = id_master_xlsx

        self.setWindowTitle("工数入力（任意A）")
        self.resize(980, 650)

        # --- コンボ（検索可能） ---
        self.task_combo = QComboBox()
        self.id_combo = QComboBox()
        setup_searchable_combo(self.task_combo)
        setup_searchable_combo(self.id_combo)

        # --- 右側にタスク説明表示 ---
        self.lbl_major = QLabel("-")
        self.lbl_mid = QLabel("-")
        self.lbl_out = QLabel("-")
        self.lbl_small = QLabel("-")

        # --- 日付/区分/工数 ---
        self.date_edit = QDateEdit()
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDate(QDate.currentDate())

        self.rb_init = QRadioButton("初回")
        self.rb_change = QRadioButton("変更")
        self.rb_rework = QRadioButton("手戻")
        self.rb_init.setChecked(True)

        self.cat_group = QButtonGroup(self)
        for rb in (self.rb_init, self.rb_change, self.rb_rework):
            self.cat_group.addButton(rb)

        self.hours_spin = QDoubleSpinBox()
        self.hours_spin.setRange(0.0, 16.0)
        self.hours_spin.setSingleStep(0.5)
        self.hours_spin.setDecimals(1)

        # --- ボタン ---
        self.search_btn = QPushButton("任意Aを検索（タスクNo＋識別No）")
        self.save_btn = QPushButton("保存（上書き）")
        self.retry_btn = QPushButton("待避分を再反映")

        # --- 候補一覧 ---
        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["行", "タスクNo", "識別No", "アウトプット(J)", "小分類(K)"])
        self.table.horizontalHeader().setStretchLastSection(True)

        # --- ログ ---
        self.log = QTextEdit()
        self.log.setReadOnly(True)

        # --- レイアウト ---
        root = QVBoxLayout()

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("タスクNo（検索可）"))
        row1.addWidget(self.task_combo, 2)
        row1.addWidget(QLabel("識別No（検索可）"))
        row1.addWidget(self.id_combo, 2)
        root.addLayout(row1)

        desc = QVBoxLayout()
        desc.addWidget(QLabel("大分類:")); desc.addWidget(self.lbl_major)
        desc.addWidget(QLabel("中分類:")); desc.addWidget(self.lbl_mid)
        desc.addWidget(QLabel("アウトプット:")); desc.addWidget(self.lbl_out)
        desc.addWidget(QLabel("小分類:")); desc.addWidget(self.lbl_small)

        row2 = QHBoxLayout()
        row2_left = QHBoxLayout()
        row2_left.addWidget(QLabel("日付"))
        row2_left.addWidget(self.date_edit)
        row2_left.addWidget(QLabel("区分"))
        row2_left.addWidget(self.rb_init)
        row2_left.addWidget(self.rb_change)
        row2_left.addWidget(self.rb_rework)
        row2_left.addWidget(QLabel("工数"))
        row2_left.addWidget(self.hours_spin)

        row2.addLayout(row2_left, 3)
        row2.addLayout(desc, 2)
        root.addLayout(row2)

        row3 = QHBoxLayout()
        row3.addWidget(self.search_btn)
        row3.addWidget(self.save_btn)
        row3.addWidget(self.retry_btn)
        root.addLayout(row3)

        root.addWidget(QLabel("候補一覧（クリックで選択→保存）"))
        root.addWidget(self.table)
        root.addWidget(QLabel("ログ"))
        root.addWidget(self.log)

        self.setLayout(root)

        # --- データロード ---
        self.task_pairs, self.task_details = load_task_master_pairs(self.task_master_xlsm)
        self.id_pairs = load_id_master_pairs(self.id_master_xlsx)

        self.populate_task_combo()
        self.populate_id_combo()

        # 復元（必ず populate の後）
        self.restore_last_selection()

        # --- イベント ---
        self.search_btn.clicked.connect(self.on_search)
        self.save_btn.clicked.connect(self.on_save)
        self.retry_btn.clicked.connect(self.on_retry_pending)

        self.task_combo.currentIndexChanged.connect(self.on_task_changed)

        # 選択変更で自動保存
        self.task_combo.currentIndexChanged.connect(self.save_last_selection)
        self.id_combo.currentIndexChanged.connect(self.save_last_selection)

        self.current_candidates = []
        self.on_task_changed()

        self.log_info(f"待避CSV: {self.queue_path}")

    def log_info(self, msg: str):
        self.log.append(msg)

    def populate_task_combo(self):
        self.task_combo.clear()
        for task_no, disp in self.task_pairs:
            self.task_combo.addItem(disp, userData=str(task_no).strip())

    def populate_id_combo(self):
        self.id_combo.clear()
        for id_no, disp in self.id_pairs:
            self.id_combo.addItem(disp, userData=str(id_no).strip().upper())

    def restore_last_selection(self):
        last_task = self.settings.value("last/task_no", "", type=str).strip()
        last_id = self.settings.value("last/id_no", "", type=str).strip().upper()

        if last_task:
            idx = self.task_combo.findData(last_task)
            if idx >= 0:
                self.task_combo.setCurrentIndex(idx)

        if last_id:
            idx = self.id_combo.findData(last_id)
            if idx >= 0:
                self.id_combo.setCurrentIndex(idx)

    def save_last_selection(self, *_args):
        task_no = str(self.task_combo.currentData() or "").strip()
        id_no = str(self.id_combo.currentData() or "").strip().upper()

        if task_no:
            self.settings.setValue("last/task_no", task_no)
        if id_no:
            self.settings.setValue("last/id_no", id_no)

        self.settings.sync()

    def closeEvent(self, event):
        self.save_last_selection()
        super().closeEvent(event)

    def on_task_changed(self, _index=None):
        task_no = str(self.task_combo.currentData() or "").strip()
        d = self.task_details.get(task_no, {})
        self.lbl_major.setText(d.get("大分類", "-"))
        self.lbl_mid.setText(d.get("中分類", "-"))
        self.lbl_out.setText(d.get("アウトプット", "-"))
        self.lbl_small.setText(d.get("小分類（タスク）", "-"))

    def get_category(self) -> str:
        if self.rb_init.isChecked():
            return "初回"
        if self.rb_change.isChecked():
            return "変更"
        return "手戻"

    def qdate_to_date(self, qd: QDate) -> dt.date:
        return dt.date(qd.year(), qd.month(), qd.day())

    def clear_table(self):
        self.table.setRowCount(0)
        self.current_candidates = []

    def on_search(self):
        self.clear_table()
        task_no = str(self.task_combo.currentData() or "").strip()
        id_no = str(self.id_combo.currentData() or "").strip().upper()

        if not task_no:
            self.log_info("❗ タスクNoを選択してください。")
            return
        if not id_no:
            self.log_info("❗ 識別Noを選択してください。")
            return

        try:
            wb = load_workbook(self.xlsm_path, keep_vba=True)
            ws = wb["任意A"]
            candidates = find_rows_by_task_and_id(ws, task_no, id_no, start_row=3)
        except Exception as e:
            self.log_info(f"❌ 検索エラー: {type(e).__name__}: {e}")
            return

        self.current_candidates = candidates
        self.table.setRowCount(len(candidates))

        for i, c in enumerate(candidates):
            self.table.setItem(i, 0, QTableWidgetItem(str(c["row"])))
            self.table.setItem(i, 1, QTableWidgetItem(str(c["task_no"])))
            self.table.setItem(i, 2, QTableWidgetItem(str(c["id_no"])))
            self.table.setItem(i, 3, QTableWidgetItem(str(c["output_J"])))
            self.table.setItem(i, 4, QTableWidgetItem(str(c["small_K"])))

        if candidates:
            self.log_info(f"✅ 候補 {len(candidates)} 件。行を選択して保存してください。")
        else:
            self.log_info("⚠️ 任意Aに該当行が見つかりませんでした（タスクNo＋識別No）。")

    def on_save(self):
        row_idx = self.table.currentRow()
        if row_idx < 0 or row_idx >= len(self.current_candidates):
            self.log_info("❗ 候補一覧から保存先の行を選択してください。")
            return

        selected_row = int(self.current_candidates[row_idx]["row"])
        target_date = self.qdate_to_date(self.date_edit.date())
        category = self.get_category()
        hours = float(self.hours_spin.value())

        entry = {
            "timestamp": dt.datetime.now().isoformat(timespec="seconds"),
            "workbook_path": self.xlsm_path,
            "sheet_name": "任意A",
            "selected_row": str(selected_row),
            "target_date": target_date.isoformat(),
            "category": category,
            "hours": str(hours),
            "status": "pending",
            "last_error": "",
        }

        try:
            write_hours_xlsm(self.xlsm_path, target_date, category, hours, selected_row)
            self.log_info(f"✅ 保存しました：行{selected_row}, {target_date.month}/{target_date.day}, {category}={hours}")
        except Exception as e:
            entry["last_error"] = repr(e)
            enqueue_pending(entry, self.queue_path)
            self.log_info(f"❌ 保存できませんでした：{type(e).__name__}: {e}")
            self.log_info("➡ 待避しました。Excelが開かれている/ロックされている可能性があります。")

    def on_retry_pending(self):
        rows = load_pending(self.queue_path)
        if not rows:
            self.log_info("ℹ️ 待避データはありません。")
            return

        remained = []
        done = 0

        for r in rows:
            try:
                target_date = dt.date.fromisoformat(r["target_date"])
                hours = float(r["hours"])
                selected_row = int(r["selected_row"])
                write_hours_xlsm(r["workbook_path"], target_date, r["category"], hours, selected_row)
                done += 1
            except Exception as e:
                r["last_error"] = str(e)
                remained.append(r)

        save_pending(remained, self.queue_path)
        self.log_info(f"🔄 再反映結果：成功 {done} 件 / 残 {len(remained)} 件")


def main():
    app = QApplication(sys.argv)

    # TimesheetAppと同じキーで統一（既存のlast/task_no等とも同居できる）
    settings = QSettings("TokaiRika", "TimeControl")

    # 前回のパスを取得
    xlsm_path = settings.value("paths/xlsm_path", "", type=str)
    task_master_xlsm = settings.value("paths/task_master_xlsm", "", type=str)
    id_master_xlsx = settings.value("paths/id_master_xlsx", "", type=str)

    # 3つとも存在するなら「ダイアログ省略」も可能（オプション）
    all_ok = (
        xlsm_path and Path(xlsm_path).exists() and
        task_master_xlsm and Path(task_master_xlsm).exists() and
        id_master_xlsx and Path(id_master_xlsx).exists()
    )

    if not all_ok:
        dlg = StartupDialog(settings)
        if dlg.exec() != QDialog.Accepted:
            sys.exit(0)
        xlsm_path, task_master_xlsm, id_master_xlsx = dlg.get_paths()

    w = TimesheetApp(xlsm_path, task_master_xlsm, id_master_xlsx)
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()