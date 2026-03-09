import sys
import csv
import os
import datetime as dt
from PySide6.QtCore import QSettings

import pandas as pd
from openpyxl import load_workbook

from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QComboBox, QPushButton, QTextEdit,
    QTableWidget, QTableWidgetItem, QRadioButton, QButtonGroup,
    QDateEdit, QDoubleSpinBox, QLineEdit
)
from PySide6.QtCore import Qt, QDate
from PySide6.QtWidgets import QCompleter


# -------------------------
# マスター読み込み
# -------------------------
def load_id_master_pairs(id_master_xlsx: str):
    """
    識別No表の1枚目から (id_no, display) を作る。
    「識別No.」「製品群」「製品」がある前提。[1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B8A9F46A7-A56F-4793-9563-7D787211765B%7D&file=%23%E3%82%BF%E3%82%B9%E3%82%AFNo.%E4%B8%80%E8%A6%A7%E8%A1%A8.xlsm&action=default&mobileredirect=true)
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


import pandas as pd




def load_task_master_pairs(task_master_xlsm: str):
    from pathlib import Path
    import pandas as pd

    print("task_master_xlsm =", task_master_xlsm)
    print("exists =", Path(task_master_xlsm).exists())

    preview = pd.read_excel(task_master_xlsm, sheet_name=0, engine="openpyxl", header=None, nrows=40)
    print(preview.head(15))
    print("タスクNo を含むセル数:",
        (preview.astype(str).apply(lambda s: s.str.contains("タスクNo", na=False))).sum().sum())

    
    """
    タスクNo一覧表（1枚目固定）から (pairs, details) を返す。
    見出し行が先頭ではない/2段ヘッダの可能性に対応。
    """
    # 1) 先頭だけ読んで「タスクNo.」がある行を探す
    preview = pd.read_excel(task_master_xlsm, sheet_name=0, engine="openpyxl", header=None, nrows=30)

    def is_task_header_row(row):
        return row.astype(str).str.strip().eq("タスクNo.").any() or row.astype(str).str.strip().eq("タスクNo").any()

    header_row_candidates = preview.index[preview.apply(is_task_header_row, axis=1)].tolist()
    if not header_row_candidates:
        raise KeyError("タスクNo一覧表に見出し「タスクNo.」行が見つかりません（形式が想定と異なる可能性）。")

    header_row = header_row_candidates[0]  # 最初に見つかった行を採用

    # 2) 2段ヘッダを合成して列名を作る（上段がNaNなら下段を採用）
    header_top = preview.iloc[header_row].tolist()
    header_sub = preview.iloc[header_row + 1].tolist() if header_row + 1 < len(preview) else [None] * len(header_top)

    cols = []
    for h, s in zip(header_top, header_sub):
        name = h if pd.notna(h) and str(h).strip() != "nan" else s
        name = "" if pd.isna(name) else str(name).strip()
        cols.append(name)

    # 3) データ本体を読み込む（ヘッダ2行分を飛ばす）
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

    # 4) 必要列を取得（存在しない場合は空文字扱い）
    #   実ファイルに「タスクNo.」「大分類」「中分類」「アウトプット」「小分類（タスク）」がある前提 [1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B8A9F46A7-A56F-4793-9563-7D787211765B%7D&file=%23%E3%82%BF%E3%82%B9%E3%82%AFNo.%E4%B8%80%E8%A6%A7%E8%A1%A8.xlsm&action=default&mobileredirect=true)
    task_col = "タスクNo." if "タスクNo." in df.columns else "タスクNo"

    needed = ["大分類", "中分類", "アウトプット", "小分類（タスク）"]
    for c in needed:
        if c not in df.columns:
            df[c] = ""

    # 5) タスクNoが空の行を除去
    df = df[df[task_col].notna()].copy()
    df[task_col] = df[task_col].astype(str).str.strip()

    # 6) GUI表示用（検索用文字列を詰め込む）
    df["display"] = (
        df[task_col].astype(str)
        + " | " + df["大分類"].astype(str).fillna("")
        + " | " + df["中分類"].astype(str).fillna("")
        + " | " + df["アウトプット"].astype(str).fillna("")
        + " | " + df["小分類（タスク）"].astype(str).fillna("")
    )

    # 7) (task_no, display) と details（選択時に右側へ表示する用）
    pairs = list(zip(df[task_col].tolist(), df["display"].tolist()))
    details = {}
    for _, r in df.iterrows():
        t = str(r[task_col]).strip()
        details[t] = {
            "大分類": str(r["大分類"]) if pd.notna(r["大分類"]) else "",
            "中分類": str(r["中分類"]) if pd.notna(r["中分類"]) else "",
            "アウトプット": str(r["アウトプット"]) if pd.notna(r["アウトプット"]) else "",
            "小分類（タスク）": str(r["小分類（タスク）"]) if pd.notna(r["小分類（タスク）"]) else "",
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

    # 入力中も候補を更新
    combo.lineEdit().textEdited.connect(lambda _: completer.complete())


# -------------------------
# Excel 操作（任意A）
# -------------------------
CATEGORY_OFFSET = {"初回": 0, "変更": 1, "手戻": 2}

import datetime as dt
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from openpyxl.utils.datetime import from_excel
import datetime as dt

import datetime as dt
from openpyxl.utils.datetime import from_excel

import re
import datetime as dt

_date_formula_re = re.compile(
    r"^\s*=\s*DATE\s*\(\s*(\d{4})\s*,\s*(\d{1,2})\s*,\s*(\d{1,2})\s*\)\s*$",
    re.IGNORECASE
)

def _coerce_date_from_formula(formula: str) -> dt.date | None:
    """
    openpyxl は式を計算できないため、キャッシュが無い場合の救済として
    =DATE(2026,3,5) だけ簡易にパースする（必要なら拡張可）
    """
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


def normalize_date_headers_using_cached_values(
    ws_write,
    ws_cached,
    date_row: int = 1,
    max_col: int = 1000,
    year_hint: int | None = None,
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
        # 結合セルの場合は左上セルを触る
        cell_w = get_topleft_cell(ws_write, date_row, c)

        # ループ上の列cが結合セル内の途中列だった場合、
        # 左上セルを複数回触らないようにスキップ
        if cell_w.row != date_row or cell_w.column != c:
            continue

        v = cell_w.value

        # --- 1) 数式の場合：cached の値を優先して日付化 ---
        if isinstance(v, str) and v.lstrip().startswith("="):
            cell_c = get_topleft_cell(ws_cached, date_row, c)
            cached_val = cell_c.value

            d = coerce_to_date(cached_val, fallback_year=year_hint)

            # キャッシュが無い場合の救済（例：=DATE(2026,3,5)）
            if d is None:
                d = _coerce_date_from_formula(v)

            if d is None:
                continue

            cell_w.value = dt.datetime(d.year, d.month, d.day)
            cell_w.number_format = date_format
            changed += 1
            continue

        # --- 2) 数式以外：文字列/シリアル等を日付化 ---
        d = coerce_to_date(v, fallback_year=year_hint)
        if d is None:
            continue

        # 既に date/datetime なら変えない（統一したいならここで上書きしてOK）
        if isinstance(v, (dt.date, dt.datetime)):
            continue

        cell_w.value = dt.datetime(d.year, d.month, d.day)
        cell_w.number_format = date_format
        changed += 1

    return changed

def coerce_to_date(value, fallback_year: int | None = None) -> dt.date | None:
    """Excelセルの値を dt.date に寄せる（失敗したら None）"""
    if value is None:
        return None

    # datetime / date
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value

    # Excelシリアル
    if isinstance(value, (int, float)):
        try:
            d = from_excel(value)
            return d.date() if isinstance(d, dt.datetime) else d
        except Exception:
            return None

    # 文字列
    if isinstance(value, str):
        s = value.strip()
        # よくあるパターンを網羅（必要に応じて追加）
        fmts = (
            "%m/%d/%Y", "%m/%d/%y",
            "%Y/%m/%d",
            "%m-%d-%Y", "%m-%d-%y",
            "%m/%d", "%m-%d"
        )
        for fmt in fmts:
            try:
                d = dt.datetime.strptime(s, fmt)
                if fmt in ("%m/%d", "%m-%d"):
                    # 年が無い場合は fallback_year を使う
                    if fallback_year is None:
                        return None
                    return dt.date(fallback_year, d.month, d.day)
                return d.date()
            except ValueError:
                pass
        return None

    return None

from openpyxl.cell.cell import MergedCell



def get_topleft_cell(ws, row, col):
    """結合セルなら結合範囲の左上セル（Cell）を返す"""
    cell = ws.cell(row=row, column=col)
    for rng in ws.merged_cells.ranges:
        if cell.coordinate in rng:
            return ws.cell(rng.min_row, rng.min_col)
    return cell

def normalize_date_headers_in_row(ws, date_row: int, max_col: int, year_hint: int):
    """
    date_row の各列について、文字列等で日付に見えるものを dt.date/datetime にして書き戻す
    """
    for c in range(1, max_col + 1):
        tl = get_topleft_cell(ws, date_row, c)

        # tl が MergedCell のことは通常ないが、念のため回避
        if isinstance(tl, MergedCell):
            continue

        d = coerce_to_date(tl.value, fallback_year=year_hint)
        if d is None:
            continue

        # 既に date/datetime なら何もしない（必要なら統一も可能）
        if isinstance(tl.value, (dt.date, dt.datetime)):
            continue

        # Excelは datetime の方が扱いやすいので datetime で入れる
        tl.value = dt.datetime(d.year, d.month, d.day)
        # 表示形式も統一（好みに合わせて変更）
        tl.number_format = "mm/dd/yyyy"


def normalize_mmdd(value):
    if value is None:
        return None

    # ① datetime / date
    if isinstance(value, (dt.datetime, dt.date)):
        return (value.month, value.day)

    # ② Excelシリアル値（float / int）
    if isinstance(value, (int, float)):
        try:
            d = from_excel(value)
            return (d.month, d.day)
        except Exception:
            return None

    # ③ 文字列（年あり/なし両対応）
    if isinstance(value, str):
        s = value.strip()

        # よくある日付文字列を網羅（必要なら追加OK）
        for fmt in ("%m/%d", "%m-%d", "%m/%d/%Y", "%m/%d/%y", "%Y/%m/%d", "%Y-%m-%d"):
            try:
                d = dt.datetime.strptime(s, fmt)
                return (d.month, d.day)
            except ValueError:
                pass
        return None

    return None


import datetime as dt
import re
from openpyxl.utils.datetime import from_excel

def get_merged_topleft_value(ws, row, col):
    """結合セルなら結合範囲の左上セルの値を返す"""
    cell = ws.cell(row=row, column=col)
    for rng in ws.merged_cells.ranges:
        if cell.coordinate in rng:
            return ws.cell(rng.min_row, rng.min_col).value
    return cell.value


def find_date_block_start(ws, target_date: dt.date,
                          date_row: int = 1,
                          max_col: int = 1000):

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

def validate_hours(x: float):
    if not (0.0 <= x <= 16.0):
        raise ValueError("工数は 0.0～16.0 の範囲で入力してください。")
    if abs(x * 2 - round(x * 2)) > 1e-9:
        raise ValueError("工数は 0.5刻みで入力してください。")


def find_rows_by_task_and_id(ws, task_no: str, id_no: str, start_row: int = 3):
    """
    任意AのB列=タスクNo、G列=識別No（単独運用）で候補行を返す前提。[1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B8A9F46A7-A56F-4793-9563-7D787211765B%7D&file=%23%E3%82%BF%E3%82%B9%E3%82%AFNo.%E4%B8%80%E8%A6%A7%E8%A1%A8.xlsm&action=default&mobileredirect=true)
    候補表示にはJ列アウトプットも載せる（確認用）。[1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B8A9F46A7-A56F-4793-9563-7D787211765B%7D&file=%23%E3%82%BF%E3%82%B9%E3%82%AFNo.%E4%B8%80%E8%A6%A7%E8%A1%A8.xlsm&action=default&mobileredirect=true)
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
                "output_J": ws.cell(row=r, column=10).value,  # J: アウトプット [1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B8A9F46A7-A56F-4793-9563-7D787211765B%7D&file=%23%E3%82%BF%E3%82%B9%E3%82%AFNo.%E4%B8%80%E8%A6%A7%E8%A1%A8.xlsm&action=default&mobileredirect=true)
                "small_K": ws.cell(row=r, column=11).value,   # K: 小分類（タスク）[1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B8A9F46A7-A56F-4793-9563-7D787211765B%7D&file=%23%E3%82%BF%E3%82%B9%E3%82%AFNo.%E4%B8%80%E8%A6%A7%E8%A1%A8.xlsm&action=default&mobileredirect=true)
            })
    return results

import re
import datetime as dt
from openpyxl.utils.datetime import from_excel
from openpyxl.utils.cell import column_index_from_string

# すでに coerce_to_date を定義済みなので、それを使います

_formula_ref_re = re.compile(r"^\s*=\s*\$?([A-Za-z]{1,3})\$?(\d+)\s*$")

def convert_formula_dates_right_of_M_inplace(
    ws,
    date_row: int = 1,
    start_col: int = 13,     # M列
    max_col: int = 1000,
    year_hint: int | None = None,
    date_format: str = "m/d"
) -> int:
    """
    M1以降の右側セルで、 '=L1' のような「単一セル参照の数式」になっている日付を
    参照元セルの値で置換して「日付型の値」にする（ws を直接書き換える）。
    戻り値：置換したセル数
    """
    changed = 0

    for c in range(start_col, max_col + 1):
        cell = ws.cell(row=date_row, column=c)
        v = cell.value

        if not isinstance(v, str) or not v.startswith("="):
            continue

        m = _formula_ref_re.match(v)
        if not m:
            # '=L1' 以外（複雑な式など）は対象外
            continue

        col_letters, row_str = m.group(1), m.group(2)
        ref_col = column_index_from_string(col_letters.upper())
        ref_row = int(row_str)

        ref_val = ws.cell(row=ref_row, column=ref_col).value

        d = coerce_to_date(ref_val, fallback_year=year_hint)
        if d is None:
            # 参照元が日付として解釈できない
            continue

        # 数式を「値（日付型）」に置換
        cell.value = dt.datetime(d.year, d.month, d.day)
        cell.number_format = date_format
        changed += 1

    return changed


CATEGORY_OFFSET = {"初回": 0, "変更": 1, "手戻": 2}

def write_hours_xlsm(path_xlsm: str, target_date: dt.date, category: str, hours: float, selected_row: int):
    # 書込み用（数式保持）
    wb_w = load_workbook(path_xlsm, keep_vba=True, data_only=False)
    ws_w = wb_w["任意A"]

    # 読み取り用（計算結果キャッシュ参照）
    wb_c = load_workbook(path_xlsm, keep_vba=True, data_only=True)
    ws_c = wb_c["任意A"]

    # max_col は 1000 固定でも良いですが、実列数に寄せてもOK
    max_col = max(ws_w.max_column, 1000)

    # ★ ここで「日付行の数式」を値(日付型)に統一
    changed = normalize_date_headers_using_cached_values(
        ws_write=ws_w,
        ws_cached=ws_c,
        date_row=1,
        max_col=max_col,
        year_hint=target_date.year,
        date_format="m/d"
    )

    # （任意）ログに出したい場合は呼び出し元で表示するなど
    # print(f"normalized date headers: {changed} cells")

    # ★ 以降の検索は日付型になった前提で通るようになる
    start_col = find_date_block_start(ws_w, target_date, date_row=1, max_col=max_col)

    col = start_col + CATEGORY_OFFSET[category]
    ws_w.cell(row=selected_row, column=col).value = hours

    wb_w.save(path_xlsm)

# -------------------------
# 待避キュー（CSV）
# -------------------------
QUEUE_FILE = "pending_entries.csv"

def enqueue_pending(entry: dict, queue_path: str = QUEUE_FILE):
    file_exists = os.path.exists(queue_path)
    with open(queue_path, "a", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(entry.keys()))
        if not file_exists:
            w.writeheader()
        w.writerow(entry)

def load_pending(queue_path: str = QUEUE_FILE):
    if not os.path.exists(queue_path):
        return []
    with open(queue_path, "r", newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))

def save_pending(rows, queue_path: str = QUEUE_FILE):
    if not rows:
        if os.path.exists(queue_path):
            os.remove(queue_path)
        return
    with open(queue_path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)


# -------------------------
# GUI
# -------------------------
class TimesheetApp(QWidget):
    def __init__(self, xlsm_path: str, task_master_xlsm: str, id_master_xlsx: str):
        super().__init__()

        # ★ QSettings（ユーザーごとに保存）
        self.settings = QSettings("TokaiRika", "TimeControl")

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

        # --- 右側にタスク説明表示（選択ミス低減） ---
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

        # ★ 復元（必ず populate の後）
        self.restore_last_selection()

        # --- イベント ---
        self.search_btn.clicked.connect(self.on_search)
        self.save_btn.clicked.connect(self.on_save)
        self.retry_btn.clicked.connect(self.on_retry_pending)

        self.task_combo.currentIndexChanged.connect(self.on_task_changed)

        # ★ 選択変更で自動保存
        self.task_combo.currentIndexChanged.connect(self.save_last_selection)
        self.id_combo.currentIndexChanged.connect(self.save_last_selection)

        self.current_candidates = []

        # ★ 起動時に説明欄を初期化
        self.on_task_changed()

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
            self.log_info(f"❌ 検索エラー: {e}")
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
            enqueue_pending(entry)
            self.log_info(f"❌ 保存できませんでした：{type(e).__name__}: {e}")


    def on_retry_pending(self):
        rows = load_pending()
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

        save_pending(remained)
        self.log_info(f"🔄 再反映結果：成功 {done} 件 / 残 {len(remained)} 件")
        

def save_last_selection(self):
    """現在のタスクNo・識別Noを保存（userDataベース）"""
    task_no = str(self.task_combo.currentData() or "").strip()
    id_no = str(self.id_combo.currentData() or "").strip().upper()

    if task_no:
        self.settings.setValue("last/task_no", task_no)
    if id_no:
        self.settings.setValue("last/id_no", id_no)

    # ★ 念のため即書き出し（環境によっては有効）
    self.settings.sync()


    def save_last_selection(self):
        """現在のタスクNo・識別Noを保存（userDataベース）"""
        task_no = str(self.task_combo.currentData() or "").strip()
        id_no = str(self.id_combo.currentData() or "").strip().upper()

        if task_no:
            self.settings.setValue("last/task_no", task_no)
        if id_no:
            self.settings.setValue("last/id_no", id_no)

    def on_task_changed(self, _index=None):
        task_no = str(self.task_combo.currentData() or "").strip()
        d = self.task_details.get(task_no, {})
        self.lbl_major.setText(d.get("大分類", "-"))
        self.lbl_mid.setText(d.get("中分類", "-"))
        self.lbl_out.setText(d.get("アウトプット", "-"))
        self.lbl_small.setText(d.get("小分類（タスク）", "-"))


    def get_category(self) -> str:
        if self.rb_init.isChecked(): return "初回"
        if self.rb_change.isChecked(): return "変更"
        return "手戻"

    def qdate_to_date(self, qd: QDate) -> dt.date:
        return dt.date(qd.year(), qd.month(), qd.day())

    def clear_table(self):
        self.table.setRowCount(0)
        self.current_candidates = []

    def on_search(self):
        self.clear_table()
        task_no = str(self.task_combo.currentData()).strip()
        id_no = str(self.id_combo.currentData()).strip().upper()

        if not task_no or task_no == "None":
            self.log_info("❗ タスクNoを選択してください。")
            return
        if not id_no or id_no == "None":
            self.log_info("❗ 識別Noを選択してください。")
            return

        try:
            wb = load_workbook(self.xlsm_path, keep_vba=True)
            ws = wb["任意A"]  # 任意A [1](https://tokairika-my.sharepoint.com/personal/itaru_watanabe_exc_tokai-rika_co_jp/_layouts/15/Doc.aspx?sourcedoc=%7B8A9F46A7-A56F-4793-9563-7D787211765B%7D&file=%23%E3%82%BF%E3%82%B9%E3%82%AFNo.%E4%B8%80%E8%A6%A7%E8%A1%A8.xlsm&action=default&mobileredirect=true)
            candidates = find_rows_by_task_and_id(ws, task_no, id_no, start_row=3)
        except Exception as e:
            self.log_info(f"❌ 検索エラー: {e}")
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
            # 共有ファイルが開かれている等で失敗したら待避
            entry["last_error"] = str(e)
            enqueue_pending(entry)
            self.log_info(f"❌ 保存できませんでした（使用中の可能性）。待避しました：{e}")

    def on_retry_pending(self):
        rows = load_pending()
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

        save_pending(remained)
        self.log_info(f"🔄 再反映結果：成功 {done} 件 / 残 {len(remained)} 件")


def main():
    # ★ここを実環境に合わせて設定
    xlsm_path = r"C:\Users\C7095\Documents\python\time_control\【20260101R1】工数入力フォーム_C7095.xlsm"
    task_master_xlsm = r"C:\Users\C7095\Documents\python\time_control\#タスクNo.一覧表.xlsm"
    id_master_xlsx = r"C:\Users\C7095\Documents\python\time_control\2025年度識別NO表_HMIEL_1室20260205_095028.xlsx"

    app = QApplication(sys.argv)
    w = TimesheetApp(xlsm_path, task_master_xlsm, id_master_xlsx)
    w.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()