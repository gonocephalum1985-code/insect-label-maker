"""Dedicated Excel ledger for pure collecting events & specimen label records (separate from taxon specimen ID ledger)."""

from __future__ import annotations

import datetime
import io
import os
import shutil
import tempfile
from typing import Any, Dict, List, Optional, Tuple, Union

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

LABEL_SHEET_NAME = "採集ラベル一覧"

LABEL_LEDGER_HEADERS: List[str] = [
    "ラベルID",             # 1 A
    "採集日(ISO)",          # 2 B
    "記録年月日",           # 3 C (例: 25.X.2026)
    "国(ラベル)",           # 4 D (例: JAPAN)
    "国(英)",               # 5 E (例: Japan)
    "国(日)",               # 6 F (例: 日本)
    "都道府県(ラベル)",      # 7 G (例: Tokushima-ken)
    "都道府県(英)",          # 8 H (例: Tokushima)
    "都道府県(日)",          # 9 I (例: 徳島)
    "郡・市区町村(日)",      # 10 J
    "郡・市区町村(英)",      # 11 K
    "詳細地名(日)",          # 12 L
    "詳細地名(英)",          # 13 M
    "日本語1行地名",         # 14 N (例: 徳島県美馬市入倉竜王山)
    "地名オリジナル表記",    # 15 O
    "緯度",                 # 16 P (0.000000000000)
    "経度",                 # 17 Q (0.000000000000)
    "座標誤差",             # 18 R
    "標高(m)",              # 19 S
    "採集者(ラベル)",        # 20 T
    "採集者(略記)",          # 21 U
    "採集者(オリジナル)",    # 22 V
    "採集方法",             # 23 W
    "ラベル全文",           # 24 X
    "Wordファイル名",        # 25 Y
    "備考・メモ",           # 26 Z
]


def _create_label_workbook() -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = LABEL_SHEET_NAME
    hfont = Font(name="Yu Gothic", size=10, bold=True, color="FFFFFF")
    hfill = PatternFill(start_color="215A40", end_color="215A40", fill_type="solid")
    for idx, h in enumerate(LABEL_LEDGER_HEADERS, start=1):
        c = ws.cell(1, idx, h)
        c.font = hfont
        c.fill = hfill
        c.alignment = Alignment(horizontal="center", vertical="center")

    widths = {
        "A": 18, "B": 12, "C": 13, "D": 10, "E": 10, "F": 8,
        "G": 15, "H": 13, "I": 8, "J": 14, "K": 18, "L": 18,
        "M": 22, "N": 26, "O": 32, "P": 15, "Q": 15, "R": 10,
        "S": 9, "T": 16, "U": 13, "V": 18, "W": 18, "X": 40,
        "Y": 28, "Z": 20,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    ws.freeze_panes = "D2"
    ws.auto_filter.ref = "A1:Z1"
    return wb


def create_label_ledger_bytes() -> bytes:
    wb = _create_label_workbook()
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _get_or_init_sheet(wb: openpyxl.Workbook):
    if LABEL_SHEET_NAME in wb.sheetnames:
        return wb[LABEL_SHEET_NAME]
    ws = wb.active
    # If the workbook is brand new/empty, initialize headers
    if ws.max_row <= 1 and ws.cell(1, 1).value is None:
        ws.title = LABEL_SHEET_NAME
        for idx, h in enumerate(LABEL_LEDGER_HEADERS, start=1):
            ws.cell(1, idx, h)
        return ws
    return ws


def _next_label_id(ws, date_iso: str) -> str:
    compact = (date_iso or "").replace("-", "") or datetime.date.today().strftime("%Y%m%d")
    prefix = f"LBL-{compact}-"
    max_seq = 0
    for r in range(2, ws.max_row + 1):
        val = str(ws.cell(r, 1).value or "").strip()
        if val.startswith(prefix):
            tail = val[len(prefix):]
            if tail.isdigit():
                max_seq = max(max_seq, int(tail))
    return f"{prefix}{max_seq + 1:03d}"


def inspect_loaded_label_ledger(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """Inspect an already-loaded label ledger workbook without re-parsing."""
    ws = _get_or_init_sheet(wb)
    filled = 0
    recent: List[Dict[str, Any]] = []
    for r in range(2, ws.max_row + 1):
        if any(ws.cell(r, c).value not in (None, "") for c in (1, 3, 14, 16)):
            filled += 1
            recent.append(
                {
                    "row": r,
                    "label_id": str(ws.cell(r, 1).value or ""),
                    "date_roman": str(ws.cell(r, 3).value or ""),
                    "ja_oneline": str(ws.cell(r, 14).value or ws.cell(r, 15).value or ""),
                    "elevation": ws.cell(r, 19).value,
                    "collector": str(ws.cell(r, 20).value or ws.cell(r, 21).value or ""),
                    "method": str(ws.cell(r, 23).value or ""),
                    "docx": str(ws.cell(r, 25).value or ""),
                }
            )
    return {
        "sheet": ws.title,
        "total_rows": filled,
        "recent_rows": recent[-6:],
    }


def inspect_label_ledger(source: Union[str, bytes]) -> Dict[str, Any]:
    if isinstance(source, (bytes, bytearray)):
        wb = openpyxl.load_workbook(io.BytesIO(source), data_only=True)
    else:
        fpath = os.path.expanduser(source)
        if not os.path.isfile(fpath):
            raise FileNotFoundError(f"採集ラベル台帳が見つかりません: {fpath}")
        wb = openpyxl.load_workbook(fpath, data_only=True)
    info = inspect_loaded_label_ledger(wb)
    wb.close()
    return info


def _row_to_label_dict(row_vals: Tuple[Any, ...]) -> Dict[str, str]:
    """Build exact 4-line label dict from a 26-column 採集ラベル一覧 row for docx_export."""
    def _s(idx: int) -> str:
        if idx >= len(row_vals) or row_vals[idx] is None:
            return ""
        return str(row_vals[idx]).strip()

    country_bold = _s(3) or "JAPAN"
    pref_lbl = _s(6)
    muni_en = _s(10)
    detail_en = _s(12)
    loc_parts = [p for p in (pref_lbl, muni_en, detail_en) if p]
    if country_bold:
        line1_rest = f": {', '.join(loc_parts)}," if loc_parts else ":"
    else:
        line1_rest = f"{', '.join(loc_parts)}," if loc_parts else ""

    line2_parts: List[str] = []
    lat_s, lon_s, elev_s = _s(15), _s(16), _s(18)
    if lat_s and lon_s:
        try:
            line2_parts.append(f"{float(lat_s):.4f}, {float(lon_s):.4f}")
        except ValueError:
            pass
    if elev_s:
        try:
            line2_parts.append(f"alt. {int(round(float(elev_s)))}m")
        except ValueError:
            line2_parts.append(elev_s)
    line2 = f"{', '.join(line2_parts)}," if line2_parts else ""

    date_roman = _s(2)
    collector = _s(19) or _s(20)
    method = _s(22)
    dc_parts = [p for p in (date_roman, collector) if p]
    if method:
        line3 = f"{', '.join(dc_parts)}, {method}" if dc_parts else method
    else:
        line3 = ", ".join(dc_parts)

    line4 = _s(13)
    return {
        "country_bold": country_bold,
        "line1_rest": line1_rest,
        "line2": line2,
        "line3": line3,
        "line4": line4,
    }


def read_all_label_rows(source: Union[str, bytes]) -> Dict[str, Any]:
    """Read all populated rows from 採集ラベル台帳 for multi-label sheet composition."""
    if isinstance(source, (bytes, bytearray)):
        wb = openpyxl.load_workbook(io.BytesIO(source), read_only=True, data_only=True)
    else:
        fpath = os.path.expanduser(source)
        if not os.path.isfile(fpath):
            raise FileNotFoundError(f"採集ラベル台帳が見つかりません: {fpath}")
        wb = openpyxl.load_workbook(fpath, read_only=True, data_only=True)

    ws = wb[LABEL_SHEET_NAME] if LABEL_SHEET_NAME in wb.sheetnames else wb.active
    rows_out: List[Dict[str, Any]] = []
    years = set()

    for r_idx, row in enumerate(ws.iter_rows(min_row=2, max_col=26, values_only=True), start=2):
        if not any(row[c] not in (None, "") for c in (0, 2, 13, 15) if c < len(row)):
            continue

        def _s(idx: int) -> str:
            return str(row[idx]).strip() if (idx < len(row) and row[idx] is not None) else ""

        date_iso = _s(1)
        year = date_iso[:4] if len(date_iso) >= 4 and date_iso[:4].isdigit() else ""
        if year:
            years.add(year)
        elev_raw = _s(18)
        elev_val: Any = None
        if elev_raw:
            try:
                elev_val = int(round(float(elev_raw)))
            except ValueError:
                elev_val = elev_raw

        rows_out.append(
            {
                "row": r_idx,
                "label_id": _s(0),
                "date_iso": date_iso,
                "year": year,
                "date_roman": _s(2),
                "pref_ja": _s(8),
                "ja_oneline": _s(13) or _s(14),
                "locality_original": _s(14),
                "elevation": elev_val,
                "collector": _s(19) or _s(20),
                "method": _s(22),
                "label_text": _s(23),
                "docx": _s(24),
                "memo": _s(25),
                "label": _row_to_label_dict(row),
            }
        )

    wb.close()
    rows_out.reverse()  # newest first
    return {
        "sheet": ws.title,
        "total": len(rows_out),
        "years": sorted(years, reverse=True),
        "rows": rows_out,
    }


def append_label_row_to_wb(
    wb: openpyxl.Workbook,
    entry: Dict[str, Any],
    label_text: str = "",
    docx_filename: str = "",
    label_id: Optional[str] = None,
) -> Dict[str, Any]:
    ws = _get_or_init_sheet(wb)
    date_iso = str(entry.get("date_iso") or "").strip()
    lid = label_id or _next_label_id(ws, date_iso)

    # Find next empty row after last filled row
    last_filled = 1
    for r in range(2, ws.max_row + 1):
        if any(ws.cell(r, c).value not in (None, "") for c in (1, 3, 14, 16)):
            last_filled = r
    row_idx = last_filled + 1

    lat_val = None
    lon_val = None
    if entry.get("lat") not in (None, ""):
        lat_val = float(entry["lat"])
    if entry.get("lon") not in (None, ""):
        lon_val = float(entry["lon"])

    elev_val = None
    if entry.get("elevation") not in (None, ""):
        try:
            elev_val = int(round(float(entry["elevation"])))
        except ValueError:
            elev_val = str(entry["elevation"]).strip()

    values = [
        lid,                                              # 1 A
        date_iso or None,                                 # 2 B
        (entry.get("date_roman") or "").strip() or None,  # 3 C
        (entry.get("country_label") or "").strip() or None,  # 4 D
        (entry.get("country_en") or "").strip() or None,  # 5 E
        (entry.get("country_ja") or "").strip() or None,  # 6 F
        (entry.get("pref_en_label") or "").strip() or None,  # 7 G
        (entry.get("pref_en_excel") or "").strip() or None,  # 8 H
        (entry.get("pref_ja_short") or "").strip() or None,  # 9 I
        (entry.get("muni_ja") or "").strip() or None,     # 10 J
        (entry.get("muni_en") or "").strip() or None,     # 11 K
        (entry.get("detail_ja") or "").strip() or None,   # 12 L
        (entry.get("detail_en") or "").strip() or None,   # 13 M
        (entry.get("ja_oneline") or "").strip() or None,  # 14 N
        (entry.get("locality_original") or "").strip() or None,  # 15 O
        lat_val,                                          # 16 P
        lon_val,                                          # 17 Q
        (entry.get("coord_error") or "").strip() or None, # 18 R
        elev_val,                                         # 19 S
        (entry.get("collector_label") or "").strip() or None,  # 20 T
        (entry.get("collector_abbr") or "").strip() or None,   # 21 U
        (entry.get("collector_original") or "").strip() or None,  # 22 V
        (entry.get("method_text") or "").strip() or None, # 23 W
        label_text.strip() or None,                       # 24 X
        docx_filename.strip() or None,                    # 25 Y
        (entry.get("memo_ja") or "").strip() or None,     # 26 Z
    ]

    for col, val in enumerate(values, start=1):
        cell = ws.cell(row_idx, col, val)
        if col in (1, 2, 15, 24, 25):
            cell.number_format = "@"
        elif col in (16, 17) and val is not None:
            cell.number_format = "0.000000000000"
        if col == 24:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    ws.auto_filter.ref = f"A1:Z{max(2, row_idx)}"
    return {"row": row_idx, "label_id": lid}


def append_label_to_local_file(
    file_path: str,
    entry: Dict[str, Any],
    label_text: str = "",
    docx_filename: str = "",
) -> Dict[str, Any]:
    """Append a pure label record to local Excel ledger (auto-creates file if not yet present; backs up if exists)."""
    file_path = os.path.expanduser(file_path.strip())
    parent_dir = os.path.dirname(os.path.abspath(file_path))
    os.makedirs(parent_dir, exist_ok=True)

    backup_path = ""
    if os.path.isfile(file_path):
        base_name = os.path.basename(file_path)
        stem, ext = os.path.splitext(base_name)
        backup_dir = os.path.join(parent_dir, "_label_ledger_backups")
        os.makedirs(backup_dir, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(backup_dir, f"{stem}_bak_{ts}{ext}")
        shutil.copy2(file_path, backup_path)
        wb = openpyxl.load_workbook(file_path)
    else:
        wb = _create_label_workbook()

    added = append_label_row_to_wb(wb, entry, label_text=label_text, docx_filename=docx_filename)
    info = inspect_loaded_label_ledger(wb)

    ext = os.path.splitext(file_path)[1] or ".xlsx"
    fd, tmp_path = tempfile.mkstemp(prefix=".tmp_label_ledger_", suffix=ext, dir=parent_dir)
    os.close(fd)
    try:
        wb.save(tmp_path)
        wb.close()
        os.replace(tmp_path, file_path)
    except Exception:
        wb.close()
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        raise

    return {"added": added, "backup_path": backup_path, "path": file_path, "ledger": info}


def append_label_to_bytes(
    xlsx_bytes: bytes,
    entry: Dict[str, Any],
    label_text: str = "",
    docx_filename: str = "",
) -> Tuple[bytes, Dict[str, Any], Dict[str, Any]]:
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    added = append_label_row_to_wb(wb, entry, label_text=label_text, docx_filename=docx_filename)
    info = inspect_loaded_label_ledger(wb)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    new_bytes = buf.getvalue()
    return new_bytes, added, info


def undo_label_row_in_wb(wb: openpyxl.Workbook, row_idx: int, label_id: str) -> Dict[str, Any]:
    """Safely delete a single just-appended row from 採集ラベル台帳 after verifying its label_id."""
    ws = _get_or_init_sheet(wb)
    lid = (label_id or "").strip()
    if not lid:
        raise ValueError("取り消すラベルIDが指定されていません")

    target_r: Optional[int] = None
    if 2 <= row_idx <= ws.max_row and str(ws.cell(row_idx, 1).value or "").strip() == lid:
        target_r = row_idx
    else:
        for r in range(ws.max_row, 1, -1):
            if str(ws.cell(r, 1).value or "").strip() == lid:
                target_r = r
                break

    if target_r is None:
        raise ValueError(f"ラベルID「{lid}」が台帳に見つかりませんでした（すでに削除済みの可能性があります）")

    ws.delete_rows(target_r, 1)
    ws.auto_filter.ref = f"A1:Z{max(2, ws.max_row)}"
    return {"deleted_row": target_r, "deleted_id": lid}


def undo_label_in_local_file(file_path: str, row_idx: int, label_id: str) -> Dict[str, Any]:
    file_path = os.path.expanduser(file_path.strip())
    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"採集ラベル台帳が見つかりません: {file_path}")
    parent_dir = os.path.dirname(os.path.abspath(file_path))
    wb = openpyxl.load_workbook(file_path)
    res = undo_label_row_in_wb(wb, row_idx, label_id)
    info = inspect_loaded_label_ledger(wb)
    ext = os.path.splitext(file_path)[1] or ".xlsx"
    fd, tmp_path = tempfile.mkstemp(prefix=".tmp_label_undo_", suffix=ext, dir=parent_dir)
    os.close(fd)
    try:
        wb.save(tmp_path)
        wb.close()
        os.replace(tmp_path, file_path)
    except Exception:
        wb.close()
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        raise
    return {**res, "ledger": info}


def undo_label_in_bytes(xlsx_bytes: bytes, row_idx: int, label_id: str) -> Tuple[bytes, Dict[str, Any], Dict[str, Any]]:
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    res = undo_label_row_in_wb(wb, row_idx, label_id)
    info = inspect_loaded_label_ledger(wb)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    new_bytes = buf.getvalue()
    return new_bytes, res, info


def build_ledger_bytes_from_rows(rows: List[Dict[str, Any]]) -> bytes:
    """Statelessly build a fresh 26-column 採集ラベル台帳.xlsx from browser-stored label records."""
    wb = _create_label_workbook()
    for item in rows:
        if not isinstance(item, dict):
            continue
        lid = str(item.get("label_id") or "").strip() or None
        label_text = str(item.get("label_text") or "")
        docx_name = str(item.get("docx") or "")
        append_label_row_to_wb(wb, item, label_text=label_text, docx_filename=docx_name, label_id=lid)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def parse_ledger_rows_full(xlsx_bytes: bytes) -> List[Dict[str, Any]]:
    """Statelessly parse all 26 columns from an uploaded/local 採集ラベル台帳.xlsx into browser-ready JSON records."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb[LABEL_SHEET_NAME] if LABEL_SHEET_NAME in wb.sheetnames else wb.active
    out: List[Dict[str, Any]] = []
    for row in ws.iter_rows(min_row=2, max_col=26, values_only=True):
        if not any(row[c] not in (None, "") for c in (0, 2, 13, 15) if c < len(row)):
            continue

        def _s(idx: int) -> str:
            return str(row[idx]).strip() if (idx < len(row) and row[idx] is not None) else ""

        lat_s = _s(15)
        lon_s = _s(16)
        elev_s = _s(18)
        if elev_s:
            try:
                elev_s = str(int(round(float(elev_s))))
            except ValueError:
                pass

        out.append(
            {
                "label_id": _s(0),
                "date_iso": _s(1),
                "date_roman": _s(2),
                "country_label": _s(3) or "JAPAN",
                "country_en": _s(4) or "Japan",
                "country_ja": _s(5) or "日本",
                "pref_en_label": _s(6),
                "pref_en_excel": _s(7),
                "pref_ja_short": _s(8),
                "muni_ja": _s(9),
                "muni_en": _s(10),
                "detail_ja": _s(11),
                "detail_en": _s(12),
                "ja_oneline": _s(13),
                "locality_original": _s(14),
                "lat": lat_s,
                "lon": lon_s,
                "coord_error": _s(17),
                "elevation": elev_s,
                "collector_label": _s(19),
                "collector_abbr": _s(20),
                "collector_original": _s(21),
                "method_text": _s(22),
                "label_text": _s(23),
                "docx": _s(24),
                "memo_ja": _s(25),
                "label": _row_to_label_dict(row),
            }
        )
    wb.close()
    return out
