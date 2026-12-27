import streamlit as st
import openpyxl
import io
import os
import sys
import json
import hashlib
import urllib.request
import re
import time
import subprocess
import tempfile
import shutil
import pandas as pd
from datetime import datetime
from cost_master import render_cost_master_page
from github_sync import sync_file_to_github, fetch_file_from_github
from openpyxl.cell.cell import MergedCell
import zipfile
import xml.etree.ElementTree as ET
from copy import copy
from openpyxl.styles import Alignment
from datetime import datetime, timezone, timedelta
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

st.set_page_config(page_title="HOSPIT Orbit / Navigation", layout="wide")

USER_DB_FILE = "users.json"
CONFIG_FILE = "master_config.json"
TEMPLATE_FILE = "template.xlsx"
HISTORY_DIR = "history"
HISTORY_LOG_FILE = os.path.join(HISTORY_DIR, "history.json")

os.makedirs(HISTORY_DIR, exist_ok=True)

# ------------------------------------------
# Linux / Windows 共通: LibreOffice + openpyxl によるPDF出力関数
# ------------------------------------------
def find_libreoffice_exec() -> str:
    """OSに応じてLibreOffice(soffice)の実行ファイルパスを探す"""
    # 1. PATH環境変数内を検索 (Linux環境では通常ここで見つかる)
    for cmd in ["libreoffice", "soffice"]:
        path = shutil.which(cmd)
        if path:
            return path

    # 2. Windowsの標準インストール先を検索
    if sys.platform == "win32":
        win_paths = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]
        for p in win_paths:
            if os.path.exists(p):
                return p
    return None

def configure_openpyxl_page_setup(ws, print_area=None, orientation="portrait", fit_to_height=1):
    # ★ 全シート共通：左端・上の行列番号（目盛り）の印刷を必ずオフにする
    ws.print_options.headings = False
    ws.print_options.gridLines = False

    ws.page_setup.orientation = orientation
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_to_height

    if print_area:
        ws.print_area = print_area


def export_multiple_sheets_to_pdf_linux(excel_source_path: str, target_sheet_names: list, output_pdf_path: str) -> bool:
    """
    win32com(Excel)を使わず、openpyxlで印刷設定＆不要シート非表示を行い、
    LibreOfficeのヘッドレスモードで数式再計算とPDF生成を行う
    """
    soffice_bin = find_libreoffice_exec()
    if not soffice_bin:
        print("エラー: LibreOffice が見つかりません。")
        return False

    temp_xlsx = excel_source_path.replace(".xlsx", "_for_pdf.xlsx")
    try:
        wb = openpyxl.load_workbook(excel_source_path)

        first_visible_idx = None
        for idx, ws in enumerate(wb.worksheets):
            name = ws.title
            if ws.views and ws.views.sheetView:
                ws.views.sheetView[0].tabSelected = False

            if name not in target_sheet_names:
                # ★ 不要シートは印刷範囲も消してから非表示にする（2ページ目混入の完全防止）
                ws.print_area = None
                ws.sheet_state = "hidden"
            else:
                ws.sheet_state = "visible"
                if first_visible_idx is None:
                    first_visible_idx = idx
                    if ws.views and ws.views.sheetView:
                        ws.views.sheetView[0].tabSelected = True

                if name == "要件確定シート（機器類あり）":
                    configure_openpyxl_page_setup(
                        ws,
                        print_area=["$A$1:$AN$76", "$A$79:$AN$125"],  # ★ 1・2ページ目を綺麗に分割＋右枠線の見切れ防止
                        orientation="portrait",
                        fit_to_height=1,
                    )
                elif name == "要件確定シート（機器類なし）":
                    configure_openpyxl_page_setup(
                        ws,
                        print_area=["$A$1:$AN$65"],
                        orientation="portrait",
                        fit_to_height=1,
                    )
                elif name == "試算案（機器類あり）":
                    ws.print_title_rows = None
                    ws.print_title_cols = None
                    ws.defined_names.pop("_xlnm.Print_Titles", None)  # ★この1行を追加
                    configure_openpyxl_page_setup(
                        ws,
                        print_area=["$A$1:$O$69", "$AC$1:$AQ$101", "$A$80:$O$105"],
                        orientation="portrait",
                        fit_to_height=1,
                    )
                elif name == "試算案（機器類なし）":
                    ws.print_title_rows = None
                    ws.print_title_cols = None
                    ws.defined_names.pop("_xlnm.Print_Titles", None)  # ★この1行を追加
                    configure_openpyxl_page_setup(
                        ws,
                        print_area=["$A$1:$O$42", "$AC$1:$AQ$47", "$A$53:$O$78"],
                        orientation="portrait",
                        fit_to_height=1,
                    )
                elif name in ("見積書シート案（機器類あり）", "見積書シート案（機器類なし）"):
                    configure_openpyxl_page_setup(
                        ws,
                        print_area=["$A$1:$P$85", "$A$86:$P$164", "$A$172:$P$217"],
                        orientation="portrait",
                        fit_to_height=1,
                    )
                elif name in ("按分表シート（機器類あり）", "按分表シート（機器類なし）"):
                    configure_openpyxl_page_setup(
                        ws,
                        print_area=["$A$1:$AG$38", "$AJ$1:$BP$38"],
                        orientation="landscape",
                        fit_to_height=1,
                    )
                elif name == "powerpoint用":
                    configure_openpyxl_page_setup(
                        ws,
                        print_area=["$B$2:$G$35", "$B$37:$G$80", "$B$86:$G$100"],
                        orientation="portrait",
                        fit_to_height=1,
                    )
                elif name == "按分表まとめ":
                    configure_openpyxl_page_setup(
                        ws,
                        print_area=["$A$1:$M$17"],
                        orientation="landscape",
                        fit_to_height=1,
                    )

        if first_visible_idx is not None:
            wb.active = first_visible_idx

        wb.save(temp_xlsx)
        wb.close()

        out_dir = os.path.dirname(os.path.abspath(output_pdf_path))
        abs_temp_xlsx = os.path.abspath(temp_xlsx)

        cmd = [
            soffice_bin,
            "--headless",
            "--convert-to", "pdf:calc_pdf_Export",
            "--outdir", out_dir,
            abs_temp_xlsx
        ]
        result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)

        generated_pdf = os.path.join(out_dir, os.path.basename(temp_xlsx).replace(".xlsx", ".pdf"))
        if os.path.exists(generated_pdf):
            if os.path.exists(output_pdf_path):
                os.remove(output_pdf_path)
            os.rename(generated_pdf, output_pdf_path)
            return True
        else:
            print(f"LibreOffice変換エラー: {result.stderr.decode('utf-8', errors='ignore')}")
            return False

    except Exception as e:
        print(f"Linux方式PDF出力エラー: {e}")
        return False
    finally:
        if os.path.exists(temp_xlsx):
            try:
                os.remove(temp_xlsx)
            except Exception:
                pass

def hide_empty_rows_in_tables(
    xlsx_path: str,
    sheet_name: str,
    table_ranges: list[tuple[int, int, int, int]],
):
    """
    LibreOfficeで数式を再計算した結果をもとに、
    指定された複数の表範囲 (start_row, end_row, min_col, max_col) について
    空行を hidden=True（非表示＝PDF出力時に上に詰まる）にする。
    """
    # 1. LibreOfficeで数式計算済みの値を一時ファイルから取得
    tmp_dir = tempfile.mkdtemp()
    cmd = [
        "libreoffice",
        "--headless",
        "--convert-to",
        "xlsx",
        "--outdir",
        tmp_dir,
        xlsx_path,
    ]
    res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=30)
    recalc_path = os.path.join(tmp_dir, os.path.basename(xlsx_path))
    if res.returncode != 0 or not os.path.exists(recalc_path):
        recalc_path = xlsx_path

    wb_val = openpyxl.load_workbook(recalc_path, data_only=True)
    if sheet_name not in wb_val.sheetnames:
        wb_val.close()
        return

    ws_val = wb_val[sheet_name]
    rows_to_hide = set()

    for start_row, end_row, min_col, max_col in table_ranges:
        for r in range(start_row, end_row + 1):
            is_empty = True
            for c in range(min_col, max_col + 1):
                val = ws_val.cell(row=r, column=c).value
                # None、空文字、空白のみ、または 0円扱いの空欄は空とみなす
                if val is not None and str(val).strip() != "":
                    is_empty = False
                    break
            if is_empty:
                rows_to_hide.add(r)

    wb_val.close()

    if not rows_to_hide:
        return

    # 2. 元のExcelファイルを開いて該当行を非表示（hidden=True）に設定
    wb_edit = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws_edit = wb_edit[sheet_name]
    for r in rows_to_hide:
        ws_edit.row_dimensions[r].hidden = True

    wb_edit.save(xlsx_path)
    wb_edit.close()

def hide_empty_rows_in_ppt_sheet(
    xlsx_path: str,
    sheet_name: str,
    row_ranges: list[tuple[int, int]],
    item_col: int = 2,
):
    """
    find_libreoffice_exec() を使って数式再計算したあと、
    指定行範囲の中で項目列(item_col)が空欄の行を hidden=True にする
    """
    soffice_bin = find_libreoffice_exec() or "libreoffice"
    tmp_dir = tempfile.mkdtemp()
    cmd = [
        soffice_bin,
        "--headless",
        "--convert-to",
        "xlsx",
        "--outdir",
        tmp_dir,
        xlsx_path,
    ]
    res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=30)
    recalc_path = os.path.join(tmp_dir, os.path.basename(xlsx_path))
    if res.returncode != 0 or not os.path.exists(recalc_path):
        recalc_path = xlsx_path

    wb_val = openpyxl.load_workbook(recalc_path, data_only=True)
    if sheet_name not in wb_val.sheetnames:
        wb_val.close()
        return

    ws_val = wb_val[sheet_name]
    rows_to_hide = set()

    for start_r, end_r in row_ranges:
        for r in range(start_r, end_r + 1):
            val = ws_val.cell(row=r, column=item_col).value
            if val is None or str(val).strip() in ("", "-", "－", "0"):
                rows_to_hide.add(r)

    wb_val.close()

    if not rows_to_hide:
        return

    wb_edit = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws_edit = wb_edit[sheet_name]
    for r in rows_to_hide:
        ws_edit.row_dimensions[r].hidden = True

    wb_edit.save(xlsx_path)
    wb_edit.close()

@st.cache_data
def load_agencies_from_template() -> list[dict]:
    """template.xlsx の「販売代理店情報シート」から代理店一覧を読み込む（キャッシュ対応）"""
    if not os.path.exists(TEMPLATE_FILE):
        return []
    wb = openpyxl.load_workbook(TEMPLATE_FILE, read_only=True, data_only=True)
    if "販売代理店情報シート" not in wb.sheetnames:
        wb.close()
        return []
    ws = wb["販売代理店情報シート"]
    agencies = []
    for r_idx, row in enumerate(ws.iter_rows(min_row=2, max_col=11, values_only=True), start=2):
        name = row[1]  # B列: 販売代理店名
        if name is not None and str(name).strip() != "":
            agencies.append({
                "row": r_idx,
                "code": row[0] or "",
                "name": str(name).strip(),
                "dept": row[2] or "",
                "person": row[3] or "",
                "zip": row[4] or "",
                "address": row[5] or "",
                "building": row[6] or "",
                "mobile": row[7] or "",
                "tel": row[8] or "",
                "mail": row[9] or "",
                "ezix_rate": row[10] if row[10] is not None else 1.0,
            })
    wb.close()
    return agencies


def add_agency_to_template(data: dict):
    """template.xlsx の「販売代理店情報シート」の空いている行に追加して保存・GitHub同期"""
    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    ws = wb["販売代理店情報シート"]

    target_row = 2
    while ws.cell(target_row, 2).value is not None and str(ws.cell(target_row, 2).value).strip() != "":
        target_row += 1

    code = data.get("code") or f"A{target_row}"
    ws.cell(target_row, 1, code)
    ws.cell(target_row, 2, data["name"])
    ws.cell(target_row, 3, data["dept"])
    ws.cell(target_row, 4, data["person"])
    ws.cell(target_row, 5, data["zip"])
    ws.cell(target_row, 6, data["address"])
    ws.cell(target_row, 7, data["building"])
    ws.cell(target_row, 8, data["mobile"])
    ws.cell(target_row, 9, data["tel"])
    ws.cell(target_row, 10, data["mail"])
    ws.cell(target_row, 11, data["ezix_rate"])

    # ★ 一時ファイルに保存してから安全に差し替える
    tmp_path = TEMPLATE_FILE + ".tmp"
    wb.save(tmp_path)
    wb.close()
    os.replace(tmp_path, TEMPLATE_FILE)

    load_agencies_from_template.clear()
    sync_file_to_github(TEMPLATE_FILE, f"Add agency to template: {data['name']}")


def delete_agency_from_template(agency_name: str) -> bool:
    """template.xlsx の「販売代理店情報シート」から該当行を削除して保存・GitHub同期"""
    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    ws = wb["販売代理店情報シート"]

    target_row = None
    for r in range(2, ws.max_row + 1):
        val = ws.cell(r, 2).value
        if val is not None and str(val).strip() == agency_name:
            target_row = r
            break

    if target_row is None:
        wb.close()
        return False

    ws.delete_rows(target_row, 1)

    # ★ 一時ファイルに保存してから安全に差し替える
    tmp_path = TEMPLATE_FILE + ".tmp"
    wb.save(tmp_path)
    wb.close()
    os.replace(tmp_path, TEMPLATE_FILE)

    load_agencies_from_template.clear()
    sync_file_to_github(TEMPLATE_FILE, f"Delete agency from template: {agency_name}")
    return True

@st.cache_data
def load_requirement_items_from_template(template_path: str, sheet_name: str, _v: int = 2) -> list[dict]:
    """
    openpyxl で template.xlsx から要件確定シートの各項目・仕様選択肢・デフォルト数量を直接読み込む
    """
    if not os.path.exists(template_path):
        return []

    wb = openpyxl.load_workbook(template_path, read_only=True, data_only=False)
    if sheet_name not in wb.sheetnames or "原価一覧表" not in wb.sheetnames:
        wb.close()
        return []

    # 1. 原価一覧表から「仕様 → 項目名」「項目名 → 仕様リスト」を作成
    ws_cost = wb["原価一覧表"]
    spec_to_name = {}
    name_to_specs = {}
    for row in ws_cost.iter_rows(min_row=3, max_row=293, min_col=5, max_col=13, values_only=True):
        ev = row[0]   # E列: 項目名
        fv = row[1]   # F列: 仕様
        mv = row[8]   # M列: 仕様（端末系）
        ename = str(ev).strip() if ev is not None else ""
        if not ename:
            continue
        for sv in (fv, mv):
            if sv is not None and str(sv).strip() != "":
                s_str = str(sv)
                spec_to_name[s_str] = ename
                name_to_specs.setdefault(ename, [])
                if s_str not in name_to_specs[ename]:
                    name_to_specs[ename].append(s_str)

    # 2. 要件確定シートの19〜130行目を読み込み
    ws_req = wb[sheet_name]
    items = []
    current_category = "その他"
    for r_idx, row in enumerate(ws_req.iter_rows(min_row=19, max_row=130, min_col=3, max_col=36, values_only=True), start=19):
        c_val = row[0]    # C列: 区分
        e_val = row[2]    # E列: 項目
        q_val = row[14]   # Q列: 仕様
        aj_val = row[33]  # AJ列: 数量

        if c_val is not None and str(c_val).strip() != "":
            current_category = str(c_val).strip()

        default_spec = str(q_val) if q_val is not None else ""
        if not default_spec.strip():
            continue

        # E列は数式(=IF...)のことが多いので、数式なら原価一覧表から項目名を逆引きする
        if e_val is not None and not str(e_val).startswith("="):
            item_name = str(e_val).strip()
        else:
            item_name = spec_to_name.get(default_spec, f"項目(行{r_idx})")

        opts = name_to_specs.get(item_name, [default_spec])
        if default_spec not in opts:
            opts = [default_spec] + list(opts)

        is_formula_qty = isinstance(aj_val, str) and aj_val.startswith("=")
        items.append({
            "row": r_idx,
            "category": current_category,
            "name": item_name,
            "default_spec": default_spec,
            "options": opts,
            "default_qty": None if is_formula_qty else aj_val,
            "is_formula_qty": is_formula_qty,
        })

    wb.close()
    return items

def polish_quote_sheet_layout(ws_q):
    """
    見積書シート案（機器類あり / なし）の見切れ防止・型式インデント・
    保守費（3枚目）の割引数式ズレを自動補正する
    """
    # 1. 見切れやすい列の幅を少し広げる
    col_adjustments = {
        "B": 16.5,  # 項目（左）
        "C": 24.0,  # 項目（右）
        "D": 36.0,  # 型式
        "J": 12.0,  # 単価（左）
        "K": 14.5,  # 単価（右）
        "L": 18.5,  # 合計金額
        "N": 18.0,  # 卸単価
        "O": 20.0,  # 卸合計金額
    }
    for col_letter, min_width in col_adjustments.items():
        current = ws_q.column_dimensions[col_letter].width or 0
        if current < min_width:
            ws_q.column_dimensions[col_letter].width = min_width

    # 2. 明細行のみ縮小表示（★ヘッダーの挨拶文・案件名などは除外して元の文字サイズを維持）
    detail_ranges = [
        (range(26, 76), 4),    # 1枚目明細（型式はD列=4）
        (range(110, 155), 4),  # 2枚目明細（型式はD列=4）
        (range(194, 204), 3),  # 3枚目明細（型式はC列=3）
    ]
    for r_range, spec_col in detail_ranges:
        for r in r_range:
            for c in range(2, 17):  # B〜P列
                cell = ws_q.cell(r, c)
                if cell.value is None:
                    continue
                al = copy(cell.alignment) if cell.alignment else Alignment()
                al.wrap_text = False
                al.shrink_to_fit = True
                # ★ 項目列(B列=2)と型式列(spec_col)の左側に余白を開ける（総合計行は除く）
                if c in (2, spec_col) and r not in (75, 154, 203):
                    al.indent = 1
                cell.alignment = al

    # 3. 作成日・担当者欄だけ個別に縮小表示（見切れ防止）
    for ref in ("L3", "L4", "J19", "J20", "J21", "L87", "L88", "J103", "J104", "J105", "L173", "L174", "J187", "J188", "J189"):
        cell = ws_q[ref]
        if cell.value is not None:
            al = copy(cell.alignment) if cell.alignment else Alignment()
            al.wrap_text = False
            al.shrink_to_fit = True
            cell.alignment = al

    # 4. 3枚目（保守費）の割引セル I202 が2枚目の初期費合計を参照しているバグを補正
    i202_val = ws_q["I202"].value
    if isinstance(i202_val, str) and "SUM(L105:L152)" in i202_val:
        ws_q["I202"].value = i202_val.replace("SUM(L105:L152)", "SUM(K194:K201)")

JST = timezone(timedelta(hours=9))

def now_jst() -> datetime:
    return datetime.now(JST)

def generate_next_project_code() -> str:
    """MH-YYMMDD-NN 形式で、その日の次の連番を自動生成する"""
    prefix = f"MH-{now_jst().strftime('%y%m%d')}-"
    records = load_history()
    max_seq = 0
    for r in records:
        code = str(r.get("project_code", ""))
        if code.startswith(prefix):
            tail = code[len(prefix):]
            if tail.isdigit():
                max_seq = max(max_seq, int(tail))
    return f"{prefix}{max_seq + 1:02d}"

def add_allocation_summary_sheet(wb, alloc_sheet_name: str):
    """
    按分表シート（機器類あり / なし）の数値を自動参照し、
    提案書用の「按分表まとめ」シート（システムのみ／床頭台など含む）を新規作成する
    """
    summary_name = "按分表まとめ"
    if summary_name in wb.sheetnames:
        del wb[summary_name]
    ws = wb.create_sheet(title=summary_name)
    ws.views.sheetView[0].showGridLines = False

    # 列幅設定（左ブロック: B〜F、中央余白: G、右ブロック: H〜L）
    col_widths = {
        "A": 3, "B": 18, "C": 16, "D": 6, "E": 16, "F": 12,
        "G": 5,
        "H": 18, "I": 16, "J": 6, "K": 16, "L": 12,
    }
    for col_l, w in col_widths.items():
        ws.column_dimensions[col_l].width = w

    # スタイル定義
    navy = "1F4E79"
    orange = "E67E22"
    red_title = "C00000"
    thin_side = Side(style="medium", color=navy)
    orange_line = Side(style="thin", color=orange)

    f_title_red = Font(name="Meiryo", size=13, bold=True, color=red_title)
    f_title_blue = Font(name="Meiryo", size=12, bold=True, color=navy)
    f_sec = Font(name="Meiryo", size=11, bold=True, color="333333")
    f_normal = Font(name="Meiryo", size=10, color="333333")
    f_bold = Font(name="Meiryo", size=10, bold=True, color="333333")
    f_num_big = Font(name="Meiryo", size=15, bold=True, color=orange)
    f_num_mid = Font(name="Meiryo", size=13, bold=True, color=orange)
    f_note = Font(name="Meiryo", size=9, color="555555")

    def draw_box(min_r, max_r, min_c, max_c):
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                ws.cell(r, c).border = Border(
                    top=thin_side if r == min_r else None,
                    bottom=thin_side if r == max_r else None,
                    left=thin_side if c == min_c else None,
                    right=thin_side if c == max_c else None,
                )

    s = f"'{alloc_sheet_name}'"

    blocks = [
        # (開始列, 番号, ラベル, 病床, 同意率, 契約月, 初期税込, リース率, リース税込, ランニング税込, レンタル合計税込, 日額切上, 日額小数)
        (2, "6-4", "システムのみ", f"{s}!O3", f"{s}!Q3", f"{s}!H11", f"{s}!AC13", f"{s}!H12", f"{s}!AC17", f"{s}!AC18", f"{s}!H24", f"{s}!H21", f"{s}!K19"),
        (8, "6-6", "床頭台など含む", f"{s}!AX3", f"{s}!AZ3", f"{s}!AQ11", f"{s}!BL13", f"{s}!AQ12", f"{s}!BL17", f"{s}!BL18", f"{s}!AQ24", f"{s}!AQ21", f"{s}!AT19"),
    ]

    for c0, no_str, label, c_bed, c_rate, c_mon, c_init, c_lrate, c_lease, c_run, c_tot, c_day, c_day_raw in blocks:
        # タイトル行（Row 2）
        ws.row_dimensions[2].height = 26
        ws.cell(2, c0, f"{no_str}  導入について").font = f_title_red
        ws.merge_cells(start_row=2, start_column=c0 + 1, end_row=2, end_column=c0 + 4)
        t_cell = ws.cell(2, c0 + 1, f'="（{label} "&{c_bed}&"床 "&({c_mon}/12)&"年レンタル費用）"')
        t_cell.font = f_title_blue
        t_cell.alignment = Alignment(horizontal="left", vertical="center")

        # --- 上段ボックス：レンタル費用（Row 4〜10） ---
        draw_box(4, 10, c0, c0 + 4)
        for r in range(4, 11):
            ws.row_dimensions[r].height = 24

        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 4)
        ws.cell(4, c0, "レンタル費用").font = f_sec
        ws.cell(4, c0).alignment = Alignment(horizontal="left", vertical="center", indent=1)

        # Row 5: 初期費用見出し / リース費部分 / 約〇〇万円/月
        ws.cell(5, c0, "初期費用（税込）").font = f_normal
        ws.cell(5, c0).alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws.cell(5, c0 + 1, f'="リース費部分 "&TEXT({c_lrate},"0.000%")').font = f_bold
        ws.cell(5, c0 + 1).alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(5, c0 + 2, "＝").font = f_bold
        ws.cell(5, c0 + 2).alignment = Alignment(horizontal="center", vertical="center")

        c_l_val = ws.cell(5, c0 + 3, f'=ROUND({c_lease}/10000,0)')
        c_l_val.font = f_num_mid
        c_l_val.number_format = '"約 "#,##0'
        c_l_val.alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(5, c0 + 4, "万円/月").font = f_bold
        ws.cell(5, c0 + 4).alignment = Alignment(horizontal="left", vertical="center")

        # Row 6: 初期費用金額（万円）
        c_i_val = ws.cell(6, c0, f'=ROUND({c_init}/10000,0)')
        c_i_val.font = f_num_mid
        c_i_val.number_format = '#,##0"万円"'
        c_i_val.alignment = Alignment(horizontal="center", vertical="center")

        # Row 7: + ランニング費用（税込） = 約〇〇万円/月
        ws.cell(7, c0 + 1, "＋  ランニング費用（税込）").font = f_bold
        ws.cell(7, c0 + 1).alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(7, c0 + 2, "＝").font = f_bold
        ws.cell(7, c0 + 2).alignment = Alignment(horizontal="center", vertical="center")

        c_r_val = ws.cell(7, c0 + 3, f'=ROUND({c_run}/10000,0)')
        c_r_val.font = f_num_mid
        c_r_val.number_format = '"約 "#,##0'
        c_r_val.alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(7, c0 + 4, "万円/月").font = f_bold
        ws.cell(7, c0 + 4).alignment = Alignment(horizontal="left", vertical="center")

        # Row 8: 区切り線（オレンジ）
        ws.row_dimensions[8].height = 8
        for cc in range(c0 + 1, c0 + 5):
            b = ws.cell(8, cc).border
            ws.cell(8, cc).border = Border(
                bottom=orange_line,
                left=b.left, right=b.right, top=b.top,
            )

        # Row 9: ※消費税10%で計算 / 合計 約〇〇万円/月
        ws.cell(9, c0, "※消費税10%で計算").font = f_note
        ws.cell(9, c0).alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c_t_val = ws.cell(9, c0 + 3, f'=ROUND({c_tot}/10000,0)')
        c_t_val.font = f_num_big
        c_t_val.number_format = '"約 "#,##0'
        c_t_val.alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(9, c0 + 4, "万円/月").font = f_bold
        ws.cell(9, c0 + 4).alignment = Alignment(horizontal="left", vertical="center")

        # --- 下段ボックス：1人あたり費用（Row 12〜16） ---
        draw_box(12, 16, c0, c0 + 4)
        for r in range(12, 17):
            ws.row_dimensions[r].height = 24

        ws.merge_cells(start_row=12, start_column=c0, end_row=12, end_column=c0 + 4)
        ws.cell(12, c0, "1人あたり費用（日額・税込）").font = f_sec
        ws.cell(12, c0).alignment = Alignment(horizontal="center", vertical="center")

        # Row 14: 同意率 / 日額（オレンジ大文字）
        ws.merge_cells(start_row=14, start_column=c0, end_row=14, end_column=c0 + 1)
        rate_cell = ws.cell(14, c0, f'="同意率："&{c_bed}&"床の"&TEXT({c_rate},"0%")&"（"&INT({c_bed}*{c_rate})&"床）と想定"')
        rate_cell.font = f_normal
        rate_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c_d_val = ws.cell(14, c0 + 2, f'={c_day}')
        c_d_val.font = Font(name="Meiryo", size=18, bold=True, color=orange)
        c_d_val.number_format = '#,##0'
        c_d_val.alignment = Alignment(horizontal="right", vertical="center")

        ws.merge_cells(start_row=14, start_column=c0 + 3, end_row=14, end_column=c0 + 4)
        ws.cell(14, c0 + 3, "円 / 1日1人あたり").font = f_bold
        ws.cell(14, c0 + 3).alignment = Alignment(horizontal="left", vertical="center")

        # Row 15: 計算式内訳
        ws.merge_cells(start_row=15, start_column=c0 + 1, end_row=15, end_column=c0 + 4)
        calc_cell = ws.cell(
            15, c0 + 1,
            f'=ROUND({c_tot}/10000,0)&"万円 ÷ "&INT({c_bed}*{c_rate})&"床 ÷ 30日 ＝ "&TEXT({c_day_raw},"0.000")'
        )
        calc_cell.font = f_note
        calc_cell.alignment = Alignment(horizontal="right", vertical="center")
# ------------------------------------------
# 0. マスタ設定 & 履歴管理関数
# ------------------------------------------
DEFAULT_CONFIG = {
    "install_team_size": 3,
    "install_units_per_day": 50,
    "worker_daily_wage": 35000,
    "shipping_unit_cost": 2500,
    "shipping_base_charge": 50000,
    "kitting_unit_cost": 8000,
    "hardware_unit_cost": 45000,
    "license_unit_cost": 15000,
    "server_onprem_cost": 500000,
    "server_cloud_cost": 200000,
    "agencies": [
        "東邦薬品株式会社",
        "フランスベッド株式会社",
        "株式会社イノメディックス",
        "株式会社エジックス",
    ],
    "quote_staffs": [
        {"name": "高山仁惣", "tel": "070-7568-7804", "mail": "takayama@ezix-inc.com"},
    ],
}

def load_config():
    if not os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(DEFAULT_CONFIG, f, ensure_ascii=False, indent=2)
        return DEFAULT_CONFIG.copy()
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        cfg = json.load(f)
        for k, v in DEFAULT_CONFIG.items():
            if k not in cfg:
                cfg[k] = v
        return cfg

def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    sync_file_to_github(CONFIG_FILE, "Update master_config.json")

config = load_config()

def load_history():
    if not os.path.exists(HISTORY_LOG_FILE):
        return []
    try:
        with open(HISTORY_LOG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []

def add_history_record(record):
    records = load_history()
    records.insert(0, record)
    with open(HISTORY_LOG_FILE, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)
    sync_file_to_github(HISTORY_LOG_FILE, f"Add history: {record.get('project_code', '')}")

def safe_set_cell(ws, coord: str, value):
    cell = ws[coord]
    if isinstance(cell, MergedCell):
        for merged_range in ws.merged_cells.ranges:
            if coord in merged_range:
                ws.cell(row=merged_range.min_row, column=merged_range.min_col, value=value)
                return
    else:
        cell.value = value

# ------------------------------------------
# 1. ユーザー管理
# ------------------------------------------
def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()

def normalize_role(raw_role: str) -> str:
    if raw_role in ["admin", "internal_admin", "社内（管理者）"]:
        return "internal_admin"
    if raw_role in ["agency", "販売代理店"]:
        return "agency"
    return "internal_user"

def load_users() -> dict:
    default_users = {
        "admin@ezix.co.jp": {
            "user_id": "admin@ezix.co.jp",
            "user_name": "社内 管理者",
            "department": "管理",
            "role": "internal_admin",
            "password_hash": hash_password("admin1234")
        },
        "staff@ezix.co.jp": {
            "user_id": "staff@ezix.co.jp",
            "user_name": "社内 営業担当",
            "department": "営業",
            "role": "internal_user",
            "password_hash": hash_password("staff1234")
        },
        "agency@partner.co.jp": {
            "user_id": "agency@partner.co.jp",
            "user_name": "代理店 担当者",
            "department": "販売店",
            "role": "agency",
            "password_hash": hash_password("agency1234")
        }
    }
    
    if not os.path.exists(USER_DB_FILE) or os.path.getsize(USER_DB_FILE) == 0:
        with open(USER_DB_FILE, "w", encoding="utf-8") as f:
            json.dump(default_users, f, ensure_ascii=False, indent=2)
        return default_users
        
    try:
        with open(USER_DB_FILE, "r", encoding="utf-8") as f:
            users = json.load(f)
    except json.JSONDecodeError:
        with open(USER_DB_FILE, "w", encoding="utf-8") as f:
            json.dump(default_users, f, ensure_ascii=False, indent=2)
        return default_users

    updated = False
    if "admin@ezix.co.jp" in users and users["admin@ezix.co.jp"].get("role") != "internal_admin":
        users["admin@ezix.co.jp"]["role"] = "internal_admin"
        updated = True
    for k, v in default_users.items():
        if k not in users:
            users[k] = v
            updated = True
    if updated:
        with open(USER_DB_FILE, "w", encoding="utf-8") as fw:
            json.dump(users, fw, ensure_ascii=False, indent=2)
    return users

def save_users(users: dict):
    with open(USER_DB_FILE, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=2)
    sync_file_to_github(USER_DB_FILE, "Update users.json")

users = load_users()

if "logged_in_user" not in st.session_state:
    st.session_state["logged_in_user"] = None
if "current_page" not in st.session_state:
    st.session_state["current_page"] = "menu"
if "corp_auto_address" not in st.session_state:
    st.session_state["corp_auto_address"] = ""
if "hosp_auto_address" not in st.session_state:
    st.session_state["hosp_auto_address"] = ""

# 郵便番号検索
def fetch_address_corp():
    raw_zip = st.session_state.get("corp_zip_input", "")
    zip_clean = re.sub(r"\D", "", raw_zip)
    if len(zip_clean) == 7:
        url = f"https://zipcloud.ibsnet.co.jp/api/search?zipcode={zip_clean}"
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=3) as res:
                data = json.loads(res.read().decode("utf-8"))
                if data.get("results"):
                    item = data["results"][0]
                    st.session_state["corp_auto_address"] = f"{item['address1']}{item['address2']}{item['address3']}"
                else:
                    st.toast("該当する住所が見つかりませんでした。")
        except Exception:
            st.toast("住所の取得に失敗しました。")

def fetch_address_hosp():
    raw_zip = st.session_state.get("hosp_zip_input", "")
    zip_clean = re.sub(r"\D", "", raw_zip)
    if len(zip_clean) == 7:
        url = f"https://zipcloud.ibsnet.co.jp/api/search?zipcode={zip_clean}"
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=3) as res:
                data = json.loads(res.read().decode("utf-8"))
                if data.get("results"):
                    item = data["results"][0]
                    st.session_state["hosp_auto_address"] = f"{item['address1']}{item['address2']}{item['address3']}"
                else:
                    st.toast("該当する住所が見つかりませんでした。")
        except Exception:
            st.toast("住所の取得に失敗しました。")

# ------------------------------------------
# 2. ログイン画面
# ------------------------------------------
if st.session_state["logged_in_user"] is None:
    st.title("HOSPIT Orbit / Navigation")
    st.markdown("##### Delivering Joy and Inspiration to Every User")
    st.caption("アカウント権限に応じて社内ポータルまたは販売代理店ポータルへ遷移します。")

    col_log, _ = st.columns([1, 1])
    with col_log:
        with st.form("login_form"):
            login_email = st.text_input("ID（メールアドレス）")
            login_password = st.text_input("パスワード", type="password")
            submit_login = st.form_submit_button("ログイン", type="primary")

        if submit_login:
            if login_email in users and users[login_email]["password_hash"] == hash_password(login_password):
                st.session_state["logged_in_user"] = users[login_email]
                st.session_state["current_page"] = "menu"
                st.rerun()
            else:
                st.error("IDまたはパスワードが正しくありません。")

    with st.expander("テスト用アカウント一覧"):
        st.write("1. 社内管理者: admin@ezix.co.jp / admin1234")
        st.write("2. 社内一般: staff@ezix.co.jp / staff1234")
        st.write("3. 販売代理店: agency@partner.co.jp / agency1234")
    st.stop()

# ------------------------------------------
# 3. 共通ヘッダー
# ------------------------------------------
user = st.session_state["logged_in_user"]
role = normalize_role(user.get("role", "internal_user"))

head_col1, head_col2 = st.columns([4, 1])
with head_col1:
    role_label = {
        "internal_admin": "【社内・管理者】",
        "internal_user": "【社内】",
        "agency": "【販売代理店】"
    }.get(role, "")
    st.write(f"{role_label} {user['user_name']} さん（{user.get('department', '')}）")
with head_col2:
    if st.button("ログアウト"):
        st.session_state["logged_in_user"] = None
        st.session_state["current_page"] = "menu"
        st.rerun()

st.divider()

# ------------------------------------------
# 4. 管理者専用サイドバー
# ------------------------------------------
if role == "internal_admin":
    with st.sidebar:
        st.header("管理者専用メニュー")

        if st.button("原価一覧（単価・根拠・項目追加）", use_container_width=True):
            st.session_state["current_page"] = "cost_master"
            st.rerun()

        with st.expander("販売代理店マスタ管理（template直接反映）", expanded=False):
            tpl_agencies = load_agencies_from_template()

            # ★ enter_to_submit=False で Enterキーによる勝手な送信を防ぐ（ボタン押下のみで確定）
            with st.form("admin_agency_add_form", clear_on_submit=True, enter_to_submit=False):
                st.caption("【新規追加】")
                ag_code = st.text_input("販売代理店コード（任意・例：S）")
                ag_name = st.text_input("販売代理店名（必須）")
                ag_dept = st.text_input("担当部署")
                ag_person = st.text_input("担当者")
                ag_zip = st.text_input("郵便番号（例：100-0001）")
                ag_addr = st.text_input("住所")
                ag_bldg = st.text_input("ビル名")
                ag_mobile = st.text_input("携帯電話")
                ag_tel = st.text_input("会社電話")
                ag_mail = st.text_input("Mail")
                ag_rate = st.number_input("エジックスの割合（例：0.87 / 1.0）", min_value=0.0, max_value=1.0, value=0.90, step=0.01, format="%.2f")
                submit_add_ag = st.form_submit_button("templateに追加", type="primary")

            if submit_add_ag:
                if not ag_name.strip():
                    st.warning("販売代理店名は必須です。")
                elif any(a["name"] == ag_name.strip() for a in tpl_agencies):
                    st.error("同じ名前の代理店がすでに登録されています。")
                else:
                    add_agency_to_template({
                        "code": ag_code.strip(),
                        "name": ag_name.strip(),
                        "dept": ag_dept.strip(),
                        "person": ag_person.strip(),
                        "zip": ag_zip.strip(),
                        "address": ag_addr.strip(),
                        "building": ag_bldg.strip(),
                        "mobile": ag_mobile.strip(),
                        "tel": ag_tel.strip(),
                        "mail": ag_mail.strip(),
                        "ezix_rate": ag_rate,
                    })
                    st.success(f"「{ag_name.strip()}」を template.xlsx に追加しました。")
                    st.rerun()

            st.divider()
            st.caption("【削除】")
            if tpl_agencies:
                del_ag_name = st.selectbox("削除する販売代理店", [a["name"] for a in tpl_agencies], key="del_tpl_ag")

                # ★ 2段階確認：1回目のボタンで確認状態にする
                if st.button("templateから削除", type="secondary"):
                    if len(tpl_agencies) <= 1:
                        st.warning("最低1社は残す必要があります。")
                    else:
                        st.session_state["confirm_del_agency"] = del_ag_name

                # ★ 確認状態になっているときだけ「本当に削除していいですか？」を表示
                target_del = st.session_state.get("confirm_del_agency")
                if target_del:
                    st.warning(f"「{target_del}」を本当に削除してもよろしいですか？")
                    c_del1, c_del2 = st.columns(2)
                    with c_del1:
                        if st.button("はい、削除する", type="primary", use_container_width=True):
                            st.session_state.pop("confirm_del_agency", None)
                            if delete_agency_from_template(target_del):
                                st.success(f"「{target_del}」を削除しました。")
                                st.rerun()
                    with c_del2:
                        if st.button("キャンセル", use_container_width=True):
                            st.session_state.pop("confirm_del_agency", None)
                            st.rerun()

        with st.expander("見積書 担当者マスタ（追加・削除）", expanded=False):
            staffs = config.get("quote_staffs", [])
            with st.form("admin_staff_add_form", clear_on_submit=True):
                s_name = st.text_input("担当者名（例：高山仁惣）")
                s_tel = st.text_input("直通電話（例：070-7568-7804）")
                s_mail = st.text_input("Mail（例：takayama@ezix-inc.com）")
                if st.form_submit_button("担当者を追加", type="primary"):
                    if not s_name.strip():
                        st.warning("担当者名を入力してください。")
                    else:
                        staffs.append({"name": s_name.strip(), "tel": s_tel.strip(), "mail": s_mail.strip()})
                        config["quote_staffs"] = staffs
                        save_config(config)
                        st.success(f"「{s_name}」を追加しました。")
                        st.rerun()

            if staffs:
                staff_names = [s["name"] for s in staffs]
                del_s = st.selectbox("削除する担当者を選択", staff_names, key="del_staff_select")
                if st.button("選択した担当者を削除"):
                    if len(staffs) <= 1:
                        st.warning("最低1名は残す必要があります。")
                    else:
                        config["quote_staffs"] = [s for s in staffs if s["name"] != del_s]
                        save_config(config)
                        st.success(f"「{del_s}」を削除しました。")
                        st.rerun()

        with st.expander("アカウント発行・権限設定", expanded=False):
            with st.form("admin_user_reg_form"):
                new_name = st.text_input("氏名")
                new_dept = st.text_input("担当部署 / 販売代理店名")
                new_role_select = st.selectbox("権限区分", ["社内（一般）", "社内（管理者）", "販売代理店"])
                new_email = st.text_input("ID（メールアドレス）")
                new_pw = st.text_input("初期パスワード", type="password")
                submit_reg = st.form_submit_button("アカウントを発行", type="primary")

            if submit_reg:
                role_map = {"社内（管理者）": "internal_admin", "社内（一般）": "internal_user", "販売代理店": "agency"}
                if not new_name or not new_email or not new_pw:
                    st.warning("必須項目を入力してください。")
                elif new_email in users:
                    st.error("このIDは既に登録されています。")
                else:
                    users[new_email] = {
                        "user_id": new_email,
                        "user_name": new_name,
                        "department": new_dept,
                        "role": role_map[new_role_select],
                        "password_hash": hash_password(new_pw),
                        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    }
                    save_users(users)
                    st.success(f"{new_name} さんのアカウントを発行しました。")
                    st.rerun()

            st.divider()
            st.caption("【登録済みアカウント】")
            for uid, udata in users.items():
                r_tag = normalize_role(udata.get("role", ""))
                st.text(f"・{udata['user_name']} [{r_tag}]\n  ID: {uid}")


# ------------------------------------------
# 5. 画面ルーティング
# ------------------------------------------
if role in ["internal_admin", "internal_user"]:
    if st.session_state["current_page"] == "cost_master" and role == "internal_admin":
        render_cost_master_page()

    elif st.session_state["current_page"] == "menu":
        st.subheader("エジックス社内ポータル")
        st.write("実行したい業務を選択してください。")

        m_col1, m_col2 = st.columns(2)
        with m_col1:
            with st.container(border=True):
                st.markdown("### 案件管理")
                st.write("申請された案件の確認、ステージ進捗管理、決定途プロセスの追跡")
                st.caption("未処理の新規申請: 2 件")
                if st.button("案件管理を開く", use_container_width=True):
                    st.session_state["current_page"] = "project_mgmt"
                    st.rerun()

        with m_col2:
            with st.container(border=True):
                st.markdown("### 試算書管理")
                st.write("病院向け・代理店向け試算書の作成、Excel/PDF帳票出力、履歴管理")
                st.caption("最新テンプレート連動（Linux/LibreOffice対応版）")
                if st.button("試算書管理を開く", type="primary", use_container_width=True):
                    st.session_state["current_page"] = "estimate_mgmt"
                    st.rerun()

    elif st.session_state["current_page"] == "project_mgmt":
        if role in ["internal_admin", "internal_user"]:
            # ★追加：原価一覧ページが選ばれているとき
            if st.session_state["current_page"] == "cost_master" and role == "internal_admin":
                render_cost_master_page()

            elif st.session_state["current_page"] == "menu":
                st.subheader("エジックス社内ポータル")
        if st.button("← 社内メニューへ戻る"):
            st.session_state["current_page"] = "menu"
            st.rerun()
        st.title("案件管理")
        st.info("申請案件一覧、ステージ管理（決定途プロセス、課題調査など）を実装する画面です。")

    elif st.session_state["current_page"] == "estimate_mgmt":
        if st.button("← 社内メニューへ戻る"):
            st.session_state["current_page"] = "menu"
            st.rerun()
        
        st.title("試算書管理")
        # ★ 履歴からの読み込み予約があれば、タブ（入力欄）を描画する前に session_state へ反映する
        if "pending_edit_draft" in st.session_state:
            rec = st.session_state.pop("pending_edit_draft")
            st.session_state["edit_draft"] = rec
            st.session_state["in_project_code"] = rec.get("project_code", "")

            if rec.get("agency_name"):
                st.session_state["in_agency_name"] = rec["agency_name"]
            if rec.get("staff_name"):
                st.session_state["in_staff_name"] = rec["staff_name"]

            st.session_state["in_corp_name"] = rec.get("corp_name", "")
            st.session_state["corp_zip_input"] = rec.get("corp_zip", "")
            st.session_state["corp_auto_address"] = rec.get("corp_address", "")
            st.session_state["in_facility_name"] = rec.get("facility_name", "")
            st.session_state["hosp_zip_input"] = rec.get("facility_zip", "")
            st.session_state["hosp_auto_address"] = rec.get("facility_address", "")

            if rec.get("scheme_type") in ["販売代理店経由（機器類なし）", "病院直販（機器類あり）"]:
                st.session_state["scheme_type"] = rec["scheme_type"]

            st.session_state["in_bed_count"] = int(rec.get("bed_count", 100))
            if rec.get("server_type") in ["オンプレ", "クラウド"]:
                st.session_state["in_server_type"] = rec["server_type"]
            if rec.get("contract_years") in ["6年", "7年"]:
                st.session_state["in_contract_years"] = rec["contract_years"]

            st.session_state["in_agreement_rate"] = float(rec.get("agreement_rate", 85.0))
            st.session_state["has_discount"] = bool(rec.get("has_discount", False))

            d_type = rec.get("discount_type", "割合（%）")
            if d_type in ["割合（%）", "金額（円）"]:
                st.session_state["discount_type"] = d_type
                if d_type == "割合（%）":
                    st.session_state["discount_rate"] = float(rec.get("discount_value", 10.0))
                else:
                    st.session_state["discount_amount"] = int(rec.get("discount_value", 50000))

            st.session_state["in_fee_sys_2"] = int(rec.get("fee_sys_2", 320))
            st.session_state["in_fee_fa_2"] = int(rec.get("fee_fa_2", 480))
            st.session_state["in_fee_sys_3"] = int(rec.get("fee_sys_3", 500))
            st.session_state["in_fee_fa_3"] = int(rec.get("fee_fa_3", 500))

            st.toast("履歴の条件を読み込みました！「試算・見積作成」タブを開いて編集してください。")

        tab_create, tab_history = st.tabs(["試算・見積作成", "過去の試算・提出履歴"])
        
        # ------------------------------------------
        # タブ1: 試算・見積作成
        # ------------------------------------------
        
        with tab_create:
            draft = st.session_state.get("edit_draft", {})
            if draft:
                st.info(f"履歴（{draft.get('project_code', '')} / {draft.get('facility_name', '')}）の条件を読み込み中です。")
                if st.button("読み込みをクリアして新規作成に戻す"):
                    st.session_state.pop("edit_draft", None)
                    st.session_state["corp_auto_address"] = ""
                    st.session_state["hosp_auto_address"] = ""
                    st.rerun()
            col_proj, col_agency = st.columns(2)
            with col_proj:
                st.subheader("1. 案件基本情報")
                today_str = datetime.now().strftime("%Y%m%d")
                default_proj_code = generate_next_project_code()
                project_code = st.text_input("案件番号", value=default_proj_code, key="in_project_code")
                created_date = st.date_input("作成日", value=datetime.today())
                staffs = config.get("quote_staffs", [{"name": "高山仁惣", "tel": "070-7568-7804", "mail": "takayama@ezix-inc.com"}])
                selected_staff_name = st.selectbox("見積書 担当者", [s["name"] for s in staffs], key="in_staff_name")
                selected_staff = next((s for s in staffs if s["name"] == selected_staff_name), staffs[0])

            with col_agency:
                st.subheader("2. 販売代理店情報")
                tpl_agencies = load_agencies_from_template()
                agency_options = [a["name"] for a in tpl_agencies] if tpl_agencies else ["株式会社エジックス"]
                agency_name = st.selectbox("販売代理店名", agency_options,key="in_agency_name")

            st.divider()
            st.subheader("3. 法人・施設情報")
            
            col_corp, col_fac = st.columns(2)
            with col_corp:
                st.markdown("##### 【法人情報】")
                corp_name = st.text_input("法人名", placeholder="例：医療法人 〇〇会",key="in_corp_name")
                corp_zip = st.text_input("法人 郵便番号", placeholder="例：1000001", key="corp_zip_input", on_change=fetch_address_corp)
                corp_address = st.text_input("法人 住所", value=st.session_state["corp_auto_address"])

            with col_fac:
                st.markdown("##### 【施設情報】")
                facility_name = st.text_input("施設名", placeholder="例：〇〇病院",key="in_facility_name")
                facility_zip = st.text_input("施設 郵便番号", placeholder="例：1000001", key="hosp_zip_input", on_change=fetch_address_hosp)
                facility_address = st.text_input("施設 住所", value=st.session_state["hosp_auto_address"])

            st.divider()
            st.subheader("4. 試算条件")
            col_cond1, col_cond2 = st.columns(2)
            with col_cond1:
                scheme_type = st.radio(
                    "販売スキーム（機器類の有無）を選択",
                    options=[
                        "販売代理店経由（機器類なし）",
                        "病院直販（機器類あり）",
                    ],
                    horizontal=True,
                    key="scheme_type",
                )

                is_dealer_scheme = (scheme_type == "販売代理店経由（機器類なし）")
                bed_count = st.number_input("病床数", min_value=1, value=100, step=1, key="in_bed_count")

            with col_cond2:
                server_type = st.selectbox("サーバータイプ", ["オンプレ", "クラウド"],key="in_server_type")
                contract_years = st.selectbox("契約期間", ["6年", "7年"],key="in_contract_years")
                agreement_rate = st.number_input(
                    "稼働率（同意率）（%）",
                    min_value=0.0,
                    max_value=100.0,
                    value=85.0,
                    step=1.0,
                    format="%.1f",
                    key="in_agreement_rate"
                    )

            st.markdown("#### 按分表：患者負担料金（日額・円）")
            p_col1, p_col2, p_col3, p_col4 = st.columns(4)
            with p_col1:
                fee_sys_2 = st.number_input("方式②（システムのみ）", min_value=0, value=320, step=10,key="in_fee_sys_2")
            with p_col2:
                fee_fa_2 = st.number_input("方式②（床頭台含む）", min_value=0, value=480, step=10,key="in_fee_fa_2")
            with p_col3:
                fee_sys_3 = st.number_input("方式③（システムのみ）", min_value=0, value=500, step=10,key="in_fee_sys_3")
            with p_col4:
                fee_fa_3 = st.number_input("方式③（床頭台含む）", min_value=0, value=500, step=10,key="in_fee_fa_3")

            # --- 値引き設定の入力UI ---
            st.markdown("#### 値引き設定")
            has_discount = st.checkbox("値引きを適用する", value=False, key="has_discount")

            discount_type = "なし"
            discount_value = 0

            if has_discount:
                d_col1, d_col2 = st.columns(2)
                with d_col1:
                    discount_type = st.radio(
                        "値引き方法",
                        options=["割合（%）", "金額（円）"],
                        horizontal=True,
                        key="discount_type",
                    )
                with d_col2:
                    if discount_type == "割合（%）":
                        discount_value = st.number_input(
                            "値引き率（%）",
                            min_value=0.0,
                            max_value=100.0,
                            value=10.0,
                            step=1.0,
                            key="discount_rate",
                        )
                    else:
                        discount_value = st.number_input(
                            "値引き金額（円・税抜）",
                            min_value=0,
                            value=50000,
                            step=10000,
                            key="discount_amount",
                        )

            # --- 各項目（仕様・個数）のカスタマイズUI ---
            st.markdown("#### 各項目・個数の詳細設定")
            customize_items = st.checkbox("各項目の仕様・個数を個別に変更する", value=False, key="customize_items")

            custom_item_overrides = {}  # {row_num: {"spec": ..., "qty": ...}}
            active_req_sheet = "要件確定シート（機器類なし）" if is_dealer_scheme else "要件確定シート（機器類あり）"

            if customize_items:
                req_items = load_requirement_items_from_template(TEMPLATE_FILE, active_req_sheet)
                st.caption("※「自動（数式）」の項目は空欄のままにすると病床数などから自動計算されます。数値を入力するとその個数で上書きされます。")

                # 区分ごとにグループ化して折りたたみ表示
                categories = []
                for it in req_items:
                    if it["category"] not in categories:
                        categories.append(it["category"])

                for cat in categories:
                    cat_items = [it for it in req_items if it["category"] == cat]
                    with st.expander(f"【{cat}】（{len(cat_items)}項目）", expanded=False):
                        for it in cat_items:
                            r = it["row"]
                            opts = ["（使用しない・空欄）"] + it["options"]
                            # デフォルト仕様が選択肢にあれば初期選択にする
                            if it["default_spec"] in opts:
                                def_idx = opts.index(it["default_spec"])
                            elif it["default_spec"] != "":
                                opts.append(it["default_spec"])
                                def_idx = opts.index(it["default_spec"])
                            else:
                                def_idx = 0

                            c_name, c_spec, c_qty = st.columns([2.2, 4.3, 1.5])
                            with c_name:
                                st.markdown(f"**{it['name']}**")
                            with c_spec:
                                sel_spec = st.selectbox(
                                    f"仕様_{r}",
                                    options=opts,
                                    index=def_idx,
                                    label_visibility="collapsed",
                                    key=f"item_spec_{active_req_sheet}_{r}",
                                )
                            with c_qty:
                                if it["is_formula_qty"]:
                                    qty_str = st.text_input(
                                        f"個数_{r}",
                                        value="",
                                        placeholder="自動(数式)",
                                        label_visibility="collapsed",
                                        key=f"item_qty_{active_req_sheet}_{r}",
                                    ).strip()
                                    qty_val = int(qty_str) if qty_str.isdigit() else None
                                else:
                                    try:
                                        def_q = int(float(it["default_qty"])) if it["default_qty"] not in (None, "") else 0
                                    except ValueError:
                                        def_q = 0
                                    qty_val = st.number_input(
                                        f"個数_{r}",
                                        min_value=0,
                                        value=def_q,
                                        step=1,
                                        label_visibility="collapsed",
                                        key=f"item_qty_{active_req_sheet}_{r}",
                                    )

                            spec_to_write = "" if sel_spec == "（使用しない・空欄）" else sel_spec
                            custom_item_overrides[r] = {
                                "spec": spec_to_write,
                                "spec_changed": (spec_to_write != it["default_spec"]),
                                "qty": qty_val,
                                "is_formula_qty": it["is_formula_qty"],
                            }

            # ------------------------------------------
            # 試算実行 & ファイル出力
            # ------------------------------------------
            st.divider()
            submitted = st.button("試算を実行してExcel・PDFを作成", type="primary")

            if submitted:
                if not corp_name or not facility_name:
                    st.warning("法人名と施設名は必須です。")
                elif not os.path.exists(TEMPLATE_FILE):
                    st.error(f"{TEMPLATE_FILE} が見つかりません。")
                else:
                    try:
                        with st.status("試算処理を実行中...", expanded=True) as status:
                            status.write("1/3 テンプレート読み込み & データ入力中...")
                            with open(TEMPLATE_FILE, "rb") as f_tpl:
                                template_bytes = io.BytesIO(f_tpl.read())

                            wb = openpyxl.load_workbook(template_bytes)

                            # 1. 要件確定シート（機器類あり）
                            if "要件確定シート（機器類あり）" in wb.sheetnames:
                                ws_input = wb["要件確定シート（機器類あり）"]
                            else:
                                ws_input = wb.active

                            safe_set_cell(ws_input, "F4", corp_name)
                            safe_set_cell(ws_input, "W4", corp_zip)
                            safe_set_cell(ws_input, "V5", corp_address)
                            safe_set_cell(ws_input, "F6", facility_name)
                            safe_set_cell(ws_input, "W6", facility_zip)
                            safe_set_cell(ws_input, "V7", facility_address)
                            safe_set_cell(ws_input, "V8", bed_count)
                            safe_set_cell(ws_input, "H10", server_type)
                            safe_set_cell(ws_input, "AL4", contract_years)
                            safe_set_cell(ws_input, "F13", agency_name)
                            safe_set_cell(ws_input, "AJ2", project_code)
                            safe_set_cell(ws_input, "AJ3", created_date)

                            # 2. 要件確定シート（機器類なし）
                            if "要件確定シート（機器類なし）" in wb.sheetnames:
                                ws_input2 = wb["要件確定シート（機器類なし）"]
                                safe_set_cell(ws_input2, "F4", corp_name)
                                safe_set_cell(ws_input2, "W4", corp_zip)
                                safe_set_cell(ws_input2, "V5", corp_address)
                                safe_set_cell(ws_input2, "F6", facility_name)
                                safe_set_cell(ws_input2, "W6", facility_zip)
                                safe_set_cell(ws_input2, "V7", facility_address)
                                safe_set_cell(ws_input2, "V8", bed_count)
                                safe_set_cell(ws_input2, "H10", server_type)
                                safe_set_cell(ws_input2, "AL4", contract_years)
                                safe_set_cell(ws_input2, "F13", agency_name)
                                safe_set_cell(ws_input2, "AJ2", project_code)
                                safe_set_cell(ws_input2, "AJ3", created_date)

                            # ★ 要件確定シートの見栄え・#N/A 補正（1ページ目）
                            for req_name, nhk_row in (("要件確定シート（機器類あり）", 71), ("要件確定シート（機器類なし）", 44)):
                                if req_name in wb.sheetnames:
                                    ws_r = wb[req_name]
                                    # ① 作成日(AJ3) の ### 防止
                                    al_d = copy(ws_r["AJ3"].alignment) if ws_r["AJ3"].alignment else Alignment()
                                    al_d.shrink_to_fit = True
                                    ws_r["AJ3"].alignment = al_d
                                    # ② ナースセンター(Z8) の改行を整える
                                    if ws_r["Z8"].value and "ナース" in str(ws_r["Z8"].value):
                                        ws_r["Z8"].value = "ナース\nセンター"
                                    # ③ NHK受信料の #N/A 防止（原価一覧表!F264 と常に一致させる）
                                    safe_set_cell(ws_r, f"Q{nhk_row}", "=原価一覧表!F264")

                            # ⑦ powerpoint用 シートの型式(C列)見切れ防止（MacBook等）
                            if "powerpoint用" in wb.sheetnames:
                                ws_ppt = wb["powerpoint用"]
                                ws_ppt.column_dimensions["C"].width = 62.0
                                header_or_total_rows = {34, 37, 38, 39, 40, 41, 79, 86, 87, 88, 89, 90, 99}
                                for r in range(6, 101):
                                    if r in header_or_total_rows:
                                        continue
                                    # B列(項目)とC列(型式)の両方に左揃え＋半角分の余白(indent=1)を適用
                                    for col_idx in (2, 3):
                                        cell_p = ws_ppt.cell(r, col_idx)
                                        if cell_p.value is not None:
                                            al_p = copy(cell_p.alignment) if cell_p.alignment else Alignment()
                                            al_p.horizontal = "left"
                                            al_p.indent = 1
                                            if col_idx == 3:
                                                al_p.wrap_text = False
                                                al_p.shrink_to_fit = True
                                            cell_p.alignment = al_p

                            # 2.5. 各項目（仕様・個数）のカスタマイズ反映
                            if customize_items and active_req_sheet in wb.sheetnames:
                                ws_custom = wb[active_req_sheet]
                                for r_num, ov in custom_item_overrides.items():
                                    if ov["spec_changed"]:
                                        safe_set_cell(ws_custom, f"Q{r_num}", ov["spec"])

                                    # ★ 仕様が空欄のときは #N/A 防止のため個数も強制的に 0 にする
                                    if ov["spec"] == "":
                                        safe_set_cell(ws_custom, f"AJ{r_num}", 0)
                                    elif ov["is_formula_qty"]:
                                        if ov["qty"] is not None:
                                            safe_set_cell(ws_custom, f"AJ{r_num}", ov["qty"])
                                    else:
                                        safe_set_cell(ws_custom, f"AJ{r_num}", ov["qty"])

                        # if submitted: 内の書き込み処理
                            for quote_sheet in ("見積書シート案（機器類あり）", "見積書シート案（機器類なし）"):
                                if quote_sheet in wb.sheetnames:
                                    ws_q = wb[quote_sheet]
                                    for base_r in (19, 103, 187):
                                        safe_set_cell(ws_q, f"J{base_r}", selected_staff["name"])
                                        safe_set_cell(ws_q, f"J{base_r + 1}", selected_staff["tel"])
                                        safe_set_cell(ws_q, f"J{base_r + 2}", selected_staff["mail"])
                                    polish_quote_sheet_layout(ws_q)

                            agreement_rate_decimal = agreement_rate / 100.0
                            for alloc_sheet in ("按分表シート（機器類あり）", "按分表シート（機器類なし）"):
                                if alloc_sheet in wb.sheetnames:
                                    ws_alloc = wb[alloc_sheet]
                                    safe_set_cell(ws_alloc, "Q3", agreement_rate_decimal)
                                    safe_set_cell(ws_alloc, "AZ3", agreement_rate_decimal)
                                    safe_set_cell(ws_alloc, "H27", fee_sys_2)
                                    safe_set_cell(ws_alloc, "AQ27", fee_fa_2)
                                    safe_set_cell(ws_alloc, "H33", fee_sys_3)
                                    safe_set_cell(ws_alloc, "AQ33", fee_fa_3)

                            # 3. 値引き設定（機器類あり側のみ）
                           # 3. 値引き設定（数式の参照先すべてに書き込み＋合計金額列の数式補完）
                            disc_flag = 1 if has_discount else 0
                            disc_mode = ("率" if discount_type == "割合（%）" else "額") if has_discount else ""
                            disc_val = discount_value if has_discount else 0

                            # 見積書シート案（機器類あり）は '試算案（機器類なし）'!Q74:S74 を参照、
                            # 見積書シート案（機器類なし）は自シートの Q74:S74 を参照しているため両方へ書き込む
                            for disc_sheet in ("見積書シート案（機器類なし）", "試算案（機器類なし）", "見積書シート案（機器類あり）"):
                                if disc_sheet in wb.sheetnames:
                                    ws_d = wb[disc_sheet]
                                    safe_set_cell(ws_d, "Q74", disc_flag)
                                    safe_set_cell(ws_d, "R74", disc_mode)
                                    safe_set_cell(ws_d, "S74", disc_val)

                            # 見積書シート案（機器類あり / なし）の割引行「合計金額」セルが空欄なら数式を補完
                            for quote_sheet in ("見積書シート案（機器類あり）", "見積書シート案（機器類なし）"):
                                if quote_sheet in wb.sheetnames:
                                    ws_q = wb[quote_sheet]
                                    if ws_q["L74"].value is None:
                                        safe_set_cell(ws_q, "L74", '=IF(J74="","",J74*H74)')
                                    if ws_q["L153"].value is None:
                                        safe_set_cell(ws_q, "L153", '=IF(J153="","",J153*H153)')
                                    if ws_q["K202"].value is None:
                                        safe_set_cell(ws_q, "K202", '=IF(I202="","",I202*G202)')

                            ppt_sheet_name = "powerpoint用"

                            # 4. 稼働率（同意率）の書き込み（機器類あり・なし両方の Q3 と AZ3 の計4箇所）
                            agreement_rate_decimal = agreement_rate / 100.0
                            for alloc_sheet in ("按分表シート（機器類あり）", "按分表シート（機器類なし）"):
                                if alloc_sheet in wb.sheetnames:
                                    ws_alloc = wb[alloc_sheet]
                                    safe_set_cell(ws_alloc, "Q3", agreement_rate_decimal)
                                    safe_set_cell(ws_alloc, "AZ3", agreement_rate_decimal)

                            # 4. 出力対象シートの切り替え（C5への書き込みは削除）
                            if is_dealer_scheme:
                                target_sheets = [
                                    "要件確定シート（機器類なし）",
                                    "試算案（機器類なし）",
                                    "見積書シート案（機器類なし）",
                                    "按分表シート（機器類なし）",
                                    ppt_sheet_name,
                                    "按分表まとめ",
                                ]
                                unused_sheets = [
                                    "要件確定シート（機器類あり）",
                                    "試算案（機器類あり）",
                                    "見積書シート案（機器類あり）",
                                    "按分表シート（機器類あり）",
                                ]
                            else:
                                target_sheets = [
                                    "要件確定シート（機器類あり）",
                                    "試算案（機器類あり）",
                                    "見積書シート案（機器類あり）",
                                    "按分表シート（機器類あり）",
                                    ppt_sheet_name,
                                    "按分表まとめ",
                                ]
                                unused_sheets = [
                                    "要件確定シート（機器類なし）",
                                    "試算案（機器類なし）",
                                    "見積書シート案（機器類なし）",
                                    "按分表シート（機器類なし）",
                                ]

                            # 5. 使わない方のシート群を非表示にする
                            for u_sheet in unused_sheets:
                                if u_sheet in wb.sheetnames:
                                    wb[u_sheet].sheet_state = "hidden"

                            # 6. Excelファイルを保存して閉じる
                            safe_name = facility_name if facility_name else "試算書"
                            timestamp_str = datetime.now().strftime("%Y%m%d_%H%M%S")
                            file_base_name = f"{project_code}_{safe_name}_{timestamp_str}"
                            output_xlsx_path = os.path.join(HISTORY_DIR, f"{file_base_name}.xlsx")
                            output_pdf_path = os.path.join(HISTORY_DIR, f"{file_base_name}.pdf")

                            # ★ LibreOfficeのMATCH関数が改行(\n)で #N/A になるバグを防止
                            # 原価一覧表(F列)と要件確定シート(Q列)の改行を半角スペースに統一
                            if "原価一覧表" in wb.sheetnames:
                                ws_cost_fix = wb["原価一覧表"]
                                for r in range(3, 294):
                                    v = ws_cost_fix.cell(r, 6).value  # F列
                                    if isinstance(v, str) and "\n" in v:
                                        ws_cost_fix.cell(r, 6).value = v.replace("\r\n", " ").replace("\n", " ")

                            for req_name in ("要件確定シート（機器類あり）", "要件確定シート（機器類なし）"):
                                if req_name in wb.sheetnames:
                                    ws_r = wb[req_name]
                                    ws_r["AJ3"].number_format = "yyyy/mm/dd"
                                    for r in range(19, 130):
                                        # Q列（仕様）：改行を除去＋縮小表示で見切れ防止
                                        q_cell = ws_r.cell(r, 17)
                                        if isinstance(q_cell.value, str) and "\n" in q_cell.value:
                                            q_cell.value = q_cell.value.replace("\r\n", " ").replace("\n", " ")
                                        if q_cell.value is not None:
                                            al_q = copy(q_cell.alignment) if q_cell.alignment else Alignment()
                                            al_q.wrap_text = False
                                            al_q.shrink_to_fit = True
                                            q_cell.alignment = al_q

                                        # ★ AJ列（数量）：全行を右揃えに統一（94/98/100/102行目の中央揃えを解消）
                                        aj_cell = ws_r.cell(r, 36)
                                        al_aj = copy(aj_cell.alignment) if aj_cell.alignment else Alignment()
                                        al_aj.horizontal = "right"
                                        aj_cell.alignment = al_aj

                            # ★ 提案書用の「按分表まとめ」シートを自動生成
                            active_alloc_sheet = "按分表シート（機器類なし）" if is_dealer_scheme else "按分表シート（機器類あり）"
                            if active_alloc_sheet in wb.sheetnames:
                                add_allocation_summary_sheet(wb, active_alloc_sheet)

                            status.write("2/3 Excelファイルを生成中...")
                            wb.save(output_xlsx_path)
                            wb.close()

                            # 7. 保存済みのExcelに対して「powerpoint用」シートの空行を非表示にする
                            hide_empty_rows_in_ppt_sheet(
                                output_xlsx_path,
                                sheet_name=ppt_sheet_name,
                                row_ranges=[
                                    (6, 33),
                                    (42, 78),
                                    (91, 98),
                                ],
                                item_col=2,
                            )

                            # 8. LibreOfficeでPDF変換を実行
                            status.write("3/3 LibreOffice(Linux互換モード)でPDF変換を実行中...")
                            pdf_ok = export_multiple_sheets_to_pdf_linux(output_xlsx_path, target_sheets, output_pdf_path)

                            new_record = {
                                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "project_code": project_code,
                                "agency_name": agency_name,
                                "corp_name": corp_name,
                                "corp_zip": corp_zip,
                                "corp_address": corp_address,
                                "facility_name": facility_name,
                                "facility_zip": facility_zip,
                                "facility_address": facility_address,
                                "bed_count": bed_count,
                                "scheme_type": scheme_type,
                                "server_type": server_type,
                                "contract_years": contract_years,
                                "agreement_rate": agreement_rate,
                                "has_discount": has_discount,
                                "discount_type": discount_type,
                                "discount_value": discount_value,
                                "staff_name": selected_staff["name"],
                                "fee_sys_2": fee_sys_2,
                                "fee_fa_2": fee_fa_2,
                                "fee_sys_3": fee_sys_3,
                                "fee_fa_3": fee_fa_3,
                                "author": user["user_name"],
                                "xlsx_file": f"{file_base_name}.xlsx",
                                "pdf_file": f"{file_base_name}.pdf" if pdf_ok else None,
                            }
                            add_history_record(new_record)

                            status.write("クラウド履歴（GitHub）へ同期中...")
                            sync_file_to_github(output_xlsx_path, f"Add estimate Excel: {project_code}")
                            if pdf_ok and os.path.exists(output_pdf_path):
                                sync_file_to_github(output_pdf_path, f"Add estimate PDF: {project_code}")

                            status.update(label="処理が完了しました！", state="complete", expanded=False)

                        with open(output_xlsx_path, "rb") as f_xl:
                            excel_bytes = f_xl.read()

                        pdf_bytes = None
                        if pdf_ok and os.path.exists(output_pdf_path):
                            with open(output_pdf_path, "rb") as f_pdf:
                                pdf_bytes = f_pdf.read()

                        dl_col1, dl_col2 = st.columns(2)
                        with dl_col1:
                            st.download_button(
                                label="Excelをダウンロード",
                                data=excel_bytes,
                                file_name=f"{project_code}_{safe_name}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            )
                        with dl_col2:
                            if pdf_bytes:
                                st.download_button(
                                    label="PDFをダウンロード（5シート）",
                                    data=pdf_bytes,
                                    file_name=f"{project_code}_{safe_name}.pdf",
                                    mime="application/pdf",
                                )
                            else:
                                st.warning("PDF生成に失敗しました。LibreOfficeがインストールされているか確認してください。")

                    except PermissionError as pe:
                        st.error(f"権限エラー: {pe}")
                    except Exception as e:
                        import traceback
                        st.error(f"エラーが発生しました: {e}")
                        st.code(traceback.format_exc())
                        
        # ------------------------------------------
        # タブ2: 過去の試算・提出履歴
        # ------------------------------------------
        with tab_history:
            st.subheader("過去の試算・提出履歴一覧")
            records = load_history()

            if not records:
                st.info("まだ試算履歴がありません。「試算・見積作成」タブで試算を実行するとここに一覧表示されます。")
            else:
                # 検索条件の入力UI（3列配置）
                s_col1, s_col2, s_col3 = st.columns(3)
                with s_col1:
                    search_word = st.text_input(
                        "フリーワード検索（法人名・施設名・案件番号など）",
                        value="",
                        key="hist_search_word",
                    ).strip()
                with s_col2:
                    authors = sorted(
                        list({str(r.get("author", "")).strip() for r in records if str(r.get("author", "")).strip()})
                    )
                    selected_author = st.selectbox(
                        "制作者で検索",
                        options=["すべて"] + authors,
                        key="hist_search_author",
                    )
                with s_col3:
                    # timestamp（例: "2026-12-02 10:30:00"）の先頭7文字（"2026-12"）で年月リストを生成
                    months = sorted(
                        list({str(r.get("timestamp", ""))[:7] for r in records if len(str(r.get("timestamp", ""))) >= 7}),
                        reverse=True,
                    )
                    selected_month = st.selectbox(
                        "作った時期（年月）で検索",
                        options=["すべて"] + months,
                        key="hist_search_month",
                    )

                # 絞り込み処理
                filtered_records = []
                for r in records:
                    if search_word:
                        # 検索対象にしたい項目を結合して部分一致判定（大文字・小文字を区別しない）
                        searchable_text = " ".join([
                            str(r.get("project_code", "")),
                            str(r.get("corp_name", "")),
                            str(r.get("facility_name", "")),
                            str(r.get("scheme_type", "")),
                            str(r.get("author", "")),
                            str(r.get("timestamp", "")),
                        ]).lower()
                        if search_word.lower() not in searchable_text:
                            continue

                    if selected_author != "すべて":
                        if str(r.get("author", "")).strip() != selected_author:
                            continue

                    if selected_month != "すべて":
                        if not str(r.get("timestamp", "")).startswith(selected_month):
                            continue

                    filtered_records.append(r)

                st.caption(f"検索結果: {len(filtered_records)} 件 / 全 {len(records)} 件")

                if not filtered_records:
                    st.info("検索条件に一致する履歴が見つかりませんでした。")
                else:
                    df_data = []
                    for r in filtered_records:
                        df_data.append({
                            "作成日時": r.get("timestamp", ""),
                            "案件番号": r.get("project_code", ""),
                            "法人名": r.get("corp_name", ""),
                            "施設名": r.get("facility_name", ""),
                            "病床数": r.get("bed_count", ""),
                            "スキーム": r.get("scheme_type", ""),
                            "期間": r.get("contract_years", ""),
                            "作成者": r.get("author", "")
                        })
                    
                    df = pd.DataFrame(df_data)
                    st.dataframe(df, use_container_width=True, hide_index=True)

                    st.divider()
                    st.markdown("#### 過去ファイルの個別確認・再ダウンロード")
                    
                    options = [f"[{r.get('timestamp')}] {r.get('project_code')} - {r.get('facility_name')}" for r in filtered_records]
                    selected_opt = st.selectbox("ダウンロードしたい履歴を選択してください", options, key="hist_download_select")
                    selected_idx = options.index(selected_opt)
                    target_rec = filtered_records[selected_idx]
                    if st.button("この履歴の条件を「試算・見積作成」に読み込む", type="primary"):
                        st.session_state["pending_edit_draft"] = target_rec
                        st.rerun()

                        st.session_state["edit_draft"] = target_rec
                        st.session_state["in_project_code"] = target_rec.get("project_code", "")
                        st.session_state["in_agency_name"] = target_rec.get("agency_name", "")
                        st.session_state["in_staff_name"] = target_rec.get("staff_name", "")
                        st.session_state["in_corp_name"] = target_rec.get("corp_name", "")
                        st.session_state["corp_zip_input"] = target_rec.get("corp_zip", "")
                        st.session_state["corp_auto_address"] = target_rec.get("corp_address", "")
                        st.session_state["in_facility_name"] = target_rec.get("facility_name", "")
                        st.session_state["hosp_zip_input"] = target_rec.get("facility_zip", "")
                        st.session_state["hosp_auto_address"] = target_rec.get("facility_address", "")

                        if target_rec.get("scheme_type") in ["販売代理店経由（機器類なし）", "病院直販（機器類あり）"]:
                            st.session_state["scheme_type"] = target_rec["scheme_type"]

                        st.session_state["in_bed_count"] = int(target_rec.get("bed_count", 100))
                        if target_rec.get("server_type") in ["オンプレ", "クラウド"]:
                            st.session_state["in_server_type"] = target_rec["server_type"]
                        if target_rec.get("contract_years") in ["6年", "7年"]:
                            st.session_state["in_contract_years"] = target_rec["contract_years"]

                        st.session_state["in_agreement_rate"] = float(target_rec.get("agreement_rate", 85.0))
                        st.session_state["has_discount"] = bool(target_rec.get("has_discount", False))

                        d_type = target_rec.get("discount_type", "割合（%）")
                        if d_type in ["割合（%）", "金額（円）"]:
                            st.session_state["discount_type"] = d_type
                            if d_type == "割合（%）":
                                st.session_state["discount_rate"] = float(target_rec.get("discount_value", 10.0))
                            else:
                                st.session_state["discount_amount"] = int(target_rec.get("discount_value", 50000))

                        st.session_state["in_fee_sys_2"] = int(target_rec.get("fee_sys_2", 320))
                        st.session_state["in_fee_fa_2"] = int(target_rec.get("fee_fa_2", 480))
                        st.session_state["in_fee_sys_3"] = int(target_rec.get("fee_sys_3", 500))
                        st.session_state["in_fee_fa_3"] = int(target_rec.get("fee_fa_3", 500))

                        st.success("全条件を読み込みました！「試算・見積作成」タブを開いて編集してください。")
                        st.rerun()

                    h_col1, h_col2 = st.columns(2)
                    xlsx_path = os.path.join(HISTORY_DIR, target_rec.get("xlsx_file", ""))
                    pdf_path = os.path.join(HISTORY_DIR, target_rec.get("pdf_file", "")) if target_rec.get("pdf_file") else None

                    with h_col1:
                        xl_bytes = fetch_file_from_github(xlsx_path) if target_rec.get("xlsx_file") else None
                        if xl_bytes:
                            st.download_button(
                                label=f"Excel 再ダウンロード ({target_rec.get('project_code')})",
                                data=xl_bytes,
                                file_name=f"{target_rec.get('project_code')}_{target_rec.get('facility_name')}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"hist_xl_{target_rec.get('project_code')}_{selected_idx}"
                            )
                        else:
                            st.caption("Excelファイルが見つかりません。")

                    with h_col2:
                        pdf_bytes_hist = fetch_file_from_github(pdf_path) if pdf_path else None
                        if pdf_bytes_hist:
                            st.download_button(
                                label=f"PDF 再ダウンロード ({target_rec.get('project_code')})",
                                data=pdf_bytes_hist,
                                file_name=f"{target_rec.get('project_code')}_{target_rec.get('facility_name')}.pdf",
                                mime="application/pdf",
                                key=f"hist_pdf_{target_rec.get('project_code')}_{selected_idx}"
                            )
                        else:
                            st.caption("PDFファイルはありません。")

# B. 販売代理店ポータル
elif role == "agency":
    if st.session_state["current_page"] == "menu":
        st.subheader("Partner Room（販売代理店ポータル）")
        st.write("新規の案件申請、またはこれまでに申請した案件の確認を行えます。")
        
        a_col1, a_col2 = st.columns(2)
        with a_col1:
            with st.container(border=True):
                st.markdown("### 案件申請")
                st.write("病院情報、イベント種別、決定キーマン、予定時期などを登録してエジックスへ申請")
                if st.button("新規案件を申請する", type="primary", use_container_width=True):
                    st.session_state["current_page"] = "agency_apply"
                    st.rerun()

        with a_col2:
            with st.container(border=True):
                st.markdown("### 案件一覧")
                st.write("過去に申請した案件の状況確認、試算結果の受領")
                if st.button("申請済み案件一覧を見る", use_container_width=True):
                    st.session_state["current_page"] = "agency_list"
                    st.rerun()

    elif st.session_state["current_page"] == "agency_apply":
        if st.button("← ポータルへ戻る"):
            st.session_state["current_page"] = "menu"
            st.rerun()
        st.title("案件申請")
        st.info("申請項目（病院情報、キーマン、予定時期など）の入力画面です。")

    elif st.session_state["current_page"] == "agency_list":
        if st.button("← ポータルへ戻る"):
            st.session_state["current_page"] = "menu"
            st.rerun()
        st.title("案件一覧")
        st.info("申請済み案件の状況確認画面です。")