import html
import json
import os
import shutil
from datetime import date, datetime
import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
import pandas as pd
import streamlit as st

try:
    from github_sync import sync_file_to_github
except ImportError:
    def sync_file_to_github(local_path: str, commit_message: str | None = None) -> bool:
        return False

TEMPLATE_PATH = "template.xlsx"
SHEET_NAME = "原価一覧表"
BACKUP_DIR = "backups"
LOG_PATH = "data/cost_change_logs.json"

# 一括取得する全体範囲（E2 〜 AI293）
GRID_MIN_COL = 5    # E列
GRID_MAX_COL = 35   # AI列
GRID_MIN_ROW = 2    # 2行目
GRID_MAX_ROW = 293  # 293行目

TABLE_SPECS = [
    {"id": "main", "label": "メイン原価一覧（E2:J293）", "start": "E2", "end": "J293", "dynamic": True},
    {"id": "sub1", "label": "設定表1（O13:Q14）", "start": "O13", "end": "Q14", "dynamic": False},
    {"id": "sub2", "label": "設定表2（S3:U8）", "start": "S3", "end": "U8", "dynamic": True},
    {"id": "sub3", "label": "設定表3（W3:Y5）", "start": "W3", "end": "Y5", "dynamic": True},
    {"id": "sub4", "label": "設定表4（AB3:AE7）", "start": "AB3", "end": "AE7", "dynamic": True},
    {"id": "sub5", "label": "設定表5（AG3:AI4）", "start": "AG3", "end": "AI4", "dynamic": False},
]


def _parse_range(start_cell: str, end_cell: str) -> tuple[int, int, int, int]:
    """'E2', 'J293' のような文字列から (min_col, min_row, max_col, max_row) を返す"""
    start_col_str = "".join(c for c in start_cell if c.isalpha())
    start_row = int("".join(c for c in start_cell if c.isdigit()))
    end_col_str = "".join(c for c in end_cell if c.isalpha())
    end_row = int("".join(c for c in end_cell if c.isdigit()))
    return (
        column_index_from_string(start_col_str),
        start_row,
        column_index_from_string(end_col_str),
        end_row,
    )


def _format_cell_display(v) -> str:
    """セルの値を画面表示用の文字列に整える"""
    if v is None or pd.isna(v):
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v)
    return str(v).strip()


def _parse_input_value(raw_str: str):
    """フォーム入力文字列をExcel保存用の型（数値・None・文字列）に変換する"""
    if raw_str is None:
        return None
    s = raw_str.strip()
    if s == "" or s == "(空欄)":
        return None
    num_candidate = s.replace(",", "")
    try:
        if "." in num_candidate:
            return float(num_candidate)
        return int(num_candidate)
    except ValueError:
        return s


@st.cache_data(show_spinner=False)
def _cached_read_grids(file_mtime: float) -> tuple[list[list], list[list]]:
    """
    ExcelのE2:AI293を2つのモードで一括取得してキャッシュする
    - val_grid: 計算結果の値（data_only=True）
    - raw_grid: 数式文字列を含む生の値（data_only=False）
    """
    expected_cols = GRID_MAX_COL - GRID_MIN_COL + 1
    expected_rows = GRID_MAX_ROW - GRID_MIN_ROW + 1

    def _read_one(data_only_flag: bool) -> list[list]:
        wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=data_only_flag, read_only=True)
        ws = wb[SHEET_NAME]
        grid = []
        for row in ws.iter_rows(
            min_row=GRID_MIN_ROW,
            max_row=GRID_MAX_ROW,
            min_col=GRID_MIN_COL,
            max_col=GRID_MAX_COL,
            values_only=True,
        ):
            row_list = list(row)
            if len(row_list) < expected_cols:
                row_list.extend([None] * (expected_cols - len(row_list)))
            grid.append(row_list)
        wb.close()
        while len(grid) < expected_rows:
            grid.append([None] * expected_cols)
        return grid

    return _read_one(True), _read_one(False)


def _slice_table_from_grids(
    val_grid: list[list], raw_grid: list[list], start_cell: str, end_cell: str
) -> tuple[pd.DataFrame, dict[tuple[int, str], str]]:
    """
    指定範囲を切り出してDataFrameを返すとともに、
    数式が入っているセル {(excel_row, col_name): "=SUM(...)"} の辞書も返す
    """
    min_col, min_row, max_col, max_row = _parse_range(start_cell, end_cell)

    r_start = min_row - GRID_MIN_ROW
    r_end = max_row - GRID_MIN_ROW
    c_start = min_col - GRID_MIN_COL
    c_end = max_col - GRID_MIN_COL

    val_rows = [row[c_start : c_end + 1] for row in val_grid[r_start : r_end + 1]]
    raw_rows = [row[c_start : c_end + 1] for row in raw_grid[r_start : r_end + 1]]
    if not val_rows:
        return pd.DataFrame(), {}

    headers = []
    for offset, val in enumerate(val_rows[0]):
        col_letter = get_column_letter(min_col + offset)
        if val is not None and str(val).strip() != "":
            name = str(val).strip()
        else:
            name = f"列_{col_letter}"
        if name in headers:
            name = f"{name}_{col_letter}"
        headers.append(name)

    data_rows = []
    excel_rows = []
    formula_map: dict[tuple[int, str], str] = {}

    for offset_r in range(1, len(val_rows)):
        v_row = val_rows[offset_r]
        r_row = raw_rows[offset_r]
        ex_row_num = min_row + offset_r

        disp_list = []
        has_any_content = False

        for c_idx, col_name in enumerate(headers):
            v_cell = v_row[c_idx]
            r_cell = r_row[c_idx]

            is_formula = isinstance(r_cell, str) and r_cell.startswith("=")
            if is_formula:
                formula_map[(ex_row_num, col_name)] = r_cell
                has_any_content = True
                # 計算結果がキャッシュされていない場合は数式文字列を補助表示
                disp_val = _format_cell_display(v_cell)
                disp_list.append(disp_val if disp_val != "" else f"(数式: {r_cell})")
            else:
                disp_val = _format_cell_display(v_cell)
                if disp_val != "":
                    has_any_content = True
                disp_list.append(disp_val)

        if not has_any_content:
            continue

        data_rows.append(disp_list)
        excel_rows.append(ex_row_num)

    df = pd.DataFrame(data_rows, columns=headers)
    df["_excel_row"] = excel_rows
    return df, formula_map


def load_all_tables() -> tuple[dict[str, pd.DataFrame], dict[str, dict[tuple[int, str], str]]]:
    """全6テーブルのDataFrame辞書と、数式セルマップ辞書を返す"""
    file_mtime = os.path.getmtime(TEMPLATE_PATH)
    val_grid, raw_grid = _cached_read_grids(file_mtime)
    tables = {}
    formulas = {}
    for spec in TABLE_SPECS:
        df, fmap = _slice_table_from_grids(val_grid, raw_grid, spec["start"], spec["end"])
        tables[spec["id"]] = df
        formulas[spec["id"]] = fmap
    return tables, formulas


def load_cost_df() -> pd.DataFrame:
    """メイン原価一覧（E2:J293）をDataFrameとして読み込む（試算書作成画面との連動用）"""
    tables, _ = load_all_tables()
    return tables["main"].drop(columns=["_excel_row"], errors="ignore")


def _render_html_table(df: pd.DataFrame, formula_map: dict[tuple[int, str], str]):
    """DataFrameを軽量なHTMLテーブルとして高速描画する（数式セルはバッジ表示）"""
    if df.empty:
        st.info("表示するデータがありません。")
        return

    display_cols = [c for c in df.columns if c != "_excel_row"]
    header_html = "<th>Excel行</th>" + "".join(
        f"<th>{html.escape(str(col))}</th>" for col in display_cols
    )
    body_rows = []
    for _, row in df.iterrows():
        ex_row = int(row["_excel_row"])
        cell_tags = [f"<td>{ex_row}行目</td>"]
        for col in display_cols:
            val_str = html.escape(str(row[col]))
            if (ex_row, col) in formula_map:
                f_str = html.escape(formula_map[(ex_row, col)])
                cell_tags.append(
                    f'<td style="background-color:#f0f4ff;" title="数式保護: {f_str}">🔒 {val_str}</td>'
                )
            else:
                cell_tags.append(f"<td>{val_str}</td>")
        body_rows.append(f"<tr>{''.join(cell_tags)}</tr>")

    table_html = (
        '<div style="max-height: 360px; overflow-y: auto; border: 1px solid #ddd; border-radius: 6px; margin-bottom: 16px;">'
        '<table style="width: 100%; border-collapse: collapse; font-size: 13px;">'
        '<thead style="position: sticky; top: 0; background-color: #f4f6f8; z-index: 1;">'
        f"<tr>{header_html}</tr>"
        "</thead>"
        f"<tbody>{''.join(body_rows)}</tbody>"
        "</table></div>"
    )
    st.markdown(table_html, unsafe_allow_html=True)


def _update_excel_row_pinpoint(
    spec: dict,
    excel_row: int,
    new_row_values: dict[str, str],
    data_cols: list[str],
    user_name: str,
    changes: list[dict],
):
    """
    指定された1行（excel_row）の「数式ではないセル」だけをピンポイントで書き換える。
    数式セル・他の行・書式・レイアウトは一切触らない。
    """
    min_col, min_row, max_col, max_row = _parse_range(spec["start"], spec["end"])
    if not (min_row + 1 <= excel_row <= max_row):
        raise ValueError(
            f"書き込み先の行番号（{excel_row}行目）が {spec['label']} の範囲外です。"
        )

    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(TEMPLATE_PATH, os.path.join(BACKUP_DIR, f"template_{ts}.xlsx"))

    wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=False)
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    ws = wb[SHEET_NAME]

    for col_offset, col_name in enumerate(data_cols):
        target_col = min_col + col_offset
        if target_col > max_col:
            break
        # フォームから渡されていない列（数式保護列など）はスキップ
        if col_name not in new_row_values:
            continue

        cell = ws.cell(row=excel_row, column=target_col)
        # 二重安全策：Excel側で数式が入っているセルは絶対に上書きしない
        if isinstance(cell.value, str) and cell.value.startswith("="):
            continue

        cell.value = _parse_input_value(new_row_values[col_name])

    tmp_path = f"{TEMPLATE_PATH}.tmp"
    wb.save(tmp_path)
    wb.close()
    os.replace(tmp_path, TEMPLATE_PATH)

    os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
    logs = []
    if os.path.exists(LOG_PATH):
        with open(LOG_PATH, "r", encoding="utf-8") as f:
            logs = json.load(f)

    logs.insert(
        0,
        {
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "user": user_name,
            "changes": changes,
        },
    )
    with open(LOG_PATH, "w", encoding="utf-8") as f:
        json.dump(logs, f, ensure_ascii=False, indent=2)

    sync_file_to_github(TEMPLATE_PATH, f"Update template.xlsx (row {excel_row}) by {user_name}")
    sync_file_to_github(LOG_PATH, f"Update cost_change_logs.json by {user_name}")


def _find_first_truly_empty_excel_row(spec: dict) -> int | None:
    """data_only=False で確認し、数式も値も一切入っていない純粋な空行番号を返す"""
    min_col, min_row, max_col, max_row = _parse_range(spec["start"], spec["end"])
    wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=False, read_only=True)
    ws = wb[SHEET_NAME]

    empty_row = None
    for r_idx, row in enumerate(
        ws.iter_rows(
            min_row=min_row + 1,
            max_row=max_row,
            min_col=min_col,
            max_col=max_col,
            values_only=True,
        ),
        start=min_row + 1,
    ):
        if all(v is None or str(v).strip() == "" for v in row):
            empty_row = r_idx
            break

    wb.close()
    return empty_row


def _revert_log_entry(
    entry: dict,
    all_tables: dict[str, pd.DataFrame],
    all_formulas: dict[str, dict[tuple[int, str], str]],
    current_user: str,
) -> tuple[bool, str]:
    """変更履歴の1エントリをピンポイント行番号で元の状態へ戻す"""
    changes = entry.get("changes", [])
    if not changes:
        return False, "戻せる変更データがありません。"

    table_label = changes[0].get("table", "")
    target_spec = next((s for s in TABLE_SPECS if s["label"] == table_label), TABLE_SPECS[0])
    df = all_tables[target_spec["id"]].copy()
    fmap = all_formulas[target_spec["id"]]
    data_cols = [c for c in df.columns if c != "_excel_row"]

    excel_row = changes[0].get("excel_row")
    if excel_row is None:
        item = str(changes[0].get("item", "")).strip()
        key_col = data_cols[0]
        matched = df[df[key_col].astype(str).str.strip() == item]
        if matched.empty:
            return False, f"対象項目 '{item}' の行番号が特定できないため復元できません。"
        excel_row = int(matched.iloc[0]["_excel_row"])
    else:
        excel_row = int(excel_row)

    row_match = df[df["_excel_row"] == excel_row]
    editable_cols = [c for c in data_cols if (excel_row, c) not in fmap]
    current_row_dict = (
        {col: str(row_match.iloc[0][col]).strip() for col in editable_cols}
        if not row_match.empty
        else {col: "" for col in editable_cols}
    )

    revert_changes = []
    for c in changes:
        action = c.get("action")
        item = str(c.get("item", "")).strip()

        if action == "変更":
            col = c.get("column")
            if (excel_row, col) in fmap:
                return False, f"列 '{col}' は数式保護セルのため変更できません。"
            before_val = "" if c.get("before") == "(空欄)" else str(c.get("before", ""))
            if col not in current_row_dict:
                return False, f"列 '{col}' が見つかりません。"
            now_val = current_row_dict[col]
            current_row_dict[col] = before_val
            revert_changes.append({
                "table": target_spec["label"],
                "excel_row": excel_row,
                "action": "変更",
                "item": item,
                "column": col,
                "before": now_val if now_val != "" else "(空欄)",
                "after": before_val if before_val != "" else "(空欄)",
            })
        elif action == "追加":
            current_row_dict = {col: "" for col in editable_cols}
            revert_changes.append({
                "table": target_spec["label"],
                "excel_row": excel_row,
                "action": "削除",
                "item": f"【復元クリア】{item}",
            })
        elif action == "削除":
            deleted_row = c.get("deleted_row")
            if not deleted_row:
                return False, "この削除履歴には復元用データがありません。"
            for col in editable_cols:
                current_row_dict[col] = str(deleted_row.get(col, ""))
            revert_changes.append({
                "table": target_spec["label"],
                "excel_row": excel_row,
                "action": "追加",
                "item": f"【復元】{item}",
                "detail": deleted_row,
            })

    _update_excel_row_pinpoint(
        target_spec,
        excel_row,
        current_row_dict,
        data_cols,
        f"{current_user}（元に戻す）",
        revert_changes,
    )
    return True, f"「{entry['timestamp']}」の変更（{excel_row}行目）を元に戻しました。"


def render_cost_master_page():
    """管理者画面から遷移する「原価一覧」閲覧・編集・ログ画面"""
    if st.button("← 管理者メニューに戻る"):
        st.session_state["current_page"] = "menu"
        st.rerun()

    st.title("原価一覧マスタの編集・項目追加")
    st.caption("🔒 マークの付いたセルはExcelの数式が入っているため自動保護され、数値・文字の入力セルのみ安全に更新されます。")

    try:
        all_tables, all_formulas = load_all_tables()
    except FileNotFoundError:
        st.error(f"{TEMPLATE_PATH} が見つかりません。")
        return
    except PermissionError:
        st.error("template.xlsx が他のアプリ（Excel等）で開かれているため読み込めません。ファイルを閉じてから再読み込みしてください。")
        return
    except Exception as e:
        st.error(f"テンプレートの読み込みに失敗しました: {e}")
        return

    spec_map = {s["id"]: s for s in TABLE_SPECS}
    selected_id = st.radio(
        "対象テーブルを選択",
        options=[s["id"] for s in TABLE_SPECS],
        format_func=lambda tid: f"{spec_map[tid]['label']}（{len(all_tables[tid])}件）",
        horizontal=True,
        key="cost_master_selected_table",
    )

    current_spec = spec_map[selected_id]
    df = all_tables[selected_id].copy()
    fmap = all_formulas[selected_id]
    data_cols = [c for c in df.columns if c != "_excel_row"]

    st.subheader(current_spec["label"])

    keyword = st.text_input(
        "キーワードで絞り込み（項目名や根拠など）",
        value="",
        key=f"search_{selected_id}",
    ).strip()

    if keyword and not df.empty:
        mask = df[data_cols].apply(
            lambda r: any(keyword.lower() in str(v).lower() for v in r),
            axis=1,
        )
        filtered_df = df[mask]
    else:
        filtered_df = df

    st.caption(f"表示件数: {len(filtered_df)} 件 / 全 {len(df)} 件")
    _render_html_table(filtered_df, fmap)

    logged_user = st.session_state.get("logged_in_user") or {}
    current_user = logged_user.get("user_name", "管理者")

    tab_edit, tab_add = st.tabs(["既存項目の編集・クリア", "新規項目の追加"])

    with tab_edit:
        if filtered_df.empty:
            st.info("編集可能な行がありません。")
        else:
            row_indices = list(filtered_df.index)

            def _row_label(idx: int) -> str:
                row = df.loc[idx]
                ex_r = int(row["_excel_row"])
                parts = [str(row[c]) for c in data_cols[:3] if str(row[c]).strip() != ""]
                summary = " / ".join(parts) if parts else "(空欄行)"
                return f"[{ex_r}行目] {summary}"

            target_idx = st.selectbox(
                "編集する行を選択してください",
                options=row_indices,
                format_func=_row_label,
                key=f"select_row_{selected_id}",
            )

            target_row = df.loc[target_idx]
            target_excel_row = int(target_row["_excel_row"])

            with st.form(key=f"edit_form_{selected_id}_{target_excel_row}"):
                st.write(f"**Excel {target_excel_row}行目 の内容を編集**")
                new_values = {}
                for col in data_cols:
                    formula_str = fmap.get((target_excel_row, col))
                    if formula_str is not None:
                        st.text_input(
                            label=f"🔒 {col}（数式保護・編集不可）",
                            value=f"{target_row[col]}  [数式: {formula_str}]",
                            disabled=True,
                        )
                    else:
                        new_values[col] = st.text_input(
                            label=str(col),
                            value=str(target_row[col]),
                        )

                submitted_edit = st.form_submit_button(
                    "変更を保存してテンプレートに反映", type="primary"
                )

            if submitted_edit:
                changes = []
                item_label = (
                    str(new_values.get(data_cols[0], "")).strip()
                    or str(target_row[data_cols[0]]).strip()
                    or f"{target_excel_row}行目"
                )
                for col, new_raw in new_values.items():
                    old_str = str(target_row[col]).strip()
                    new_str = str(new_raw).strip()
                    if old_str != new_str:
                        changes.append({
                            "table": current_spec["label"],
                            "excel_row": target_excel_row,
                            "action": "変更",
                            "item": item_label,
                            "column": str(col),
                            "before": old_str if old_str != "" else "(空欄)",
                            "after": new_str if new_str != "" else "(空欄)",
                        })

                if not changes:
                    st.info("変更された項目はありません。")
                else:
                    try:
                        _update_excel_row_pinpoint(
                            current_spec,
                            target_excel_row,
                            new_values,
                            data_cols,
                            current_user,
                            changes,
                        )
                    except PermissionError:
                        st.error("保存に失敗しました。template.xlsx をExcel等で開いている場合は閉じてから再度お試しください。")
                    else:
                        st.cache_data.clear()
                        st.success(f"Excel {target_excel_row}行目を更新しました（変更箇所: {len(changes)}件）")
                        st.rerun()

            if current_spec["dynamic"]:
                has_formula_in_row = any((target_excel_row, c) in fmap for c in data_cols)
                if has_formula_in_row:
                    st.caption("※この行には数式セルが含まれているため、行全体のクリア機能は無効化されています。")
                else:
                    with st.expander("この行の内容をクリア（削除）する", expanded=False):
                        confirm_del = st.checkbox(
                            f"Excel {target_excel_row}行目 をクリアすることを確認しました",
                            key=f"confirm_del_{selected_id}_{target_excel_row}",
                        )
                        if st.button(
                            "この行をクリアしてテンプレートに反映",
                            key=f"btn_del_{selected_id}_{target_excel_row}",
                        ):
                            if not confirm_del:
                                st.warning("確認チェックボックスにチェックを入れてください。")
                            else:
                                item_label = (
                                    str(target_row[data_cols[0]]).strip()
                                    or f"{target_excel_row}行目"
                                )
                                deleted_dict = {
                                    col: str(target_row[col]).strip()
                                    for col in data_cols
                                    if str(target_row[col]).strip() != ""
                                }
                                empty_values = {col: "" for col in data_cols}
                                changes = [{
                                    "table": current_spec["label"],
                                    "excel_row": target_excel_row,
                                    "action": "削除",
                                    "item": item_label,
                                    "deleted_row": deleted_dict,
                                }]
                                try:
                                    _update_excel_row_pinpoint(
                                        current_spec,
                                        target_excel_row,
                                        empty_values,
                                        data_cols,
                                        current_user,
                                        changes,
                                    )
                                except PermissionError:
                                    st.error("保存に失敗しました。template.xlsx を閉じてから再度お試しください。")
                                else:
                                    st.cache_data.clear()
                                    st.success(f"Excel {target_excel_row}行目をクリアしました。")
                                    st.rerun()

    with tab_add:
        if not current_spec["dynamic"]:
            st.info("このテーブルは固定行数（項目追加不可）に設定されています。")
        else:
            with st.form(key=f"add_form_{selected_id}"):
                st.write(f"**{current_spec['label']} の空き行に新規項目を追加**")
                add_values = {}
                for col in data_cols:
                    add_values[col] = st.text_input(label=str(col), value="")

                submitted_add = st.form_submit_button(
                    "新規項目を追加してテンプレートに反映", type="primary"
                )

            if submitted_add:
                cleaned_row = {col: add_values[col].strip() for col in data_cols}
                if all(v == "" for v in cleaned_row.values()):
                    st.warning("少なくとも1つの項目を入力してください。")
                else:
                    empty_row = _find_first_truly_empty_excel_row(current_spec)
                    if empty_row is None:
                        st.error(f"{current_spec['label']} の範囲内に空き行がありません。")
                    else:
                        item_label = (
                            cleaned_row[data_cols[0]]
                            if cleaned_row[data_cols[0]] != ""
                            else f"{empty_row}行目"
                        )
                        detail_dict = {k: v for k, v in cleaned_row.items() if v != ""}
                        changes = [{
                            "table": current_spec["label"],
                            "excel_row": empty_row,
                            "action": "追加",
                            "item": item_label,
                            "detail": detail_dict,
                        }]
                        try:
                            _update_excel_row_pinpoint(
                                current_spec,
                                empty_row,
                                cleaned_row,
                                data_cols,
                                current_user,
                                changes,
                            )
                        except PermissionError:
                            st.error("保存に失敗しました。template.xlsx を閉じてから再度お試しください。")
                        else:
                            st.cache_data.clear()
                            st.success(f"Excel {empty_row}行目に新規項目を追加しました。")
                            st.rerun()

    # 変更履歴ログの表示（元に戻すボタン付き）
    st.divider()
    st.subheader("変更履歴ログ")
    if os.path.exists(LOG_PATH):
        with open(LOG_PATH, "r", encoding="utf-8") as f:
            logs = json.load(f)
        for log_idx, entry in enumerate(logs[:20]):
            with st.expander(
                f"{entry['timestamp']} ｜ 更新者: {entry['user']}（{len(entry['changes'])}件）"
            ):
                for c in entry["changes"]:
                    tbl = c.get("table", "原価一覧")
                    ex_r = f" ({c['excel_row']}行目)" if c.get("excel_row") else ""
                    if c["action"] == "変更":
                        st.write(
                            f"- **[{tbl}{ex_r}] 【変更】{c['item']}** の `{c['column']}`: `{c['before']}` -> `{c['after']}`"
                        )
                    elif c["action"] == "追加":
                        st.write(f"- **[{tbl}{ex_r}] 【追加】{c['item']}**: {c['detail']}")
                    elif c["action"] == "削除":
                        st.write(f"- **[{tbl}{ex_r}] 【削除】{c['item']}**")

                if st.button(
                    "この変更を元に戻す",
                    key=f"revert_log_{log_idx}_{entry['timestamp']}",
                ):
                    try:
                        ok, msg = _revert_log_entry(entry, all_tables, all_formulas, current_user)
                    except PermissionError:
                        st.error("復元に失敗しました。template.xlsx を閉じてから再度お試しください。")
                    else:
                        if ok:
                            st.cache_data.clear()
                            st.success(msg)
                            st.rerun()
                        else:
                            st.warning(msg)
    else:
        st.caption("まだ変更履歴はありません。")