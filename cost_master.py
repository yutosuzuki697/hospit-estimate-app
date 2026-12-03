import html
import json
import os
import shutil
from copy import copy
from datetime import date, datetime
import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
import pandas as pd
import streamlit as st
from github_sync import sync_file_to_github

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
    if s == "":
        return None
    # カンマ区切り数値を許容して数値判定
    num_candidate = s.replace(",", "")
    try:
        if "." in num_candidate:
            return float(num_candidate)
        return int(num_candidate)
    except ValueError:
        return s


def _slice_table_from_grid(
    grid: list[list], start_cell: str, end_cell: str, drop_all_empty: bool = True
) -> pd.DataFrame:
    """一括取得済みの2次元配列から指定範囲を切り出してDataFrameを返す"""
    min_col, min_row, max_col, max_row = _parse_range(start_cell, end_cell)

    r_start = min_row - GRID_MIN_ROW
    r_end = max_row - GRID_MIN_ROW
    c_start = min_col - GRID_MIN_COL
    c_end = max_col - GRID_MIN_COL

    raw_rows = [row[c_start : c_end + 1] for row in grid[r_start : r_end + 1]]
    if not raw_rows:
        return pd.DataFrame()

    headers = []
    for offset, val in enumerate(raw_rows[0]):
        col_letter = get_column_letter(min_col + offset)
        if val is not None and str(val).strip() != "":
            name = str(val).strip()
        else:
            name = f"列_{col_letter}"
        if name in headers:
            name = f"{name}_{col_letter}"
        headers.append(name)

    data_rows = []
    for row in raw_rows[1:]:
        row_list = [_format_cell_display(v) for v in row]
        if drop_all_empty and all(v == "" for v in row_list):
            continue
        data_rows.append(row_list)

    return pd.DataFrame(data_rows, columns=headers)


@st.cache_data(show_spinner=False)
def _cached_read_grid(file_mtime: float) -> list[list]:
    """ExcelのE2:AI293を1回のパスで一括取得してキャッシュする"""
    wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=True, read_only=True)
    ws = wb[SHEET_NAME]

    expected_cols = GRID_MAX_COL - GRID_MIN_COL + 1
    expected_rows = GRID_MAX_ROW - GRID_MIN_ROW + 1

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


def load_all_tables() -> dict[str, pd.DataFrame]:
    """全6テーブルを読み込んで辞書で返す"""
    file_mtime = os.path.getmtime(TEMPLATE_PATH)
    grid = _cached_read_grid(file_mtime)
    return {
        spec["id"]: _slice_table_from_grid(grid, spec["start"], spec["end"], drop_all_empty=True)
        for spec in TABLE_SPECS
    }


def load_cost_df() -> pd.DataFrame:
    """メイン原価一覧（E2:J293）をDataFrameとして読み込む（試算書作成画面との連動用）"""
    file_mtime = os.path.getmtime(TEMPLATE_PATH)
    grid = _cached_read_grid(file_mtime)
    return _slice_table_from_grid(grid, "E2", "J293", drop_all_empty=True)


def _render_html_table(df: pd.DataFrame):
    """DataFrameを軽量なHTMLテーブルとして高速描画する"""
    if df.empty:
        st.info("表示するデータがありません。")
        return

    header_html = "<th>No.</th>" + "".join(
        f"<th>{html.escape(str(col))}</th>" for col in df.columns
    )
    body_rows = []
    for idx, row in df.iterrows():
        cells = f"<td>{idx + 1}</td>" + "".join(
            f"<td>{html.escape(str(val))}</td>" for val in row
        )
        body_rows.append(f"<tr>{cells}</tr>")

    table_html = f"""
    <div style="max-height: 360px; overflow-y: auto; border: 1px solid #ddd; border-radius: 6px; margin-bottom: 16px;">
        <table style="width: 100%; border-collapse: collapse; font-size: 13px;">
            <thead style="position: sticky; top: 0; background-color: #f4f6f8; z-index: 1;">
                <tr>{header_html}</tr>
            </thead>
            <tbody>
                {''.join(body_rows)}
            </tbody>
        </table>
    </div>
    <style>
        table th, table td {{
            border: 1px solid #e0e0e0;
            padding: 6px 10px;
            text-align: left;
            white-space: nowrap;
        }}
        table tr:nth-child(even) {{
            background-color: #fafafa;
        }}
    </style>
    """
    st.markdown(table_html, unsafe_allow_html=True)


def _save_single_table_and_log(
    spec: dict,
    updated_df: pd.DataFrame,
    user_name: str,
    changes: list[dict],
):
    """指定された1テーブルをtemplate.xlsxの該当範囲へ書き戻し、ログを保存する"""
    min_col, min_row, max_col, max_row = _parse_range(spec["start"], spec["end"])
    data_start_row = min_row + 1
    max_capacity = max_row - data_start_row + 1

    if len(updated_df) > max_capacity:
        raise ValueError(
            f"{spec['label']} の最大行数（{max_capacity}行）を超えています（現在 {len(updated_df)}行）。"
        )

    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(TEMPLATE_PATH, os.path.join(BACKUP_DIR, f"template_{ts}.xlsx"))

    wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=False)
    ws = wb[SHEET_NAME]

    for i, row_data in updated_df.reset_index(drop=True).iterrows():
        target_row = data_start_row + i
        for col_offset in range(max_col - min_col + 1):
            target_col = min_col + col_offset
            cell = ws.cell(row=target_row, column=target_col)

            # 既存セルが数式の場合は上書きしない
            if isinstance(cell.value, str) and cell.value.startswith("="):
                continue

            if col_offset < len(updated_df.columns):
                cell.value = _parse_input_value(str(row_data.iloc[col_offset]))

            if target_row > data_start_row:
                prev_cell = ws.cell(row=target_row - 1, column=target_col)
                if not cell.has_style and prev_cell.has_style:
                    cell.font = copy(prev_cell.font)
                    cell.border = copy(prev_cell.border)
                    cell.fill = copy(prev_cell.fill)
                    cell.number_format = prev_cell.number_format
                    cell.alignment = copy(prev_cell.alignment)

    # 書き込んだ行より下〜範囲終了行までの古い値をクリア
    clear_start_row = data_start_row + len(updated_df)
    for r in range(clear_start_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=r, column=c)
            if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                cell.value = None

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
    sync_file_to_github(TEMPLATE_PATH, f"Update template.xlsx by {user_name}")
    sync_file_to_github(LOG_PATH, f"Update cost_change_logs.json by {user_name}")

def render_cost_master_page():
    """管理者画面から遷移する「原価一覧」閲覧・編集・ログ画面"""

    if st.button("← 管理者メニューに戻る"):
        st.session_state["current_page"] = "menu"
        st.rerun()

    st.title("原価一覧マスタの編集・項目追加")

    try:
        all_tables = load_all_tables()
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

    st.subheader(current_spec["label"])

    # キーワード絞り込み
    keyword = st.text_input(
        "キーワードで絞り込み（項目名や根拠など）",
        value="",
        key=f"search_{selected_id}",
    ).strip()

    if keyword and not df.empty:
        mask = df.apply(
            lambda r: any(keyword.lower() in str(v).lower() for v in r),
            axis=1,
        )
        filtered_df = df[mask]
    else:
        filtered_df = df

    st.caption(f"表示件数: {len(filtered_df)} 件 / 全 {len(df)} 件")
    _render_html_table(filtered_df)

    logged_user = st.session_state.get("logged_in_user") or {}
    current_user = logged_user.get("user_name", "管理者")

    # 編集フォームと新規追加フォーム
    tab_edit, tab_add = st.tabs(["既存項目の編集・削除", "新規項目の追加"])

    with tab_edit:
        if filtered_df.empty:
            st.info("編集可能な行がありません。")
        else:
            row_indices = list(filtered_df.index)

            def _row_label(idx: int) -> str:
                row = df.loc[idx]
                parts = [str(v) for v in row.iloc[:3] if str(v).strip() != ""]
                summary = " / ".join(parts) if parts else "(空欄行)"
                return f"No.{idx + 1} : {summary}"

            target_idx = st.selectbox(
                "編集する行を選択してください",
                options=row_indices,
                format_func=_row_label,
                key=f"select_row_{selected_id}",
            )

            target_row = df.loc[target_idx]

            with st.form(key=f"edit_form_{selected_id}_{target_idx}"):
                st.write(f"**No.{target_idx + 1} の内容を編集**")
                new_values = {}
                for col in df.columns:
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
                    str(new_values[df.columns[0]]).strip()
                    or str(target_row[df.columns[0]]).strip()
                    or f"No.{target_idx + 1}"
                )
                for col in df.columns:
                    old_str = str(target_row[col]).strip()
                    new_str = str(new_values[col]).strip()
                    if old_str != new_str:
                        changes.append({
                            "table": current_spec["label"],
                            "action": "変更",
                            "item": item_label,
                            "column": str(col),
                            "before": old_str if old_str != "" else "(空欄)",
                            "after": new_str if new_str != "" else "(空欄)",
                        })

                if not changes:
                    st.info("変更された項目はありません。")
                else:
                    updated_df = df.copy()
                    for col in df.columns:
                        updated_df.at[target_idx, col] = new_values[col].strip()

                    try:
                        _save_single_table_and_log(
                            current_spec, updated_df, current_user, changes
                        )
                    except PermissionError:
                        st.error("保存に失敗しました。template.xlsx をExcel等で開いている場合は閉じてから再度お試しください。")
                    else:
                        st.cache_data.clear()
                        st.success(f"更新しました（変更箇所: {len(changes)}件）")
                        st.rerun()

            if current_spec["dynamic"]:
                with st.expander("この行を削除する", expanded=False):
                    confirm_del = st.checkbox(
                        f"No.{target_idx + 1} を削除することを確認しました",
                        key=f"confirm_del_{selected_id}_{target_idx}",
                    )
                    if st.button(
                        "削除を実行してテンプレートに反映",
                        key=f"btn_del_{selected_id}_{target_idx}",
                    ):
                        if not confirm_del:
                            st.warning("確認チェックボックスにチェックを入れてください。")
                        else:
                            item_label = (
                                str(target_row[df.columns[0]]).strip()
                                or f"No.{target_idx + 1}"
                            )
                            updated_df = df.drop(index=target_idx).reset_index(drop=True)
                            changes = [{
                                "table": current_spec["label"],
                                "action": "削除",
                                "item": item_label,
                            }]
                            try:
                                _save_single_table_and_log(
                                    current_spec, updated_df, current_user, changes
                                )
                            except PermissionError:
                                st.error("保存に失敗しました。template.xlsx を閉じてから再度お試しください。")
                            else:
                                st.cache_data.clear()
                                st.success("該当行を削除しました。")
                                st.rerun()

    with tab_add:
        if not current_spec["dynamic"]:
            st.info("このテーブルは固定行数（項目追加不可）に設定されています。")
        else:
            with st.form(key=f"add_form_{selected_id}"):
                st.write(f"**{current_spec['label']} に新規項目を追加**")
                add_values = {}
                for col in df.columns:
                    add_values[col] = st.text_input(label=str(col), value="")

                submitted_add = st.form_submit_button(
                    "新規項目を追加してテンプレートに反映", type="primary"
                )

            if submitted_add:
                cleaned_row = {col: add_values[col].strip() for col in df.columns}
                if all(v == "" for v in cleaned_row.values()):
                    st.warning("少なくとも1つの項目を入力してください。")
                else:
                    new_row_df = pd.DataFrame([cleaned_row])
                    updated_df = pd.concat([df, new_row_df], ignore_index=True)
                    item_label = (
                        cleaned_row[df.columns[0]]
                        if cleaned_row[df.columns[0]] != ""
                        else f"新規行（No.{len(updated_df)}）"
                    )
                    detail_dict = {k: v for k, v in cleaned_row.items() if v != ""}
                    changes = [{
                        "table": current_spec["label"],
                        "action": "追加",
                        "item": item_label,
                        "detail": detail_dict,
                    }]
                    try:
                        _save_single_table_and_log(
                            current_spec, updated_df, current_user, changes
                        )
                    except PermissionError:
                        st.error("保存に失敗しました。template.xlsx を閉じてから再度お試しください。")
                    except ValueError as ve:
                        st.error(str(ve))
                    else:
                        st.cache_data.clear()
                        st.success("新規項目を追加しました。")
                        st.rerun()

    # 変更履歴ログの表示
    st.divider()
    st.subheader("変更履歴ログ")
    if os.path.exists(LOG_PATH):
        with open(LOG_PATH, "r", encoding="utf-8") as f:
            logs = json.load(f)
        for entry in logs[:20]:
            with st.expander(
                f"{entry['timestamp']} ｜ 更新者: {entry['user']}（{len(entry['changes'])}件）"
            ):
                for c in entry["changes"]:
                    tbl = c.get("table", "原価一覧")
                    if c["action"] == "変更":
                        st.write(
                            f"- **[{tbl}] 【変更】{c['item']}** の `{c['column']}`: `{c['before']}` -> `{c['after']}`"
                        )
                    elif c["action"] == "追加":
                        st.write(f"- **[{tbl}] 【追加】{c['item']}**: {c['detail']}")
                    elif c["action"] == "削除":
                        st.write(f"- **[{tbl}] 【削除】{c['item']}**")
    else:
        st.caption("まだ変更履歴はありません。")