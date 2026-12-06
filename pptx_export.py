import io
import os
import subprocess
import tempfile
import openpyxl
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN


def _recalculate_xlsx_with_libreoffice(xlsx_path: str) -> str:
    """
    openpyxl保存直後のExcelは数式キャッシュが空になるため、
    LibreOfficeで一度再計算済みのxlsxを一時フォルダに出力してそのパスを返す。
    LibreOfficeが無い環境（Windowsローカル等）では元のパスをそのまま返す。
    """
    try:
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
        if res.returncode == 0 and os.path.exists(recalc_path):
            return recalc_path
    except Exception:
        pass
    return xlsx_path


def create_ppt_table_from_excel(
    xlsx_path: str,
    sheet_name: str,
    start_row: int,
    end_row: int,
    min_col: int,
    max_col: int,
    slide_title: str = "お見積り明細表",
) -> bytes:
    """
    Excelの指定範囲から「空行を除外して上に詰めた表」を作成し、
    PowerPoint(.pptx)のバイトデータを返す
    """
    target_xlsx = _recalculate_xlsx_with_libreoffice(xlsx_path)

    wb = openpyxl.load_workbook(target_xlsx, data_only=True)
    if sheet_name not in wb.sheetnames:
        wb.close()
        raise KeyError(f"シート '{sheet_name}' が見つかりません（存在するシート: {wb.sheetnames}）")

    ws = wb[sheet_name]

    cleaned_rows = []
    for r in range(start_row, end_row + 1):
        row_vals = []
        for c in range(min_col, max_col + 1):
            val = ws.cell(row=r, column=c).value
            if val is None:
                row_vals.append("")
            elif isinstance(val, (int, float)):
                if isinstance(val, float) and val.is_integer():
                    row_vals.append(f"{int(val):,}")
                else:
                    row_vals.append(f"{val:,}")
            else:
                row_vals.append(str(val).strip())

        # 1行目（ヘッダー）は必ず残し、2行目以降は全列が空ならスキップ
        if r == start_row or any(v != "" for v in row_vals):
            cleaned_rows.append(row_vals)

    wb.close()

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(blank_layout)
    if slide.shapes.title:
        slide.shapes.title.text = slide_title
        slide.shapes.title.text_frame.paragraphs[0].font.size = Pt(24)

    if not cleaned_rows:
        buf = io.BytesIO()
        prs.save(buf)
        return buf.getvalue()

    num_rows = len(cleaned_rows)
    num_cols = len(cleaned_rows[0])

    left = Inches(0.6)
    top = Inches(1.4)
    width = Inches(12.1)
    height = Inches(min(5.5, max(1.2, num_rows * 0.4)))

    table_shape = slide.shapes.add_table(num_rows, num_cols, left, top, width, height)
    table = table_shape.table

    for r_idx, row_data in enumerate(cleaned_rows):
        for c_idx, cell_text in enumerate(row_data):
            cell = table.cell(r_idx, c_idx)
            cell.text = cell_text

            para = cell.text_frame.paragraphs[0]
            para.font.name = "Meiryo UI"
            para.font.size = Pt(11 if r_idx == 0 else 10)

            if r_idx == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(44, 62, 80)
                para.font.color.rgb = RGBColor(255, 255, 255)
                para.font.bold = True
            else:
                stripped = (
                    cell_text.replace(",", "")
                    .replace("-", "")
                    .replace("¥", "")
                    .replace("円", "")
                    .strip()
                )
                if stripped.isdigit():
                    para.alignment = PP_ALIGN.RIGHT

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()