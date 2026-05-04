import io
import os
import re
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.drawing.image import Image as XlImage
from openpyxl.utils import get_column_letter
from PIL import Image as PilImage

TEMPLATE_COLUMNS = [
    "店铺名称",
    "商品ID",
    "订单号",
    "关闭订单",
    "评价状态",
    "初评时间",
    "SKU",
    "初评",
    "评价图1",
    "评价图2",
    "评价图3",
    "评价图4",
    "评价图5",
    "追评时间",
    "追评",
    "追评图1",
    "追评图2",
    "追评图3",
    "追评图4",
    "追评图5",
]


def parse_filename(filename: str) -> dict | None:
    """
    Parse filename like: 4_匿名买家_2026年4月26日_初评图片_3.jpg
    Returns dict with keys: row, user_id, date_str, date_formatted, col_type, ext
    Returns None if parsing fails.
    """
    # Remove extension
    stem, ext = os.path.splitext(filename)
    ext = ext.lstrip(".")

    # Find date anchor: _YYYY年M月D日_
    m = re.search(r"_(\d{4}年\d{1,2}月\d{1,2}日)_", stem)
    if not m:
        return None

    date_str = m.group(1)
    date_start = m.start()
    date_end = m.end()

    prefix = stem[:date_start]  # {row}_{userID}
    col_type = stem[date_end:]  # 初评, 初评图片_1, etc.

    # Parse row number (first segment before _)
    row_str, _, user_id = prefix.partition("_")
    try:
        row = int(row_str)
    except ValueError:
        return None

    # Convert date: "2026年4月25日" -> "0425"
    dm = re.match(r"\d{4}年(\d{1,2})月(\d{1,2})日", date_str)
    if not dm:
        return None
    date_formatted = f"{int(dm.group(1)):02d}{int(dm.group(2)):02d}"

    return {
        "row": row,
        "user_id": user_id,
        "date_str": date_str,
        "date_formatted": date_formatted,
        "col_type": col_type,
        "ext": ext,
    }


def get_column_letter_for_type(col_type: str) -> int | None:
    """
    Map column type to Excel column index (1-based).
    初评 -> 8 (H), 追评 -> 15 (O)
    初评图片_1 -> 9 (I), ..., 初评图片_5 -> 13 (M)
    追评图片_1 -> 16 (P), ..., 追评图片_5 -> 20 (T)
    """
    if col_type == "初评":
        return 8
    if col_type == "追评":
        return 15

    # Check 初评图片_N
    m = re.match(r"初评图片_(\d)", col_type)
    if m:
        n = int(m.group(1))
        if 1 <= n <= 5:
            return 8 + n  # 9-13

    # Check 追评图片_N
    m = re.match(r"追评图片_(\d)", col_type)
    if m:
        n = int(m.group(1))
        if 1 <= n <= 5:
            return 15 + n  # 16-20

    return None


def get_date_column(col_type: str) -> int | None:
    """Returns the date column index based on col_type."""
    if "初评" in col_type:
        return 6  # F: 初评时间
    if "追评" in col_type:
        return 14  # N: 追评时间
    return None


def load_image_keep_quality(image_data: bytes) -> tuple[io.BytesIO, int, int] | None:
    """
    Load image from bytes, keep original resolution.
    Only converts format for compatibility (APNG→PNG, RGBA→RGB).
    Returns (buffer, orig_width, orig_height) or None.
    """
    try:
        img = PilImage.open(io.BytesIO(image_data))
        if getattr(img, "is_animated", False):
            img.seek(0)
        if img.mode in ("RGBA", "P", "LA"):
            img = img.convert("RGBA")
        elif img.mode != "RGB":
            img = img.convert("RGB")

        orig_w, orig_h = img.size
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        return buf, orig_w, orig_h
    except Exception:
        return None


def process_archives(archive_paths: list[str], output_dir: str, log_callback, template_path: str | Path):
    """
    Main processing function. Runs in a background thread.
    log_callback(str) is called for logging.
    """
    template = Path(template_path)
    out_dir = Path(output_dir)

    if not template.exists():
        log_callback(f"[错误] 模板文件不存在: {template}")
        return

    out_dir.mkdir(parents=True, exist_ok=True)

    for arch_path_str in archive_paths:
        arch_path = Path(arch_path_str)
        log_callback(f"\n[处理] {arch_path.name}")

        if not arch_path.exists():
            log_callback(f"  [错误] 文件不存在: {arch_path}")
            continue

        # Determine archive type and read entries
        suffix = arch_path.suffix.lower()
        entries = {}  # entry_name -> data_bytes

        try:
            if suffix == ".zip":
                entries = _read_zip(arch_path, log_callback)
            elif suffix == ".rar":
                entries = _read_rar(arch_path, log_callback)
            else:
                log_callback(f"  [跳过] 不支持的格式: {suffix}")
                continue
        except Exception as e:
            log_callback(f"  [错误] 读取压缩包失败: {e}")
            continue

        if not entries:
            log_callback("  [警告] 压缩包为空")
            continue

        # Parse all entries and build row data
        row_data = _build_row_data(entries, log_callback)

        if not row_data:
            log_callback("  [警告] 没有解析到有效数据")
            continue

        # Generate Excel
        output_name = f"{arch_path.stem}_评价数据.xlsx"
        output_path = out_dir / output_name
        try:
            _generate_excel(row_data, output_path, template, log_callback)
            log_callback(f"  [完成] 已输出: {output_path}")
        except Exception as e:
            log_callback(f"  [错误] 生成Excel失败: {e}")

    log_callback("\n[全部完成]")


def _read_zip(arch_path: Path, log_callback) -> dict[str, bytes]:
    """Read zip archive, returns {relative_path: data_bytes}."""
    result = {}
    with zipfile.ZipFile(arch_path, "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            # Try cp437 first (zip standard), fallback to gbk for Chinese filenames
            name = info.filename
            try:
                name = name.encode("cp437").decode("gbk")
            except (UnicodeEncodeError, UnicodeDecodeError):
                pass
            result[name] = zf.read(info.filename)
    log_callback(f"  读取到 {len(result)} 个文件")
    return result


def _read_rar(arch_path: Path, log_callback) -> dict[str, bytes]:
    """Read rar archive."""
    try:
        import rarfile  # type: ignore
    except ImportError:
        log_callback("  [错误] 请安装 rarfile: pip install rarfile")
        return {}

    result = {}
    with rarfile.RarFile(arch_path, "r") as rf:
        for info in rf.infolist():
            if info.is_dir():
                continue
            name = info.filename
            result[name] = rf.read(info.filename)
    log_callback(f"  读取到 {len(result)} 个文件")
    return result


def _build_row_data(entries: dict[str, bytes], log_callback) -> dict[int, dict]:
    """
    Parse all entries and group by row number.
    Returns {row_number: {col_index: value_or_buffer}}.
    """
    row_data: dict[int, dict] = {}
    txt_count = 0
    img_count = 0
    skipped = 0

    for name, data in entries.items():
        # Get the filename without folder path
        filename = Path(name).name

        parsed = parse_filename(filename)
        if parsed is None:
            skipped += 1
            if skipped <= 5:
                log_callback(f"  [跳过] 无法解析文件名: {filename}")
            continue

        row = parsed["row"]
        col_type = parsed["col_type"]
        ext = parsed["ext"]

        if row not in row_data:
            row_data[row] = {}

        # Determine column
        col_idx = get_column_letter_for_type(col_type)

        # Also handle SKU from folder name
        folder_name = Path(name).parts[0] if "/" in name or "\\" in name else ""

        if folder_name and 7 not in row_data[row]:
            row_data[row][7] = folder_name  # G: SKU

        if col_idx is not None:
            is_text = ext == "txt"
            is_image = ext.lower() in ("jpg", "jpeg", "png", "webp", "apng", "bmp", "gif")

            if is_text:
                try:
                    text = data.decode("utf-8", errors="replace").strip()
                except Exception:
                    text = data.decode("gbk", errors="replace").strip()
                row_data[row][col_idx] = text
                txt_count += 1
            elif is_image:
                result = load_image_keep_quality(data)
                if result:
                    buf, w, h = result
                    row_data[row][col_idx] = (buf, w, h)
                    img_count += 1
                else:
                    log_callback(f"  [警告] 无法加载图片: {filename}")

            # Also set date column
            date_col = get_date_column(col_type)
            if date_col and date_col not in row_data[row]:
                row_data[row][date_col] = parsed["date_formatted"]

        # Handle case where col_type didn't map but might be 初评 or 追评 text
        if col_idx is None:
            skipped += 1
            if skipped <= 10:
                log_callback(f"  [跳过] 未知列类型 '{col_type}': {filename}")

    # Count skipped beyond the first shown
    if skipped > 10:
        log_callback(f"  ... 共跳过 {skipped} 个文件")
    log_callback(f"  解析: {txt_count} 条文本, {img_count} 张图片, 共 {len(row_data)} 行数据")

    return row_data


def _generate_excel(row_data: dict[int, dict], output_path: Path, template_path: Path, log_callback):
    """Generate Excel from row data using template format."""
    # Load template
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    # Read template header style from row 1
    header_styles = {}
    col_widths = {}
    for col in range(1, 21):
        cell = ws.cell(row=1, column=col)  # type: ignore
        header_styles[col] = {
            "font": cell.font.copy() if cell.font else None,
            "alignment": cell.alignment.copy() if cell.alignment else None,
            "fill": cell.fill.copy() if cell.fill else None,
        }
        col_widths[col] = ws.column_dimensions[get_column_letter(col)].width  # type: ignore

    # Create new workbook
    new_wb = openpyxl.Workbook()
    new_ws = new_wb.active

    # Write header row
    for col_idx in range(1, 21):
        cell = new_ws.cell(row=1, column=col_idx, value=TEMPLATE_COLUMNS[col_idx - 1])  # type: ignore
        style = header_styles.get(col_idx, {})
        if style.get("font"):
            cell.font = style["font"]
        if style.get("alignment"):
            cell.alignment = style["alignment"]
        if style.get("fill"):
            cell.fill = style["fill"]

    # Freeze header row
    new_ws.freeze_panes = "A2"  # type: ignore
    # Set column widths from template
    for col_idx, width in col_widths.items():
        new_ws.column_dimensions[get_column_letter(col_idx)].width = max(width or 12, 12)  # type: ignore

    # Find max row number
    max_row = max(row_data.keys()) if row_data else 0

    PORTRAIT_MAX = 120  # portrait (h>w): scale to height ≤ this
    LANDSCAPE_MAX = 120  # landscape (w>=h): scale to width ≤ this
    PX_TO_COL_WIDTH = 7  # approximate: 1 column-width-char ≈ 7px

    col_max_img_width: dict[int, float] = {}

    from openpyxl.styles import Alignment

    # Write data rows
    for row_num in range(1, max_row + 1):
        excel_row = row_num + 1  # row 1 is header
        data = row_data.get(row_num, {})

        new_ws.row_dimensions[excel_row].height = 18  # type: ignore

        for col_idx in range(1, 21):
            value = data.get(col_idx)
            if value is None:
                continue

            cell = new_ws.cell(row=excel_row, column=col_idx)  # type: ignore

            if isinstance(value, tuple) and len(value) == 3:
                buf, orig_w, orig_h = value
                buf.seek(0)
                xl_img = XlImage(buf)

                # Scale by orientation: portrait fit height, landscape fit width
                if orig_h > orig_w:
                    scale = PORTRAIT_MAX / orig_h
                else:
                    scale = LANDSCAPE_MAX / orig_w

                display_w = int(orig_w * scale)
                display_h = int(orig_h * scale)
                xl_img.width = display_w
                xl_img.height = display_h

                col_letter = get_column_letter(col_idx)
                xl_img.anchor = f"{col_letter}{excel_row}"
                new_ws.add_image(xl_img)  # type: ignore

                # Center-align cell
                cell.alignment = Alignment(horizontal="center", vertical="center")

                # Row height to fit image
                row_h_pt = display_h * 0.75
                current_h = new_ws.row_dimensions[excel_row].height or 18  # type: ignore
                new_ws.row_dimensions[excel_row].height = max(current_h, row_h_pt)  # type: ignore

                # Track max display width per column
                col_max_img_width[col_idx] = max(col_max_img_width.get(col_idx, 0), display_w)
            else:
                text = str(value)
                text = ILLEGAL_CHARACTERS_RE.sub("", text)
                cell.value = text  # type: ignore
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Adjust column widths so images fit with a small margin
    for col_idx, max_img_w in col_max_img_width.items():
        col_letter = get_column_letter(col_idx)
        col_char_w = max_img_w / PX_TO_COL_WIDTH + 2  # +2 char margin
        current_w = new_ws.column_dimensions[col_letter].width or 12  # type: ignore
        new_ws.column_dimensions[col_letter].width = max(current_w, col_char_w)  # type: ignore

    # Save
    new_wb.save(str(output_path))
    log_callback(f"  输出Excel: {max_row} 行数据")
