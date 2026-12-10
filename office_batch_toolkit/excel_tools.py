"""模块 A：Excel 按列拆分 (F-01) 与多表合并 (F-02)。"""

from __future__ import annotations

import csv
import ctypes
import gc
import hashlib
import os
import re
import sys
from collections import OrderedDict
from copy import copy
from pathlib import Path
from typing import Any, Iterable, Iterator, Optional

import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .common import (
    ProgressCallback,
    TaskLogger,
    emit_progress,
    ensure_output_dir,
    is_cancelled,
    make_result,
    make_timestamp,
    resolve_unique_path,
    sanitize_filename_part,
)

SUPPORTED_SPLIT_EXTS = {".xlsx", ".xls", ".csv"}
SUPPORTED_MERGE_EXTS = {".xlsx", ".xls", ".csv"}
MAX_MERGE_ROWS = 1_000_000
MAX_SPLIT_GROUPS = 1_000

_CSV_INT_RE = re.compile(r"^-?(0|[1-9]\d*)$")
_CSV_FLOAT_RE = re.compile(r"^-?(0|[1-9]\d*)\.\d+$")
_CSV_TEXT_HEADER_KEYWORDS = ("身份证", "电话", "手机", "编号", "卡号", "订单号", "编码", "工号")


def _infer_csv_numeric_columns(
    headers: list[str],
    rows: list[list[Any]],
    logger: Optional[TaskLogger] = None,
) -> list[list[Any]]:
    """对 CSV 数据行做保守的列级数值推断（全列均为安全纯数字才转 int/float，有一格不符则整列留文本）。"""
    if not headers or not rows:
        return rows

    col_count = len(headers)
    col_types: dict[int, str] = {}  # col_idx -> "int" | "float"

    for c_idx in range(col_count):
        h_name = headers[c_idx]
        if any(kw in h_name for kw in _CSV_TEXT_HEADER_KEYWORDS):
            continue

        has_non_empty = False
        has_float = False
        valid = True
        for row in rows:
            val = row[c_idx] if c_idx < len(row) else None
            if val is None:
                continue
            if not isinstance(val, str):
                valid = False
                break
            s = val.strip()
            if s == "":
                continue
            has_non_empty = True
            # 超过 15 位数字（如 18 位身份证/长单号）一律留文本，避免浮点精度丢失
            digits_only = s.lstrip("-").replace(".", "")
            if len(digits_only) > 15:
                valid = False
                break
            if _CSV_INT_RE.match(s):
                continue
            if _CSV_FLOAT_RE.match(s):
                has_float = True
                continue
            valid = False
            break

        if valid and has_non_empty:
            col_types[c_idx] = "float" if has_float else "int"

    if not col_types:
        return rows

    converted: list[list[Any]] = []
    for row in rows:
        new_row = list(row)
        for c_idx, kind in col_types.items():
            if c_idx >= len(new_row):
                continue
            val = new_row[c_idx]
            if isinstance(val, str) and val.strip() != "":
                s = val.strip()
                new_row[c_idx] = float(s) if kind == "float" else int(s)
        converted.append(new_row)

    if logger is not None:
        inferred_names = [headers[i] or f"第{i + 1}列" for i in sorted(col_types)]
        logger.info(f"CSV 数值列已按数值类型写入：{', '.join(inferred_names)}")
    return converted


def _trim_trailing_empty(values: list[Any]) -> list[Any]:
    """裁剪行尾全空单元格，避免 Excel 幽灵空列干扰。"""
    end = len(values)
    while end > 0 and (values[end - 1] is None or str(values[end - 1]).strip() == ""):
        end -= 1
    return values[:end]


def _normalize_header(row: list[Any]) -> list[str]:
    trimmed = _trim_trailing_empty(list(row))
    return ["" if v is None else str(v).strip() for v in trimmed]


def _is_row_empty(row: list[Any]) -> bool:
    return all(v is None or str(v).strip() == "" for v in row)


def _trim_process_memory() -> None:
    """触发垃圾回收，并在 Windows 下请求系统立即裁剪工作集以尽快归还大任务内存。"""
    gc.collect()
    if sys.platform == "win32":
        try:
            kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
            handle = kernel32.GetCurrentProcess()
            kernel32.SetProcessWorkingSetSize(handle, ctypes.c_size_t(-1), ctypes.c_size_t(-1))
        except Exception:
            pass


def _detect_csv_encoding_and_delimiter(src: Path, logger: Optional[TaskLogger] = None) -> tuple[str, str]:
    """探测 CSV 文件的编码与分隔符（只读前 4KB 样本，流式验证整文件编码，不将行存入内存）。"""
    encodings = [("utf-8-sig", False), ("utf-16", True), ("gbk", True), ("gb18030", True)]
    last_err: Optional[Exception] = None
    for enc, is_fallback in encodings:
        try:
            with open(src, "r", encoding=enc, newline="") as f:
                sample = f.read(4096)
                if "\x00" in sample and enc != "utf-16":
                    raise UnicodeDecodeError(enc, b"", 0, 1, "unexpected NUL byte")
                while True:
                    chunk = f.read(65536)
                    if not chunk:
                        break
            delimiter = ","
            if sample.strip():
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
                    if dialect.delimiter in (",", ";", "\t"):
                        delimiter = dialect.delimiter
                except csv.Error:
                    delimiter = ","
            if is_fallback and logger is not None:
                logger.info(f"CSV 文件「{src.name}」UTF-8 解码失败，已自动回退使用 {enc.upper()} 读取。")
            if delimiter != "," and logger is not None:
                delim_label = "制表符(Tab)" if delimiter == "\t" else f"「{delimiter}」"
                logger.info(f"CSV 文件「{src.name}」已自动识别分隔符：{delim_label}。")
            return enc, delimiter
        except (UnicodeDecodeError, UnicodeError) as exc:
            last_err = exc
            continue
    raise ValueError(f"无法识别 CSV 文件编码（已尝试 UTF-8 / UTF-16 / GBK）：{src.name}") from last_err


def _iter_csv_rows(src: Path, enc: str, delimiter: str) -> Iterator[list[str]]:
    """流式逐行迭代 CSV 行，不将整文件载入内存。"""
    with open(src, "r", encoding=enc, newline="") as f:
        for row in csv.reader(f, delimiter=delimiter):
            yield row


def _infer_csv_col_types_streaming(
    src: Path,
    enc: str,
    delimiter: str,
    base_header: list[str],
    col_order: Optional[list[int]],
    logger: Optional[TaskLogger] = None,
) -> tuple[dict[int, str], int]:
    """流式扫描 CSV 数据区（不存行），同时返回 (可安全转数值的列类型映射, 非空数据行数)。"""
    col_count = len(base_header)
    eligible = [not any(kw in h for kw in _CSV_TEXT_HEADER_KEYWORDS) for h in base_header]
    has_non_empty = [False] * col_count
    has_float = [False] * col_count
    row_count = 0

    row_iter = _iter_csv_rows(src, enc, delimiter)
    next(row_iter, None)  # 跳过表头行
    for raw_r in row_iter:
        if col_order is not None:
            row_slice = [raw_r[c_idx] if c_idx < len(raw_r) else None for c_idx in col_order]
        else:
            row_slice = list(raw_r[:col_count])
            if len(row_slice) < col_count:
                row_slice.extend([None] * (col_count - len(row_slice)))
        if _is_row_empty(row_slice):
            continue
        row_count += 1
        for c_idx in range(col_count):
            if not eligible[c_idx]:
                continue
            val = row_slice[c_idx]
            if val is None:
                continue
            s = val.strip() if isinstance(val, str) else ""
            if s == "":
                continue
            has_non_empty[c_idx] = True
            digits_only = s.lstrip("-").replace(".", "")
            if len(digits_only) > 15:
                eligible[c_idx] = False
                continue
            if _CSV_INT_RE.match(s):
                continue
            if _CSV_FLOAT_RE.match(s):
                has_float[c_idx] = True
                continue
            eligible[c_idx] = False

    col_types: dict[int, str] = {}
    for c_idx in range(col_count):
        if eligible[c_idx] and has_non_empty[c_idx]:
            col_types[c_idx] = "float" if has_float[c_idx] else "int"

    if col_types and logger is not None:
        inferred_names = [base_header[i] or f"第{i + 1}列" for i in sorted(col_types)]
        logger.info(f"CSV 数值列已按数值类型写入：{', '.join(inferred_names)}")
    return col_types, row_count


def _read_csv_rows(src: Path, logger: Optional[TaskLogger] = None) -> list[list[Any]]:
    """读取 CSV：优先 UTF-8（含 BOM），失败时依次回退 UTF-16 / GBK / GB18030，并自动嗅探分隔符。"""
    enc, delimiter = _detect_csv_encoding_and_delimiter(src, logger=logger)
    return list(_iter_csv_rows(src, enc, delimiter))


def _read_xls_sheets(src: Path) -> list[str]:
    try:
        import xlrd  # type: ignore
    except ImportError as exc:
        raise RuntimeError("缺少 xlrd 依赖，无法读取旧版 .xls 文件，请另存为 .xlsx 后重试。") from exc
    wb = xlrd.open_workbook(str(src), on_demand=True)
    try:
        return list(wb.sheet_names())
    finally:
        wb.release_resources()


def _read_xls_rows(src: Path, sheet_name: Optional[str] = None) -> tuple[str, list[list[Any]]]:
    try:
        import xlrd  # type: ignore
    except ImportError as exc:
        raise RuntimeError("缺少 xlrd 依赖，无法读取旧版 .xls 文件，请另存为 .xlsx 后重试。") from exc
    wb = xlrd.open_workbook(str(src))
    try:
        if sheet_name:
            if sheet_name not in wb.sheet_names():
                raise ValueError(f"工作表「{sheet_name}」不存在。")
            ws = wb.sheet_by_name(sheet_name)
        else:
            ws = wb.sheet_by_index(0)
        rows: list[list[Any]] = []
        for r in range(ws.nrows):
            row_vals: list[Any] = []
            for c in range(ws.ncols):
                cell = ws.cell(r, c)
                val = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        val = xlrd.xldate_as_datetime(val, wb.datemode)
                    except Exception:
                        pass
                elif cell.ctype == xlrd.XL_CELL_NUMBER and isinstance(val, float) and val.is_integer():
                    val = int(val)
                row_vals.append(val)
            rows.append(row_vals)
        return ws.name, rows
    finally:
        wb.release_resources()


def get_excel_sheets(src: str | os.PathLike[str]) -> list[str]:
    """获取表格文件的工作表列表（供界面下拉框调用）。"""
    p = Path(src)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在：{p.name}")
    ext = p.suffix.lower()
    if ext == ".xlsm":
        raise ValueError("不支持带宏的 .xlsm 文件，请另存为 .xlsx 后重试。")
    if ext == ".csv":
        return ["CSV"]
    if ext == ".xls":
        return _read_xls_sheets(p)
    if ext == ".xlsx":
        try:
            wb = openpyxl.load_workbook(str(p), read_only=True, data_only=True)
        except PermissionError as exc:
            raise PermissionError("文件正被 Excel 或其他程序占用，请先关闭后再试。") from exc
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()
    raise ValueError(f"不支持的文件格式：{ext or '无扩展名'}")


def get_excel_columns(
    src: str | os.PathLike[str],
    sheet: Optional[str] = None,
    header_row: int = 1,
) -> list[str]:
    """读取指定工作表和表头行的列名列表（供界面下拉框调用）。"""
    if header_row < 1 or header_row > 50:
        raise ValueError("表头行号必须在 1 至 50 之间。")
    p = Path(src)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在：{p.name}")
    ext = p.suffix.lower()
    if ext == ".xlsm":
        raise ValueError("不支持带宏的 .xlsm 文件，请另存为 .xlsx 后重试。")

    raw_row: list[Any] = []
    if ext == ".csv":
        rows = _read_csv_rows(p)
        if header_row <= len(rows):
            raw_row = rows[header_row - 1]
    elif ext == ".xls":
        _, rows = _read_xls_rows(p, sheet)
        if header_row <= len(rows):
            raw_row = rows[header_row - 1]
    elif ext == ".xlsx":
        try:
            wb = openpyxl.load_workbook(str(p), read_only=True, data_only=True)
        except PermissionError as exc:
            raise PermissionError("文件正被 Excel 或其他程序占用，请先关闭后再试。") from exc
        try:
            ws = wb[sheet] if (sheet and sheet in wb.sheetnames) else wb[wb.sheetnames[0]]
            for idx, row in enumerate(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True), start=header_row):
                raw_row = list(row)
                break
        finally:
            wb.close()
    else:
        raise ValueError(f"不支持的文件格式：{ext or '无扩展名'}")

    headers = _normalize_header(raw_row)
    return [h for h in headers if h != ""]


def _snapshot_cell_style(cell: Any) -> dict[str, Any]:
    return {
        "font": copy(cell.font) if cell.has_style else None,
        "fill": copy(cell.fill) if cell.has_style else None,
        "border": copy(cell.border) if cell.has_style else None,
        "alignment": copy(cell.alignment) if cell.has_style else None,
        "number_format": cell.number_format if cell.has_style else None,
    }


def _apply_cell_style(target_cell: Any, style: Optional[dict[str, Any]]) -> None:
    if not style:
        return
    if style.get("font") is not None:
        target_cell.font = copy(style["font"])
    if style.get("fill") is not None:
        target_cell.fill = copy(style["fill"])
    if style.get("border") is not None:
        target_cell.border = copy(style["border"])
    if style.get("alignment") is not None:
        target_cell.alignment = copy(style["alignment"])
    if style.get("number_format"):
        target_cell.number_format = style["number_format"]


def _apply_default_header_style(ws: Any, row_idx: int, col_count: int) -> None:
    bold_font = Font(bold=True)
    header_fill = PatternFill(start_color="E8F1EE", end_color="E8F1EE", fill_type="solid")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in range(1, col_count + 1):
        c = ws.cell(row=row_idx, column=col)
        c.font = bold_font
        c.fill = header_fill
        c.border = border
        c.alignment = Alignment(vertical="center")


def _auto_fit_columns(ws: Any, max_col: int, col_widths: Optional[dict[int, float]] = None) -> None:
    for col_idx in range(1, max_col + 1):
        letter = get_column_letter(col_idx)
        if col_widths and col_idx in col_widths and col_widths[col_idx]:
            ws.column_dimensions[letter].width = col_widths[col_idx]
        else:
            ws.column_dimensions[letter].width = 16


def _describe_header_diff(base_header: list[str], other_header: list[str]) -> str:
    base_set = set(base_header)
    other_set = set(other_header)
    missing = [h for h in base_header if h not in other_set]
    extra = [h for h in other_header if h not in base_set]
    parts: list[str] = []
    if missing:
        parts.append(f"缺少列：{', '.join(missing)}")
    if extra:
        parts.append(f"多余列：{', '.join(extra)}")
    if not parts:
        parts.append(f"列顺序或列数不一致（基准 {len(base_header)} 列，当前 {len(other_header)} 列）")
    return "表头不一致（" + "；".join(parts) + "）"


def split_excel(
    src: str | os.PathLike[str],
    sheet: Optional[str],
    key_column: str,
    out_dir: Optional[str | os.PathLike[str]],
    progress_cb: ProgressCallback = None,
    *,
    header_row: int = 1,
    payslip_mode: bool = False,
    max_groups: int = MAX_SPLIT_GROUPS,
    cancel_event: Any = None,
) -> dict[str, Any]:
    """F-01：按指定列拆分工作表。

    参数签名严格兼容需求文档第 6 节：
    split_excel(src, sheet, key_column, out_dir, progress_cb) -> dict
    """
    src_path = Path(src)
    fname = src_path.name or str(src)

    resolved_out_dir = ensure_output_dir(out_dir, fallback_source=src_path)
    logger = TaskLogger(resolved_out_dir, "Excel 按列拆分")
    logger.info(
        f"源文件：{src_path} | 工作表：{sheet or '默认第一个'} | 拆分列：{key_column} "
        f"| 表头行：{header_row} | 工资条模式：{payslip_mode}"
    )

    failed: list[tuple[str, str]] = []
    output_files: list[str] = []

    if not src_path.exists() or not src_path.is_file():
        reason = "源文件不存在或已被移动"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    ext = src_path.suffix.lower()
    if ext == ".xlsm":
        reason = "暂不支持带宏的 .xlsm 文件，请另存为 .xlsx 后重试"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)
    if ext not in SUPPORTED_SPLIT_EXTS:
        reason = f"不支持的文件格式（{ext or '无扩展名'}），仅支持 .xlsx / .xls / .csv"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    if header_row < 1 or header_row > 50:
        reason = "表头行号无效，请输入 1 至 50 之间的整数"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    # 读取所有行（.xlsx 同时采集样式快照以便原样保留/工资条复制）
    rows_values: list[list[Any]] = []
    rows_styles: Optional[list[list[dict[str, Any]]]] = None
    col_widths: dict[int, float] = {}
    row_heights: dict[int, float] = {}

    try:
        if ext == ".csv":
            rows_values = _read_csv_rows(src_path, logger=logger)
        elif ext == ".xls":
            used_sheet, rows_values = _read_xls_rows(src_path, sheet or None)
            logger.info(f"实际读取工作表：{used_sheet}")
        else:
            wb = openpyxl.load_workbook(str(src_path), data_only=True)
            try:
                if sheet and sheet.strip():
                    if sheet not in wb.sheetnames:
                        raise ValueError(f"工作表「{sheet}」不存在，可选工作表：{', '.join(wb.sheetnames)}")
                    ws = wb[sheet]
                else:
                    ws = wb[wb.sheetnames[0]]
                logger.info(f"实际读取工作表：{ws.title}")

                max_col = ws.max_column or 0
                max_row = ws.max_row or 0
                rows_styles = []
                for col_idx in range(1, max_col + 1):
                    letter = get_column_letter(col_idx)
                    dim = ws.column_dimensions.get(letter)
                    if dim and dim.width:
                        col_widths[col_idx] = float(dim.width)

                for r_idx in range(1, max_row + 1):
                    r_dim = ws.row_dimensions.get(r_idx)
                    if r_dim and r_dim.height:
                        row_heights[r_idx] = float(r_dim.height)
                    vals_r: list[Any] = []
                    styles_r: list[dict[str, Any]] = []
                    for c_idx in range(1, max_col + 1):
                        cell = ws.cell(row=r_idx, column=c_idx)
                        vals_r.append(cell.value)
                        styles_r.append(_snapshot_cell_style(cell))
                    rows_values.append(vals_r)
                    rows_styles.append(styles_r)
            finally:
                wb.close()
    except PermissionError as exc:
        reason = "文件正被 Excel 或其他程序占用，请先关闭文件后重试"
        logger.error(reason, exc)
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)
    except Exception as exc:
        reason = f"读取表格失败：{exc}"
        logger.error(reason, exc)
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    if len(rows_values) < header_row:
        reason = f"文件总行数不足（仅 {len(rows_values)} 行），无法读取第 {header_row} 行作为表头"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    raw_header = rows_values[header_row - 1]
    headers = _normalize_header(raw_header)
    col_count = len(headers)
    if col_count == 0:
        reason = f"第 {header_row} 行表头为空，请检查表头行设置"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    # 查找拆分列索引
    key_col_idx: Optional[int] = None
    target_key = "" if key_column is None else str(key_column).strip()
    for idx, h in enumerate(headers):
        if h == target_key:
            key_col_idx = idx
            break
    if key_col_idx is None:
        reason = f"所选拆分列「{target_key}」不存在（可用列：{', '.join(h for h in headers if h)}）"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    # 提取有效数据行
    data_indices: list[int] = []
    for r_i in range(header_row, len(rows_values)):
        row_slice = rows_values[r_i][:col_count]
        if not _is_row_empty(row_slice):
            data_indices.append(r_i)

    if not data_indices:
        reason = "文件表头下方没有数据行，无法拆分"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    # 按唯一值分组，保持首次出现顺序（CSV 先按原始字符串分组，避免 100.50 与 100.5 改变分组键）
    groups: OrderedDict[str, list[int]] = OrderedDict()
    for r_i in data_indices:
        row = rows_values[r_i]
        raw_val = row[key_col_idx] if key_col_idx < len(row) else None
        if raw_val is None or str(raw_val).strip() == "":
            group_key = ""  # 空值统一归入 _空白
        elif isinstance(raw_val, float) and raw_val.is_integer():
            group_key = str(int(raw_val))
        else:
            group_key = str(raw_val).strip()
        groups.setdefault(group_key, []).append(r_i)

    # CSV 来源：分组完成后，对数据区做保守的列级数值推断（表头行上方标题行不参与）
    if ext == ".csv":
        data_rows_raw = [rows_values[r_i][:col_count] for r_i in data_indices]
        data_rows_typed = _infer_csv_numeric_columns(headers, data_rows_raw, logger=logger)
        for r_i, typed_row in zip(data_indices, data_rows_typed):
            rows_values[r_i] = typed_row

    base_stem = sanitize_filename_part(src_path.stem, empty_fallback="拆分结果")
    total_groups = len(groups)
    if max_groups > 0 and total_groups > max_groups:
        reason = (
            f"按「{target_key}」列拆分将生成 {total_groups} 个文件，超过单次上限 {max_groups} 个"
            "（请确认是否误选了唯一编号或身份证号列）"
        )
        logger.warn(reason)
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    ok_count = 0
    total_data_rows = 0
    cancelled = False

    logger.info(f"共识别 {len(data_indices)} 条数据行，将拆分为 {total_groups} 个文件。")

    for idx, (group_key, row_idx_list) in enumerate(groups.items(), start=1):
        if is_cancelled(cancel_event):
            cancelled = True
            logger.warn(f"用户取消了拆分任务，已完成 {ok_count}/{total_groups} 个文件。")
            break

        safe_key = sanitize_filename_part(group_key, empty_fallback="空白")
        if len(group_key) > 120:
            short_hash = hashlib.sha256(group_key.encode("utf-8")).hexdigest()[:6]
            safe_key = f"{safe_key[:113].rstrip('. ')}_{short_hash}"
            logger.warn(
                f"拆分键值过长（原长 {len(group_key)} 字符），文件名片段已截断至 {len(safe_key)} 字符并附加短哈希防撞名：{safe_key}"
            )
        desired_name = f"{base_stem}_{safe_key}.xlsx"
        target_path, _ = resolve_unique_path(Path(resolved_out_dir) / desired_name, logger=logger)
        out_name = Path(target_path).name

        emit_progress(progress_cb, idx - 1, total_groups, out_name)

        try:
            out_wb = openpyxl.Workbook()
            out_ws = out_wb.active
            out_ws.title = "拆分结果"

            current_out_row = 1

            def _write_row_from_src(src_r_idx: int, dest_r_idx: int, fallback_header_style: bool = False) -> None:
                vals = rows_values[src_r_idx]
                styles = rows_styles[src_r_idx] if rows_styles is not None else None
                for c_i in range(col_count):
                    val = vals[c_i] if c_i < len(vals) else None
                    cell = out_ws.cell(row=dest_r_idx, column=c_i + 1, value=val)
                    if styles is not None and c_i < len(styles):
                        _apply_cell_style(cell, styles[c_i])
                if styles is None and fallback_header_style:
                    _apply_default_header_style(out_ws, dest_r_idx, col_count)
                if (src_r_idx + 1) in row_heights:
                    out_ws.row_dimensions[dest_r_idx].height = row_heights[src_r_idx + 1]

            if payslip_mode:
                # 工资条模式：若表头行 > 1 先写入标题行，然后在每条数据行上方插入表头标题行
                for top_r in range(0, header_row - 1):
                    _write_row_from_src(top_r, current_out_row, fallback_header_style=True)
                    current_out_row += 1
                for item_i, data_r_idx in enumerate(row_idx_list):
                    if item_i > 0:
                        # 多行数据时留一行空行方便裁剪打印
                        current_out_row += 1
                    _write_row_from_src(header_row - 1, current_out_row, fallback_header_style=True)
                    current_out_row += 1
                    _write_row_from_src(data_r_idx, current_out_row, fallback_header_style=False)
                    current_out_row += 1
            else:
                # 普通模式：写入 1..header_row 表头，随后写入该组所有数据行
                for h_r in range(0, header_row):
                    _write_row_from_src(h_r, current_out_row, fallback_header_style=(h_r == header_row - 1))
                    current_out_row += 1
                for data_r_idx in row_idx_list:
                    _write_row_from_src(data_r_idx, current_out_row, fallback_header_style=False)
                    current_out_row += 1
                out_ws.freeze_panes = f"A{header_row + 1}"

            _auto_fit_columns(out_ws, col_count, col_widths if col_widths else None)
            out_wb.save(target_path)
            out_wb.close()

            ok_count += 1
            total_data_rows += len(row_idx_list)
            output_files.append(target_path)
        except Exception as exc:
            reason = f"写入拆分文件失败：{exc}"
            logger.error(f"{out_name} -> {reason}", exc)
            failed.append((out_name, reason))

        emit_progress(progress_cb, idx, total_groups, out_name)

    log_file = logger.finish(ok_count, failed, cancelled=cancelled)
    _trim_process_memory()
    return make_result(
        ok=ok_count,
        failed=failed,
        out_dir=resolved_out_dir,
        output_files=output_files,
        total_data_rows=total_data_rows,
        cancelled=cancelled,
        log_file=log_file,
    )


def _make_write_only_header_cells(ws: Any, headers: list[str]) -> list[WriteOnlyCell]:
    bold_font = Font(bold=True)
    header_fill = PatternFill(start_color="E8F1EE", end_color="E8F1EE", fill_type="solid")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    align = Alignment(vertical="center")
    cells: list[WriteOnlyCell] = []
    for h in headers:
        cell = WriteOnlyCell(ws, value=h)
        cell.font = bold_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = align
        cells.append(cell)
    return cells


def merge_excels(
    src_list: Iterable[str | os.PathLike[str]],
    out_dir: Optional[str | os.PathLike[str]],
    add_source_col: bool = False,
    progress_cb: ProgressCallback = None,
    *,
    cancel_event: Any = None,
) -> dict[str, Any]:
    """F-02：多个同表头 Excel / CSV 流式纵向合并为一张总表（低内存 write_only 模式）。

    参数签名严格兼容需求文档第 6 节：
    merge_excels(src_list, out_dir, add_source_col, progress_cb) -> dict
    """
    src_paths = [Path(p) for p in src_list]
    fallback = src_paths[0] if src_paths else None
    resolved_out_dir = ensure_output_dir(out_dir, fallback_source=fallback)
    logger = TaskLogger(resolved_out_dir, "Excel 多表合并")
    logger.info(f"待合并文件数：{len(src_paths)} | 添加来源列：{add_source_col}")

    failed: list[tuple[str, str]] = []
    if len(src_paths) < 2:
        reason = "多表合并至少需要选择 2 个文件"
        failed.append(("任务参数", reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, log_file=log_file)

    total = len(src_paths)
    base_header: Optional[list[str]] = None
    out_wb: Optional[openpyxl.Workbook] = None
    out_ws: Any = None
    total_rows = 0
    empty_files: list[str] = []
    ok_files = 0
    cancelled = False

    def _init_output_workbook(header_cols: list[str]) -> None:
        nonlocal out_wb, out_ws
        out_header = list(header_cols) + (["来源文件"] if add_source_col else [])
        out_wb = openpyxl.Workbook(write_only=True)
        out_ws = out_wb.create_sheet(title="合并结果")
        out_ws.freeze_panes = "A2"
        _auto_fit_columns(out_ws, len(out_header))
        out_ws.append(_make_write_only_header_cells(out_ws, out_header))

    def _abort_output_workbook() -> None:
        nonlocal out_wb, out_ws
        if out_ws is not None:
            try:
                out_ws.close()
            except Exception:
                pass
            out_ws = None
        if out_wb is not None:
            try:
                out_wb.close()
            except Exception:
                pass
            out_wb = None

    try:
        for idx, src_path in enumerate(src_paths, start=1):
            fname = src_path.name or str(src_path)
            if is_cancelled(cancel_event):
                cancelled = True
                logger.warn(f"用户取消了合并任务，已读取 {ok_files}/{total} 个文件。")
                break

            emit_progress(progress_cb, idx - 1, total, fname)

            if not src_path.exists() or not src_path.is_file():
                reason = "文件不存在或已被移动"
                logger.warn(f"跳过 {fname}：{reason}")
                failed.append((fname, reason))
                emit_progress(progress_cb, idx, total, fname)
                continue

            ext = src_path.suffix.lower()
            if ext == ".xlsm":
                reason = "不支持带宏的 .xlsm 文件，请另存为 .xlsx 后重试"
                logger.warn(f"跳过 {fname}：{reason}")
                failed.append((fname, reason))
                emit_progress(progress_cb, idx, total, fname)
                continue
            if ext not in SUPPORTED_MERGE_EXTS:
                reason = f"不支持的文件格式（{ext or '无扩展名'}）"
                logger.warn(f"跳过 {fname}：{reason}")
                failed.append((fname, reason))
                emit_progress(progress_cb, idx, total, fname)
                continue

            csv_enc = ""
            csv_delim = ","
            xls_rows: Optional[list[list[Any]]] = None
            xlsx_wb: Optional[openpyxl.Workbook] = None
            xlsx_iter: Optional[Iterator[tuple[Any, ...]]] = None

            try:
                if ext == ".csv":
                    csv_enc, csv_delim = _detect_csv_encoding_and_delimiter(src_path, logger=logger)
                    first_row = next(_iter_csv_rows(src_path, csv_enc, csv_delim), None)
                elif ext == ".xls":
                    _, xls_rows = _read_xls_rows(src_path, None)
                    first_row = xls_rows[0] if xls_rows else None
                else:
                    xlsx_wb = openpyxl.load_workbook(str(src_path), read_only=True, data_only=True)
                    ws = xlsx_wb[xlsx_wb.sheetnames[0]]
                    xlsx_iter = iter(ws.iter_rows(values_only=True))
                    first_row = next(xlsx_iter, None)
            except PermissionError as exc:
                if xlsx_wb is not None:
                    xlsx_wb.close()
                reason = "文件正被 Excel 或其他程序占用，请先关闭后重试"
                logger.error(f"跳过 {fname}：{reason}", exc)
                failed.append((fname, reason))
                emit_progress(progress_cb, idx, total, fname)
                continue
            except Exception as exc:
                if xlsx_wb is not None:
                    xlsx_wb.close()
                reason = f"文件读取失败或已损坏：{exc}"
                logger.error(f"跳过 {fname}：{reason}", exc)
                failed.append((fname, reason))
                emit_progress(progress_cb, idx, total, fname)
                continue

            if first_row is None:
                if xlsx_wb is not None:
                    xlsx_wb.close()
                reason = "文件为空，未找到表头"
                logger.warn(f"跳过 {fname}：{reason}")
                failed.append((fname, reason))
                emit_progress(progress_cb, idx, total, fname)
                continue

            cur_header = _normalize_header(list(first_row))
            if not cur_header:
                if xlsx_wb is not None:
                    xlsx_wb.close()
                reason = "首行表头为空，无法合并"
                logger.warn(f"跳过 {fname}：{reason}")
                failed.append((fname, reason))
                emit_progress(progress_cb, idx, total, fname)
                continue

            col_order: Optional[list[int]] = None
            if base_header is None:
                base_header = cur_header
                logger.info(f"基准表头（来自 {fname}）：{base_header}")
                _init_output_workbook(base_header)
            elif cur_header != base_header:
                if (
                    len(cur_header) == len(base_header)
                    and len(set(cur_header)) == len(cur_header)
                    and set(cur_header) == set(base_header)
                ):
                    col_index_map = {name: i for i, name in enumerate(cur_header)}
                    col_order = [col_index_map[name] for name in base_header]
                    logger.info(f"文件 {fname} 列顺序与基准不同，已按列名自动对齐合并。")
                else:
                    if xlsx_wb is not None:
                        xlsx_wb.close()
                    reason = _describe_header_diff(base_header, cur_header)
                    logger.warn(f"跳过 {fname}：{reason}")
                    failed.append((fname, reason))
                    emit_progress(progress_cb, idx, total, fname)
                    continue

            col_count = len(base_header)
            cur_file_rows = 0
            limit_exceeded = False
            overflow_total_in_file = 0

            try:
                if ext == ".csv":
                    col_types, csv_row_cnt = _infer_csv_col_types_streaming(
                        src_path, csv_enc, csv_delim, base_header, col_order, logger=logger
                    )
                    if total_rows + csv_row_cnt > MAX_MERGE_ROWS:
                        limit_exceeded = True
                        overflow_total_in_file = csv_row_cnt
                    else:
                        row_iter = _iter_csv_rows(src_path, csv_enc, csv_delim)
                        next(row_iter, None)  # 跳过表头
                        for raw_r in row_iter:
                            if cur_file_rows % 2000 == 0 and is_cancelled(cancel_event):
                                cancelled = True
                                break
                            if col_order is not None:
                                row_slice: list[Any] = [raw_r[c_i] if c_i < len(raw_r) else None for c_i in col_order]
                            else:
                                row_slice = list(raw_r[:col_count])
                                if len(row_slice) < col_count:
                                    row_slice.extend([None] * (col_count - len(row_slice)))
                            if _is_row_empty(row_slice):
                                continue
                            for c_i, kind in col_types.items():
                                v = row_slice[c_i]
                                if isinstance(v, str) and v.strip() != "":
                                    s = v.strip()
                                    row_slice[c_i] = float(s) if kind == "float" else int(s)
                            if add_source_col:
                                row_slice.append(fname)
                            out_ws.append(row_slice)
                            cur_file_rows += 1
                elif ext == ".xls":
                    assert xls_rows is not None
                    for row_pos, raw_r in enumerate(xls_rows[1:], start=1):
                        if cur_file_rows % 2000 == 0 and is_cancelled(cancel_event):
                            cancelled = True
                            break
                        if col_order is not None:
                            row_slice = [raw_r[c_i] if c_i < len(raw_r) else None for c_i in col_order]
                        else:
                            row_slice = list(raw_r[:col_count])
                            if len(row_slice) < col_count:
                                row_slice.extend([None] * (col_count - len(row_slice)))
                        if _is_row_empty(row_slice):
                            continue
                        if total_rows + cur_file_rows + 1 > MAX_MERGE_ROWS:
                            limit_exceeded = True
                            rest_cnt = cur_file_rows + 1
                            for rem_r in xls_rows[row_pos + 1 :]:
                                if not _is_row_empty(rem_r[:col_count]):
                                    rest_cnt += 1
                            overflow_total_in_file = rest_cnt
                            break
                        if add_source_col:
                            row_slice.append(fname)
                        out_ws.append(row_slice)
                        cur_file_rows += 1
                else:
                    assert xlsx_iter is not None
                    for raw_r in xlsx_iter:
                        if cur_file_rows % 2000 == 0 and is_cancelled(cancel_event):
                            cancelled = True
                            break
                        if col_order is not None:
                            row_slice = [raw_r[c_i] if c_i < len(raw_r) else None for c_i in col_order]
                        else:
                            row_slice = list(raw_r[:col_count])
                            if len(row_slice) < col_count:
                                row_slice.extend([None] * (col_count - len(row_slice)))
                        if _is_row_empty(row_slice):
                            continue
                        if total_rows + cur_file_rows + 1 > MAX_MERGE_ROWS:
                            limit_exceeded = True
                            rest_cnt = cur_file_rows + 1
                            for rem_r in xlsx_iter:
                                if not _is_row_empty(rem_r[:col_count]):
                                    rest_cnt += 1
                            overflow_total_in_file = rest_cnt
                            break
                        if add_source_col:
                            row_slice.append(fname)
                        out_ws.append(row_slice)
                        cur_file_rows += 1
            finally:
                if xlsx_wb is not None:
                    xlsx_wb.close()
                xls_rows = None

            if cancelled:
                logger.warn(f"用户在读取 {fname} 时取消了合并任务。")
                break

            if limit_exceeded:
                sum_cnt = total_rows + overflow_total_in_file
                reason = (
                    f"已累计 {total_rows:,} 行，本文件 {overflow_total_in_file:,} 行，合计 {sum_cnt:,} 行，"
                    f"超过单次合并 {MAX_MERGE_ROWS:,} 行上限，请分批处理"
                )
                logger.error(reason)
                failed.append((fname, reason))
                _abort_output_workbook()
                log_file = logger.finish(0, failed, cancelled=cancelled)
                _trim_process_memory()
                return make_result(
                    0,
                    failed,
                    resolved_out_dir,
                    total_rows=0,
                    empty_files=empty_files,
                    cancelled=cancelled,
                    log_file=log_file,
                )

            if cur_file_rows == 0:
                empty_files.append(fname)
            total_rows += cur_file_rows
            ok_files += 1
            logger.info(f"已读取 {fname}：{cur_file_rows} 行数据")
            emit_progress(progress_cb, idx, total, fname)

        if cancelled or ok_files == 0 or base_header is None or out_wb is None:
            _abort_output_workbook()
            log_file = logger.finish(0, failed, cancelled=cancelled, cancel_note="未生成残缺合并文件")
            _trim_process_memory()
            return make_result(
                0,
                failed,
                resolved_out_dir,
                total_rows=0,
                empty_files=empty_files,
                cancelled=cancelled,
                log_file=log_file,
            )

        desired_name = f"合并结果_{make_timestamp()}.xlsx"
        target_path, _ = resolve_unique_path(Path(resolved_out_dir) / desired_name, logger=logger)

        try:
            out_wb.save(target_path)
            out_wb.close()
            out_wb = None
            out_ws = None
            empty_note = f"（其中 {len(empty_files)} 个文件 0 行数据：{', '.join(empty_files)}）" if empty_files else ""
            logger.info(f"合并完成，输出文件：{target_path}，共合并 {ok_files} 个文件、{total_rows:,} 行数据{empty_note}。")
        except Exception as exc:
            _abort_output_workbook()
            reason = f"保存合并结果失败：{exc}"
            logger.error(reason, exc)
            failed.append((Path(target_path).name, reason))
            log_file = logger.finish(0, failed, cancelled=cancelled)
            _trim_process_memory()
            return make_result(
                0,
                failed,
                resolved_out_dir,
                total_rows=0,
                empty_files=empty_files,
                cancelled=cancelled,
                log_file=log_file,
            )
    finally:
        _abort_output_workbook()
        _trim_process_memory()

    log_file = logger.finish(ok_files, failed, cancelled=cancelled)
    return make_result(
        ok=ok_files,
        failed=failed,
        out_dir=resolved_out_dir,
        output_file=target_path,
        total_rows=total_rows,
        empty_files=empty_files,
        cancelled=cancelled,
        log_file=log_file,
    )
