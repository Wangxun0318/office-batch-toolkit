"""公共工具模块：输出目录、重名防覆盖、日志写入、进度回调、统一返回结构与通用校验。"""

from __future__ import annotations

import os
import re
import sys
import tempfile
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Iterable, Optional

ProgressCallback = Optional[Callable[[int, int, str], None]]

# Windows 非法文件名字符（含控制字符 0x00-0x1f）
_ILLEGAL_FILENAME_RE = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
# Windows 保留设备名
_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def make_timestamp() -> str:
    """返回 YYYYMMDD_HHMMSS 格式时间戳。"""
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def make_output_dir(base_dir: str | os.PathLike[str], prefix: str = "output") -> str:
    """在 base_dir 下生成带时间戳的输出目录（若已存在则追加序号），确保可写并返回绝对路径。"""
    base = Path(base_dir).expanduser().resolve()
    if base.is_file():
        base = base.parent
    ts = make_timestamp()
    candidate = base / f"{prefix}_{ts}"
    idx = 2
    while candidate.exists():
        candidate = base / f"{prefix}_{ts}_{idx}"
        idx += 1
    candidate.mkdir(parents=True, exist_ok=True)
    return str(candidate)


def ensure_output_dir(
    out_dir: Optional[str | os.PathLike[str]],
    fallback_source: Optional[str | os.PathLike[str]] = None,
    prefix: str = "output",
) -> str:
    """若 out_dir 已指定则创建并校验可写；否则在源文件同级自动创建 output_时间戳 目录。"""
    if out_dir and str(out_dir).strip():
        target = Path(out_dir).expanduser().resolve()
        try:
            target.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise PermissionError(f"无法创建输出文件夹「{target}」，请检查路径或权限。") from exc
        check_dir_writable(target)
        return str(target)

    if fallback_source:
        src_path = Path(fallback_source).expanduser().resolve()
        base = src_path.parent if src_path.is_file() or not src_path.exists() else src_path
    else:
        base = Path.cwd()
    created = make_output_dir(base, prefix=prefix)
    check_dir_writable(created)
    return created


def check_dir_writable(dir_path: str | os.PathLike[str]) -> None:
    """校验目录是否存在且可写，不可写时抛出带中文提示的 PermissionError。"""
    p = Path(dir_path)
    if not p.exists() or not p.is_dir():
        raise PermissionError(f"输出目录不存在：{p}")
    try:
        fd, tmp_name = tempfile.mkstemp(prefix=".write_test_", dir=str(p))
        os.close(fd)
        os.unlink(tmp_name)
    except OSError as exc:
        raise PermissionError(f"输出目录不可写（请检查磁盘权限或更换输出目录）：{p}") from exc


def sanitize_filename_part(text: Any, empty_fallback: str = "空白", max_len: int = 120) -> str:
    """清洗用于文件名的片段：非法字符替换为下划线，处理空值、尾随空格/点与 Windows 保留名。"""
    if text is None:
        return empty_fallback
    s = str(text).strip()
    if not s:
        return empty_fallback
    s = _ILLEGAL_FILENAME_RE.sub("_", s)
    # 去除首尾空白及 Windows 不允许的尾随点/空格
    s = s.strip().rstrip(". ")
    if not s:
        return empty_fallback
    if s.split(".")[0].strip().upper() in _RESERVED_NAMES:
        s = f"_{s}"
    if len(s) > max_len:
        s = s[:max_len].rstrip(". ") or empty_fallback
    return s


def is_reserved_filename(filename: str) -> bool:
    """判断单个文件名（不含路径）是否命中 Windows 系统保留名（CON/PRN/AUX/NUL/COM1–9/LPT1–9）。"""
    if not filename or not filename.strip():
        return False
    base_before_dot = filename.strip().split(".")[0].strip().upper()
    return base_before_dot in _RESERVED_NAMES


def has_illegal_chars_only(filename: str) -> bool:
    """判断单个文件名是否为空、为 . / ..、包含 Windows 非法字符或以点/空格结尾（不含保留名判断）。"""
    if not filename or not filename.strip():
        return True
    stripped = filename.strip()
    if stripped in (".", ".."):
        return True
    if _ILLEGAL_FILENAME_RE.search(filename):
        return True
    if filename.endswith(".") or filename.endswith(" "):
        return True
    return False


def has_illegal_filename_chars(filename: str) -> bool:
    """判断单个文件名（不含路径）是否包含非法字符或为 Windows 保留名。"""
    return has_illegal_chars_only(filename) or is_reserved_filename(filename)


def resolve_unique_path(
    target_path: str | os.PathLike[str],
    logger: Optional["TaskLogger"] = None,
) -> tuple[str, bool]:
    """防覆盖：若目标路径已存在，自动在扩展名前追加 _2、_3... 并返回 (最终路径, 是否发生重名改名)。"""
    p = Path(target_path)
    if not p.exists():
        return str(p), False

    parent = p.parent
    stem = p.stem
    suffix = p.suffix
    idx = 2
    while True:
        candidate = parent / f"{stem}_{idx}{suffix}"
        if not candidate.exists():
            if logger is not None:
                logger.info(f"输出文件重名，已自动改名为：{candidate.name}（原目标：{p.name}）")
            return str(candidate), True
        idx += 1


def make_result(
    ok: int = 0,
    failed: Optional[list[tuple[str, str]]] = None,
    out_dir: str = "",
    **extra: Any,
) -> dict[str, Any]:
    """统一返回结构：{"ok": int, "failed": list[(文件名, 原因)], "out_dir": str, ...}。"""
    result: dict[str, Any] = {
        "ok": int(ok),
        "failed": list(failed) if failed else [],
        "out_dir": str(out_dir) if out_dir else "",
    }
    result.update(extra)
    return result


def emit_progress(progress_cb: ProgressCallback, current: int, total: int, filename: str) -> None:
    """安全调用进度回调 progress_cb(当前数, 总数, 当前文件名)。"""
    if progress_cb is None:
        return
    try:
        progress_cb(int(current), int(total), str(filename))
    except Exception:
        # 回调异常不应破坏核心处理流程
        pass


def is_cancelled(cancel_event: Any) -> bool:
    """检查取消事件是否已触发。"""
    if cancel_event is None:
        return False
    is_set = getattr(cancel_event, "is_set", None)
    if callable(is_set):
        return bool(is_set())
    return bool(cancel_event)


def validate_input_files(
    src_list: Iterable[str | os.PathLike[str]],
    allowed_exts: Optional[set[str]] = None,
    min_count: int = 1,
) -> tuple[list[str], list[tuple[str, str]]]:
    """批量预校验文件存在与扩展名合法性。返回 (有效路径列表, 失败列表[(文件名, 原因)])。"""
    valid: list[str] = []
    failed: list[tuple[str, str]] = []
    normalized_exts = {e.lower() for e in allowed_exts} if allowed_exts else None

    for item in src_list:
        p = Path(item)
        name = p.name or str(item)
        if not p.exists() or not p.is_file():
            failed.append((name, "文件不存在或已被移动"))
            continue
        ext = p.suffix.lower()
        if ext == ".xlsm":
            failed.append((name, "暂不支持带宏的 .xlsm 文件，请另存为 .xlsx 后重试"))
            continue
        if normalized_exts is not None and ext not in normalized_exts:
            failed.append((name, f"不支持的文件格式（{ext or '无扩展名'}）"))
            continue
        valid.append(str(p.resolve()))

    if len(valid) < min_count and not failed:
        raise ValueError(f"请至少选择 {min_count} 个有效文件。")

    return valid, failed


def format_bytes(size: int) -> str:
    """将字节数格式化为易读的 KB / MB 字符串。"""
    if size < 1024:
        return f"{size} B"
    if size < 1024 * 1024:
        return f"{size / 1024:.1f} KB"
    return f"{size / (1024 * 1024):.2f} MB"


class TaskLogger:
    """将任务过程、中文错误原因与技术堆栈实时写入输出目录的 log.txt。"""

    def __init__(self, out_dir: str | os.PathLike[str], task_name: str) -> None:
        self.out_dir = Path(out_dir)
        self.out_dir.mkdir(parents=True, exist_ok=True)
        self.log_path = self.out_dir / "log.txt"
        self.task_name = task_name
        self.write_error: Optional[str] = None
        self.info(f"========== 开始任务：{task_name} ==========")
        self.info("隐私提示：本日志仅保存在本地，可能包含文件名、路径或表头字段名，如需发给他人排查请先检查并脱敏。")

    def _write_line(self, text: str) -> None:
        try:
            with open(self.log_path, "a", encoding="utf-8") as f:
                f.write(text + "\n")
        except OSError as exc:
            if self.write_error is None:
                self.write_error = str(exc)
                print(f"[WARN] 无法写入日志文件 {self.log_path}：{exc}", file=sys.stderr)

    def _append(self, level: str, message: str) -> None:
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._write_line(f"[{ts}] [{level}] {message}")

    def info(self, message: str) -> None:
        self._append("INFO", message)

    def warn(self, message: str) -> None:
        self._append("WARN", message)

    def error(
        self,
        message: str,
        exc: Optional[BaseException] = None,
        *,
        include_traceback: bool = False,
    ) -> None:
        self._append("ERROR", message)
        if include_traceback and exc is not None:
            tb = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__)).strip()
            if tb:
                for line in tb.splitlines():
                    self._append("TRACE", line)

    def finish(
        self,
        ok: int,
        failed: list[tuple[str, str]],
        cancelled: bool = False,
        cancel_note: str = "已完成结果已保留",
    ) -> str:
        status = f"已取消（{cancel_note}）" if cancelled else "已完成"
        self.info(f"任务状态：{status} | 成功：{ok} | 失败：{len(failed)}")
        for fname, reason in failed:
            self.warn(f"失败项：{fname} -> {reason}")
        self.info(f"========== 结束任务：{self.task_name} ==========\n")
        return str(self.log_path) if self.log_path.exists() else ""
