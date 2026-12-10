"""模块 C：批量重命名 (F-05) 与图片批量压缩改尺寸 (F-06)。"""

from __future__ import annotations

import json
import os
import re
import shutil
import uuid
from pathlib import Path
from typing import Any, Iterable, Optional

from PIL import Image, ImageOps

from .common import (
    ProgressCallback,
    TaskLogger,
    emit_progress,
    ensure_output_dir,
    format_bytes,
    has_illegal_chars_only,
    has_illegal_filename_chars,
    is_cancelled,
    is_reserved_filename,
    make_result,
    make_timestamp,
    resolve_unique_path,
)

SUPPORTED_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp"}
MAX_IMAGE_FILE_BYTES = 100 * 1024 * 1024  # 单张图片 100 MB 上限
MAX_IMAGE_PIXELS = 89_478_485  # ~89.5MP（与 Pillow 默认解压炸弹阈值一致）
MAX_IMAGE_EDGE = 20_000  # 单边最大像素硬上限
MAX_BATCH_IMAGES = 2_000  # 单次批量处理图片张数上限
MAX_WINDOWS_PATH_LEN = 255


def plan_rename(
    file_list: Iterable[str | os.PathLike[str]],
    rules: Optional[dict[str, Any]],
) -> list[tuple[str, str]]:
    """F-05 预览：仅根据规则计算 (原文件路径, 新文件名) 列表，绝不修改磁盘文件。

    rules 支持字段：
    - prefix: str          前缀
    - suffix: str          后缀（扩展名前）
    - find: str            查找文本
    - replace: str         替换为文本
    - use_seq: bool        是否启用序号（若未显式设置但传入 seq_start/seq_digits/seq_pos 则自动启用）
    - seq_start: int       起始序号，默认 1
    - seq_digits: int      序号位数，默认 3（如 001）
    - seq_pos: str         'prefix'（名前）或 'suffix'（名后，默认）
    - seq_sep: str         序号连接符，默认 '_'
    - ext_case: str        'keep'（保持）| 'lower'（小写）| 'upper'（大写）
    """
    cfg = dict(rules or {})
    prefix = str(cfg.get("prefix", "") or "")
    suffix = str(cfg.get("suffix", "") or "")
    find_text = str(cfg.get("find", "") or "")
    replace_text = str(cfg.get("replace", "") or "")

    if "use_seq" in cfg:
        use_seq = bool(cfg["use_seq"])
    else:
        use_seq = any(k in cfg for k in ("seq_start", "seq_digits", "seq_pos"))

    raw_start = cfg.get("seq_start", 1)
    if isinstance(raw_start, bool) or (isinstance(raw_start, float) and not raw_start.is_integer()):
        raise ValueError("起始序号必须是大于等于 0 的整数。")
    try:
        seq_start = int(str(raw_start).strip())
    except (TypeError, ValueError) as exc:
        raise ValueError("起始序号必须是大于等于 0 的整数。") from exc
    if seq_start < 0:
        raise ValueError("起始序号不能为负数。")

    raw_digits = cfg.get("seq_digits", 3)
    if isinstance(raw_digits, bool) or (isinstance(raw_digits, float) and not raw_digits.is_integer()):
        raise ValueError("序号位数必须是大于等于 1 的整数。")
    try:
        seq_digits = int(str(raw_digits).strip())
    except (TypeError, ValueError) as exc:
        raise ValueError("序号位数必须是大于等于 1 的整数。") from exc
    if seq_digits < 1:
        raise ValueError("序号位数必须大于等于 1。")

    seq_pos_raw = str(cfg.get("seq_pos", "suffix") or "suffix").strip().lower()
    seq_is_prefix = seq_pos_raw in ("prefix", "before", "front", "名前")
    seq_sep = str(cfg.get("seq_sep", "_") if cfg.get("seq_sep") is not None else "_")
    ext_case = str(cfg.get("ext_case", "keep") or "keep").strip().lower()

    plan: list[tuple[str, str]] = []
    for idx, item in enumerate(file_list):
        src_str = str(item)
        p = Path(src_str)
        stem = p.stem
        ext = p.suffix

        if find_text:
            stem = stem.replace(find_text, replace_text)

        stem = f"{prefix}{stem}{suffix}"

        if use_seq:
            seq_str = str(seq_start + idx).zfill(seq_digits)
            if seq_is_prefix:
                stem = f"{seq_str}{seq_sep}{stem}" if stem else seq_str
            else:
                stem = f"{stem}{seq_sep}{seq_str}" if stem else seq_str

        if ext_case == "lower":
            ext = ext.lower()
        elif ext_case == "upper":
            ext = ext.upper()

        new_name = f"{stem}{ext}"
        plan.append((src_str, new_name))

    return plan


def find_rename_warnings(
    plan: list[tuple[str, str]],
    in_place: bool = False,
    out_dir: Optional[str | os.PathLike[str]] = None,
) -> dict[int, str]:
    """检测复制模式下输出目录已存在同名文件的非阻断提示（执行时将自动追加 _2 防覆盖）。"""
    warnings: dict[int, str] = {}
    if in_place or not out_dir or not str(out_dir).strip():
        return warnings
    out_dir_path = Path(out_dir).expanduser()
    if not out_dir_path.exists() or not out_dir_path.is_dir():
        return warnings
    resolved_out = out_dir_path.resolve()
    for idx, (_src_str, new_name) in enumerate(plan):
        if not new_name or not new_name.strip():
            continue
        if (resolved_out / new_name).exists():
            warnings[idx] = "输出目录已存在同名文件，执行时将自动追加 _2 防覆盖"
    return warnings


def find_rename_conflicts(
    plan: list[tuple[str, str]],
    in_place: bool = False,
    out_dir: Optional[str | os.PathLike[str]] = None,
) -> dict[int, str]:
    """检测重命名预览计划中的阻断性冲突，返回 {行索引: 冲突原因}。

    阻断项包括：空名、非法字符/保留名、列表内部重名、路径超长，以及原地模式下同目录已有同名非本批文件。
    复制模式下输出目录已有同名文件属于防覆盖提醒（见 find_rename_warnings），不阻断执行。
    """
    conflicts: dict[int, str] = {}
    seen: dict[tuple[str, str], list[int]] = {}
    src_resolved_set: set[str] = set()
    for src_str, _ in plan:
        try:
            src_resolved_set.add(str(Path(src_str).resolve()).lower())
        except OSError:
            src_resolved_set.add(str(Path(src_str)).lower())

    out_dir_path: Optional[Path] = None
    if not in_place and out_dir and str(out_dir).strip():
        out_dir_path = Path(out_dir).expanduser().resolve()

    for idx, (src_str, new_name) in enumerate(plan):
        if not new_name or not new_name.strip():
            conflicts[idx] = "新文件名为空"
            continue
        if new_name.startswith(".") and not Path(src_str).name.startswith("."):
            conflicts[idx] = "新文件名缺少主名（仅剩扩展名）"
            continue
        if is_reserved_filename(new_name):
            conflicts[idx] = "与 Windows 系统保留名（CON/PRN/AUX/NUL/COM1–9/LPT1–9）冲突"
            continue
        if has_illegal_chars_only(new_name):
            conflicts[idx] = "新文件名包含非法字符（\\ / : * ? \" < > |）或尾部点/空格"
            continue

        # 路径长度与原地模式磁盘已有文件冲突检查
        if in_place:
            target_path = Path(src_str).parent / new_name
            if len(str(target_path)) > MAX_WINDOWS_PATH_LEN:
                conflicts[idx] = f"目标完整路径超过 {MAX_WINDOWS_PATH_LEN} 字符，Windows 可能无法保存"
                continue
            if target_path.exists():
                try:
                    target_key = str(target_path.resolve()).lower()
                except OSError:
                    target_key = str(target_path).lower()
                if target_key not in src_resolved_set:
                    conflicts[idx] = "同目录已存在同名文件"
                    continue
        elif out_dir_path is not None:
            target_path = out_dir_path / new_name
            if len(str(target_path)) > MAX_WINDOWS_PATH_LEN:
                conflicts[idx] = f"目标完整路径超过 {MAX_WINDOWS_PATH_LEN} 字符，Windows 可能无法保存"
                continue
        else:
            # 输出目录留空时按默认同级 output_YYYYMMDD_HHMMSS 估算目标路径长度
            est_target = Path(src_str).parent / "output_20260101_000000" / new_name
            if len(str(est_target)) > MAX_WINDOWS_PATH_LEN:
                conflicts[idx] = f"默认输出路径预计超过 {MAX_WINDOWS_PATH_LEN} 字符，请缩短文件名或选择更浅的输出目录"
                continue

        # Windows 路径大小写不敏感；原地改名按各自父目录分组判重，复制模式按统一输出目录判重
        scope = str(Path(src_str).parent).lower() if in_place else "__out__"
        key = (scope, new_name.lower())
        seen.setdefault(key, []).append(idx)

    for indices in seen.values():
        if len(indices) > 1:
            for idx in indices:
                conflicts[idx] = "与列表内其他文件新名重复"

    return conflicts


def apply_rename(
    plan: list[tuple[str, str]],
    out_dir: Optional[str | os.PathLike[str]],
    in_place: bool = False,
    progress_cb: ProgressCallback = None,
    cancel_event: Any = None,
    *,
    write_undo: bool = True,
) -> dict[str, Any]:
    """F-05 执行：默认复制到输出文件夹并改名（绝不碰原文件）；in_place=True 时才原地改名。

    参数签名严格兼容需求文档第 6 节：
    apply_rename(plan, out_dir, in_place=False) -> dict
    """
    items = list(plan)
    fallback = items[0][0] if items else None
    if in_place:
        # 原地改名模式：日志保存到用户指定 out_dir 或首个源文件同级目录
        if out_dir and str(out_dir).strip():
            resolved_out_dir = ensure_output_dir(out_dir, fallback_source=fallback)
        elif fallback:
            resolved_out_dir = str(Path(fallback).expanduser().resolve().parent)
        else:
            resolved_out_dir = str(Path.cwd())
    else:
        resolved_out_dir = ensure_output_dir(out_dir, fallback_source=fallback)

    mode_label = "批量重命名（原地改名）" if in_place else "批量重命名（复制到新文件夹）"
    logger = TaskLogger(resolved_out_dir, mode_label)
    logger.info(f"待处理文件数：{len(items)} | 模式：{'原地改名' if in_place else '复制到输出文件夹'}")

    failed: list[tuple[str, str]] = []
    conflicts: list[tuple[str, str]] = []
    output_files: list[str] = []
    path_mapping: dict[str, str] = {}

    if not items:
        failed.append(("任务参数", "没有可重命名的文件，请先添加文件并预览"))
        log_file = logger.finish(0, failed)
        return make_result(
            0,
            failed,
            resolved_out_dir,
            conflicts=conflicts,
            path_mapping=path_mapping,
            log_file=log_file,
        )

    total = len(items)
    ok_count = 0
    cancelled = False

    undo_file = ""
    if not in_place:
        for idx, (src_str, new_name) in enumerate(items, start=1):
            src_path = Path(src_str)
            orig_name = src_path.name or src_str

            if is_cancelled(cancel_event):
                cancelled = True
                logger.warn(f"用户取消了重命名任务，已完成 {ok_count}/{total} 个文件。")
                break

            emit_progress(progress_cb, idx - 1, total, orig_name)

            if not src_path.exists() or not src_path.is_file():
                reason = "源文件不存在或已被移动"
                logger.warn(f"跳过 {orig_name}：{reason}")
                failed.append((orig_name, reason))
                emit_progress(progress_cb, idx, total, orig_name)
                continue

            if is_reserved_filename(new_name):
                reason = f"目标文件名「{new_name}」与 Windows 系统保留名（CON/PRN/AUX/NUL/COM1–9/LPT1–9）冲突"
                logger.warn(f"跳过 {orig_name}：{reason}")
                failed.append((orig_name, reason))
                emit_progress(progress_cb, idx, total, orig_name)
                continue
            if has_illegal_chars_only(new_name):
                reason = f"目标文件名「{new_name}」包含非法字符或尾部点/空格"
                logger.warn(f"跳过 {orig_name}：{reason}")
                failed.append((orig_name, reason))
                emit_progress(progress_cb, idx, total, orig_name)
                continue

            try:
                desired_path = Path(resolved_out_dir) / new_name
                final_path, renamed_conflict = resolve_unique_path(desired_path, logger=logger)
                shutil.copy2(str(src_path), final_path)
                if renamed_conflict:
                    conflicts.append((new_name, Path(final_path).name))
                output_files.append(final_path)
                path_mapping[src_str] = final_path
                ok_count += 1
                logger.info(f"已复制改名：{orig_name} -> {Path(final_path).name}")
            except PermissionError as exc:
                reason = "文件正被其他程序占用或无写入权限"
                logger.error(f"{orig_name} -> {reason}", exc)
                failed.append((orig_name, reason))
            except Exception as exc:
                reason = f"重命名失败：{exc}"
                logger.error(f"{orig_name} -> {reason}", exc)
                failed.append((orig_name, reason))

            emit_progress(progress_cb, idx, total, orig_name)
    else:
        # 执行前复核一次原地冲突，防止预览后磁盘上新增同名文件导致意外追加 _2
        pre_conflicts = find_rename_conflicts(items, in_place=True)
        if pre_conflicts:
            for c_idx, c_reason in pre_conflicts.items():
                orig_n = Path(items[c_idx][0]).name or items[c_idx][0]
                logger.warn(f"执行前复核拦截 {orig_n}：{c_reason}")
                failed.append((orig_n, f"执行前复核失败：{c_reason}"))
            log_file = logger.finish(0, failed)
            return make_result(
                0,
                failed,
                resolved_out_dir,
                output_files=output_files,
                conflicts=conflicts,
                path_mapping=path_mapping,
                undo_file="",
                cancelled=False,
                log_file=log_file,
            )

        # 原地改名采用两阶段重命名 + 按目录崩溃恢复日志 + 一次性撤销清单：
        # 阶段 1 或阶段 2 遇任意错误/取消均整体回滚；仅在回滚本身失败时保留恢复日志。
        staged: list[tuple[str, Path, Path, str, str]] = []
        unchanged_items: list[tuple[str, str]] = []
        journal_tag = f".__rename_journal_{make_timestamp()}_{uuid.uuid4().hex[:6]}.json"
        journal_paths: dict[Path, Path] = {}

        def _write_journals(
            entries_staged: list[tuple[str, Path, Path, str, str]],
            committed_map: Optional[dict[str, str]] = None,
        ) -> None:
            cmap = committed_map or {}
            by_dir: dict[Path, list[dict[str, str]]] = {}
            for _, orig_p, tmp_p, _, _ in entries_staged:
                parent_d = orig_p.parent.resolve()
                item_dict: dict[str, str] = {"orig": str(orig_p), "tmp": str(tmp_p)}
                if str(orig_p) in cmap:
                    item_dict["final"] = cmap[str(orig_p)]
                by_dir.setdefault(parent_d, []).append(item_dict)

            for parent_d, payload in by_dir.items():
                jpath = journal_paths.setdefault(parent_d, parent_d / journal_tag)
                tmp_j = jpath.with_suffix(".tmp")
                try:
                    with open(tmp_j, "w", encoding="utf-8") as jf:
                        json.dump(payload, jf, ensure_ascii=False)
                    os.replace(str(tmp_j), str(jpath))
                except OSError as exc:
                    logger.warn(f"写入崩溃恢复日志失败：{exc}")
                    try:
                        if tmp_j.exists():
                            tmp_j.unlink()
                    except OSError:
                        pass

        def _cleanup_journals() -> None:
            for jpath in journal_paths.values():
                try:
                    if jpath.exists():
                        jpath.unlink()
                except OSError:
                    pass

        rollback_failed = False

        def _rollback_all(
            committed_list: list[tuple[Path, Path]],
            remaining_staged: list[tuple[str, Path, Path, str, str]],
        ) -> None:
            nonlocal rollback_failed
            # 先把已落盘的文件暂移到临时名，再统一恢复原名（避免链式回滚冲突）
            rollback_temps: list[tuple[Path, Path]] = []
            for orig_p, final_p in reversed(committed_list):
                if final_p.exists():
                    rb_tmp = final_p.parent / f".__tmp_rb_{uuid.uuid4().hex}{orig_p.suffix}"
                    try:
                        os.rename(str(final_p), str(rb_tmp))
                        rollback_temps.append((rb_tmp, orig_p))
                    except Exception as rb_exc:
                        rollback_failed = True
                        reason = f"回滚暂存失败（文件当前位于 {final_p.name}）：{rb_exc}"
                        logger.error(reason, rb_exc)
                        failed.append((orig_p.name, reason))
            for _src_s, orig_p, tmp_p, _nn, _on in remaining_staged:
                if tmp_p.exists():
                    rollback_temps.append((tmp_p, orig_p))
            for tmp_p, orig_p in rollback_temps:
                try:
                    if tmp_p.exists():
                        if orig_p.exists():
                            rollback_failed = True
                            reason = f"回滚冲突：原文件名已被外部重建，临时文件保留在 {tmp_p.name}"
                            logger.error(reason)
                            failed.append((orig_p.name, reason))
                        else:
                            os.rename(str(tmp_p), str(orig_p))
                except Exception as rb_exc:
                    rollback_failed = True
                    reason = f"回滚恢复失败（临时文件残留 {tmp_p.name}）：{rb_exc}"
                    logger.error(reason, rb_exc)
                    failed.append((orig_p.name, reason))

        rollback_triggered = False

        for idx, (src_str, new_name) in enumerate(items, start=1):
            src_path = Path(src_str)
            orig_name = src_path.name or src_str

            if is_cancelled(cancel_event):
                cancelled = True
                rollback_triggered = True
                logger.warn(f"用户在阶段 1 取消了原地重命名，正在整体回滚已暂存的 {len(staged)} 个文件。")
                _rollback_all([], staged)
                staged.clear()
                break

            emit_progress(progress_cb, idx - 1, total, orig_name)

            if not src_path.exists() or not src_path.is_file():
                reason = "源文件不存在或已被移动（已整体回滚）"
                logger.warn(f"阶段 1 中止 {orig_name}：{reason}")
                failed.append((orig_name, reason))
                rollback_triggered = True
                _rollback_all([], staged)
                staged.clear()
                break

            if is_reserved_filename(new_name):
                reason = f"目标文件名「{new_name}」与 Windows 系统保留名冲突（已整体回滚）"
                logger.warn(f"阶段 1 中止 {orig_name}：{reason}")
                failed.append((orig_name, reason))
                rollback_triggered = True
                _rollback_all([], staged)
                staged.clear()
                break
            if has_illegal_chars_only(new_name):
                reason = f"目标文件名「{new_name}」包含非法字符或尾部点/空格（已整体回滚）"
                logger.warn(f"阶段 1 中止 {orig_name}：{reason}")
                failed.append((orig_name, reason))
                rollback_triggered = True
                _rollback_all([], staged)
                staged.clear()
                break

            if src_path.name == new_name:
                unchanged_items.append((src_str, str(src_path)))
                logger.info(f"文件名未变化，跳过：{orig_name}")
                continue

            parent_dir = src_path.parent
            tmp_path = parent_dir / f".__tmp_rename_{uuid.uuid4().hex}{src_path.suffix}"
            while tmp_path.exists():
                tmp_path = parent_dir / f".__tmp_rename_{uuid.uuid4().hex}{src_path.suffix}"

            try:
                os.rename(str(src_path), str(tmp_path))
                staged.append((src_str, src_path, tmp_path, new_name, orig_name))
                _write_journals(staged)
            except PermissionError as exc:
                reason = "文件正被其他程序占用或无写入权限（已整体回滚）"
                logger.error(f"{orig_name} -> {reason}", exc)
                failed.append((orig_name, reason))
                rollback_triggered = True
                _rollback_all([], staged)
                staged.clear()
                break
            except Exception as exc:
                reason = f"重命名失败（已整体回滚）：{exc}"
                logger.error(f"{orig_name} -> {reason}", exc)
                failed.append((orig_name, reason))
                rollback_triggered = True
                _rollback_all([], staged)
                staged.clear()
                break

        # 阶段 2：落盘为最终文件名；任意取消或异常均触发整体回滚，确保不残留临时文件
        committed: list[tuple[Path, Path]] = []
        committed_records: list[tuple[str, str, str, str, bool]] = []
        committed_map: dict[str, str] = {}

        if not cancelled and not rollback_triggered:
            for done_i, (src_str, src_path, tmp_path, new_name, orig_name) in enumerate(staged, start=1):
                if is_cancelled(cancel_event):
                    cancelled = True
                    rollback_triggered = True
                    logger.warn("用户在阶段 2 取消了原地重命名，正在整体回滚所有已修改文件。")
                    _rollback_all(committed, staged[done_i - 1 :])
                    break

                desired_path = src_path.parent / new_name
                try:
                    final_path, renamed_conflict = resolve_unique_path(desired_path, logger=logger)
                    os.rename(str(tmp_path), final_path)
                    committed.append((src_path, Path(final_path)))
                    committed_records.append((src_str, final_path, orig_name, new_name, renamed_conflict))
                    committed_map[str(src_path)] = final_path
                    _write_journals(staged, committed_map)
                except Exception as exc:
                    reason = f"重命名失败（已整体回滚）：{exc}"
                    logger.error(f"{orig_name} -> {reason}", exc)
                    failed.append((orig_name, reason))
                    rollback_triggered = True
                    _rollback_all(committed, staged[done_i - 1 :])
                    break

                emit_progress(progress_cb, min(total, done_i), total, orig_name)

        if not rollback_triggered and not cancelled:
            for src_s, final_s in unchanged_items:
                output_files.append(final_s)
                path_mapping[src_s] = final_s
                ok_count += 1
            undo_entries: list[dict[str, str]] = []
            for src_s, final_s, orig_n, new_n, renamed_c in committed_records:
                if renamed_c:
                    conflicts.append((new_n, Path(final_s).name))
                output_files.append(final_s)
                path_mapping[src_s] = final_s
                undo_entries.append({"old": src_s, "new": final_s})
                ok_count += 1
                logger.info(f"已原地改名：{orig_n} -> {Path(final_s).name}")

            if write_undo and undo_entries:
                undo_path = Path(resolved_out_dir) / f"rename_undo_{make_timestamp()}.json"
                undo_path_str, _ = resolve_unique_path(undo_path, logger=logger)
                try:
                    with open(undo_path_str, "w", encoding="utf-8") as uf:
                        json.dump(undo_entries, uf, ensure_ascii=False, indent=2)
                    undo_file = undo_path_str
                    logger.info(f"已生成原地改名撤销清单：{undo_path_str}")
                except OSError as exc:
                    reason = f"撤销清单写入失败（改名已完成，但无法一键撤销）：{exc}"
                    logger.error(reason, exc)
                    failed.append((Path(undo_path_str).name, reason))

        # 仅在回滚本身失败（存在残留临时文件）时保留恢复日志；正常完成或完整回滚均清理日志
        if not rollback_failed:
            _cleanup_journals()

    cancel_note = "原地改名已整体回滚" if in_place else "已完成结果已保留"
    log_file = logger.finish(ok_count, failed, cancelled=cancelled, cancel_note=cancel_note)
    return make_result(
        ok=ok_count,
        failed=failed,
        out_dir=resolved_out_dir,
        output_files=output_files,
        conflicts=conflicts,
        path_mapping=path_mapping,
        undo_file=undo_file,
        cancelled=cancelled,
        log_file=log_file,
    )


def recover_crashed_renames(directory: str | os.PathLike[str]) -> dict[str, Any]:
    """扫描目录中因异常崩溃残留的 .__rename_journal_*.json，幂等地将阶段 1/2 残留文件整体恢复为原名。"""
    target_dir = Path(directory).expanduser().resolve()
    restored = 0
    failed: list[tuple[str, str]] = []
    if not target_dir.exists() or not target_dir.is_dir():
        return make_result(0, failed, str(target_dir))

    # 清理原子写日志中途崩溃可能残留的孤儿 .tmp 文件
    for orphan_tmp in target_dir.glob(".__rename_journal_*.tmp"):
        try:
            orphan_tmp.unlink()
        except OSError:
            pass

    journals = sorted(target_dir.glob(".__rename_journal_*.json"))
    for jpath in journals:
        try:
            items = json.loads(jpath.read_text(encoding="utf-8"))
        except Exception as exc:
            failed.append((jpath.name, f"读取恢复日志失败：{exc}"))
            continue
        all_clean = True
        pending_restore: list[tuple[Path, Path]] = []
        if isinstance(items, list):
            # 第一步：把阶段 2 已落盘的 final 文件逐个移至临时名，并每步立即原子回写日志
            for entry in items:
                if not isinstance(entry, dict):
                    continue
                orig_p = Path(str(entry.get("orig", "")))
                tmp_p = Path(str(entry.get("tmp", "")))
                final_raw = entry.get("final")
                if final_raw:
                    final_p = Path(str(final_raw))
                    if final_p.exists():
                        rb_tmp = final_p.parent / f".__tmp_rec_{uuid.uuid4().hex}{orig_p.suffix}"
                        try:
                            os.rename(str(final_p), str(rb_tmp))
                            entry["tmp"] = str(rb_tmp)
                            entry.pop("final", None)
                            tmp_j = jpath.with_suffix(".tmp")
                            try:
                                with open(tmp_j, "w", encoding="utf-8") as jf:
                                    json.dump(items, jf, ensure_ascii=False)
                                os.replace(str(tmp_j), str(jpath))
                            except OSError:
                                pass
                            pending_restore.append((rb_tmp, orig_p))
                        except Exception as exc:
                            all_clean = False
                            failed.append((final_p.name, f"阶段 2 暂存恢复失败：{exc}"))
                        continue
                if tmp_p.exists():
                    pending_restore.append((tmp_p, orig_p))

            # 第二步：统一将临时文件恢复为原文件名
            for cur_tmp, orig_p in pending_restore:
                if not cur_tmp.exists():
                    continue
                if orig_p.exists():
                    all_clean = False
                    failed.append((cur_tmp.name, f"目标原名已存在，无法自动恢复：{orig_p.name}"))
                else:
                    try:
                        os.rename(str(cur_tmp), str(orig_p))
                        restored += 1
                    except Exception as exc:
                        all_clean = False
                        failed.append((cur_tmp.name, f"恢复原名失败：{exc}"))
        if all_clean:
            try:
                jpath.unlink()
            except OSError:
                pass
    return make_result(restored, failed, str(target_dir))


_USED_UNDO_MANIFEST_RE = re.compile(r"\.used(_\d+)?\.json$", re.IGNORECASE)


def undo_rename(
    undo_json_path: str | os.PathLike[str],
    progress_cb: ProgressCallback = None,
    cancel_event: Any = None,
) -> dict[str, Any]:
    """根据 rename_undo_*.json 一次性撤销清单，将原地改名后的文件批量恢复为原文件名。"""
    manifest_path = Path(undo_json_path).expanduser().resolve()
    out_dir = str(manifest_path.parent)
    logger = TaskLogger(out_dir, "撤销原地重命名")
    logger.info(f"撤销清单：{manifest_path}")

    failed: list[tuple[str, str]] = []
    if not manifest_path.exists() or not manifest_path.is_file():
        failed.append((manifest_path.name, "撤销清单文件不存在"))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, out_dir, log_file=log_file)

    if _USED_UNDO_MANIFEST_RE.search(manifest_path.name):
        failed.append((manifest_path.name, "该撤销清单已使用过并失效，请勿重复使用旧清单"))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, out_dir, log_file=log_file)

    try:
        entries = json.loads(manifest_path.read_text(encoding="utf-8"))
        if isinstance(entries, dict) and entries.get("used"):
            failed.append((manifest_path.name, "该撤销清单已使用过并失效，请勿重复使用旧清单"))
            log_file = logger.finish(0, failed)
            return make_result(0, failed, out_dir, log_file=log_file)
        if not isinstance(entries, list) or not entries:
            raise ValueError("撤销清单内容为空或格式不正确")
    except Exception as exc:
        failed.append((manifest_path.name, f"读取撤销清单失败：{exc}"))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, out_dir, log_file=log_file)

    reverse_plan: list[tuple[str, str]] = []
    for item in entries:
        if not isinstance(item, dict) or "old" not in item or "new" not in item:
            failed.append((manifest_path.name, "撤销清单条目缺少 old / new 字段"))
            log_file = logger.finish(0, failed)
            return make_result(0, failed, out_dir, log_file=log_file)
        old_p = Path(str(item["old"]))
        new_p = Path(str(item["new"]))
        reverse_plan.append((str(new_p), old_p.name))

    conflicts = find_rename_conflicts(reverse_plan, in_place=True)
    if conflicts:
        for idx, reason in conflicts.items():
            failed.append((Path(reverse_plan[idx][0]).name, f"无法安全撤销：{reason}"))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, out_dir, log_file=log_file)

    res = apply_rename(
        reverse_plan,
        out_dir=out_dir,
        in_place=True,
        progress_cb=progress_cb,
        cancel_event=cancel_event,
        write_undo=False,
    )
    # 撤销全部成功后先将清单改名为 .used.json 标记失效，防止日后误用旧清单覆盖新改名
    if int(res.get("ok", 0)) > 0 and not res.get("failed") and not res.get("cancelled"):
        used_path = manifest_path.with_name(manifest_path.stem + ".used.json")
        used_path_str, _ = resolve_unique_path(used_path, logger=logger)
        try:
            os.rename(str(manifest_path), used_path_str)
            logger.info(f"撤销清单已标记为已使用：{Path(used_path_str).name}")
        except OSError as exc:
            # 改名失败时兜底原地原子覆写 {"used": true} 锁定清单，防止重复使用
            locked_in_content = False
            tmp_lock = manifest_path.with_suffix(".lock.tmp")
            try:
                tmp_lock.write_text(json.dumps({"used": True}, ensure_ascii=False), encoding="utf-8")
                os.replace(str(tmp_lock), str(manifest_path))
                locked_in_content = True
                logger.info(f"撤销清单改名失败，已通过内容标记失效：{manifest_path.name}")
            except OSError:
                try:
                    if tmp_lock.exists():
                        tmp_lock.unlink()
                except OSError:
                    pass
            if not locked_in_content:
                reason = f"撤销已完成，但标记撤销清单失效失败（请勿再次使用 {manifest_path.name}）：{exc}"
                logger.error(reason, exc)
                res["failed"].append((manifest_path.name, reason))

    logger.info(f"撤销完成：恢复 {res.get('ok', 0)} 个文件，失败 {len(res.get('failed', []))} 个。")
    logger.finish(
        int(res.get("ok", 0)),
        list(res.get("failed", [])),
        cancelled=bool(res.get("cancelled")),
        cancel_note="撤销已整体回滚",
    )
    return res


def _has_transparency(img: Image.Image) -> bool:
    if img.mode in ("RGBA", "LA", "PA"):
        alpha = img.getchannel("A")
        min_a, _ = alpha.getextrema()
        return min_a < 255
    if img.mode == "P" and "transparency" in img.info:
        return True
    return False


def _convert_to_rgb_for_jpeg(img: Image.Image) -> Image.Image:
    """将含透明通道或调色板的图片安全转换为 RGB（白底合成）。"""
    if img.mode == "RGB":
        return img
    if img.mode in ("RGBA", "LA", "PA") or (img.mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.getchannel("A"))
        return bg
    return img.convert("RGB")


def _parse_resize_rule(rule: Any, keep_png_alpha_default: bool) -> tuple[str, Optional[int], bool]:
    """解析图片尺寸规则，返回 (mode, limit_px, keep_png_alpha)。"""
    if rule is None:
        return "compress_only", None, keep_png_alpha_default
    if isinstance(rule, str):
        mode = rule.strip().lower()
        if mode != "compress_only":
            raise ValueError(f"无效的尺寸规则「{rule}」：缩放模式必须传入包含像素上限的字典参数。")
        return mode, None, keep_png_alpha_default
    if isinstance(rule, dict):
        size_val = rule.get("size", rule.get("max_size", rule.get("width")))
        if "mode" not in rule or rule.get("mode") is None or str(rule.get("mode")).strip() == "":
            if size_val is not None:
                raise ValueError("已指定像素尺寸，请同时明确 mode（max_edge 或 max_width）。")
            mode = "compress_only"
        else:
            mode = str(rule.get("mode")).strip().lower()
        limit_px: Optional[int] = None
        if mode in ("max_edge", "max_width"):
            if isinstance(size_val, bool):
                raise ValueError("像素上限必须是正整数（例如 1600）。")
            try:
                limit_px = int(size_val)
            except (TypeError, ValueError) as exc:
                raise ValueError("像素上限必须是正整数（例如 1600）。") from exc
            if limit_px < 1 or limit_px > MAX_IMAGE_EDGE:
                raise ValueError(f"像素上限必须在 1 至 {MAX_IMAGE_EDGE} 之间。")
        elif mode != "compress_only":
            raise ValueError(f"不支持的尺寸规则：{mode}")
        keep_png = bool(rule.get("keep_png_alpha", keep_png_alpha_default))
        return mode, limit_px, keep_png
    raise ValueError("无效的尺寸规则参数。")


def inspect_image_limits(src: str | os.PathLike[str]) -> Optional[str]:
    """轻量预检单张图片是否超过体积/单边/总像素上限（仅读文件头，不解码像素）。超限时返回中文原因，否则返回 None。"""
    p = Path(src)
    try:
        sz = p.stat().st_size
    except OSError:
        return "无法读取文件大小"
    if sz > MAX_IMAGE_FILE_BYTES:
        return f"体积超限（{format_bytes(sz)} > {MAX_IMAGE_FILE_BYTES // (1024 * 1024)} MB）"
    try:
        with Image.open(p) as raw_img:
            w, h = raw_img.size
        if max(w, h) > MAX_IMAGE_EDGE:
            return f"单边超限（{w}×{h} > {MAX_IMAGE_EDGE} px）"
        if w * h > MAX_IMAGE_PIXELS:
            return f"总像素超限（{w}×{h}）"
    except Image.DecompressionBombError:
        return "像素总数过大（疑似解压炸弹）"
    except Exception:
        return "图片文件损坏或无法识别"
    return None


def resize_images(
    src_list: Iterable[str | os.PathLike[str]],
    rule: Any,
    quality: int,
    out_dir: Optional[str | os.PathLike[str]],
    progress_cb: ProgressCallback = None,
    *,
    keep_png_alpha: bool = True,
    cancel_event: Any = None,
) -> dict[str, Any]:
    """F-06：图片批量压缩与改尺寸，自动校正 EXIF 方向，统计压缩前后总字节数。

    参数签名严格兼容需求文档第 6 节：
    resize_images(src_list, rule, quality, out_dir, progress_cb) -> dict
    """
    src_paths = [Path(p) for p in src_list]
    fallback = src_paths[0] if src_paths else None
    resolved_out_dir = ensure_output_dir(out_dir, fallback_source=fallback)
    logger = TaskLogger(resolved_out_dir, "图片批量压缩改尺寸")

    failed: list[tuple[str, str]] = []
    output_files: list[str] = []

    if not src_paths:
        failed.append(("任务参数", "请至少选择 1 张图片"))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, orig_bytes=0, new_bytes=0, log_file=log_file)

    if len(src_paths) > MAX_BATCH_IMAGES:
        failed.append(("任务参数", f"单次最多处理 {MAX_BATCH_IMAGES} 张图片，请分批处理"))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, orig_bytes=0, new_bytes=0, log_file=log_file)

    try:
        mode, limit_px, keep_png = _parse_resize_rule(rule, keep_png_alpha)
        jpg_quality = int(quality)
        if not (1 <= jpg_quality <= 95):
            raise ValueError("JPG 质量需在 1 至 95 之间（推荐 60 至 95）。")
    except ValueError as exc:
        failed.append(("任务参数", str(exc)))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, orig_bytes=0, new_bytes=0, log_file=log_file)

    logger.info(
        f"待处理图片数：{len(src_paths)} | 规则：{mode} | 像素上限：{limit_px or '不限制'} "
        f"| JPG 质量：{jpg_quality} | 保留透明 PNG：{keep_png}"
    )

    total = len(src_paths)
    ok_count = 0
    orig_bytes = 0
    new_bytes = 0
    increased_count = 0
    increased_bytes = 0
    cancelled = False

    for idx, src_path in enumerate(src_paths, start=1):
        fname = src_path.name or str(src_path)
        if is_cancelled(cancel_event):
            cancelled = True
            logger.warn(f"用户取消了图片压缩任务，已完成 {ok_count}/{total} 张。")
            break

        emit_progress(progress_cb, idx - 1, total, fname)

        if not src_path.exists() or not src_path.is_file():
            reason = "图片不存在或已被移动"
            logger.warn(f"跳过 {fname}：{reason}")
            failed.append((fname, reason))
            emit_progress(progress_cb, idx, total, fname)
            continue

        ext = src_path.suffix.lower()
        if ext not in SUPPORTED_IMAGE_EXTS:
            reason = f"不支持的图片格式（{ext or '无扩展名'}），仅支持 JPG/PNG/BMP/WebP"
            logger.warn(f"跳过 {fname}：{reason}")
            failed.append((fname, reason))
            emit_progress(progress_cb, idx, total, fname)
            continue

        try:
            src_size = src_path.stat().st_size
            if src_size > MAX_IMAGE_FILE_BYTES:
                reason = f"图片体积过大（超过 {MAX_IMAGE_FILE_BYTES // (1024 * 1024)} MB 上限），已跳过"
                logger.warn(f"跳过 {fname}：{reason}")
                failed.append((fname, reason))
                emit_progress(progress_cb, idx, total, fname)
                continue

            with Image.open(src_path) as raw_img:
                raw_w, raw_h = raw_img.size
                if max(raw_w, raw_h) > MAX_IMAGE_EDGE or raw_w * raw_h > MAX_IMAGE_PIXELS:
                    reason = f"图片尺寸过大（单边上限 {MAX_IMAGE_EDGE} px 或总像素超限），已跳过"
                    logger.warn(f"跳过 {fname}：{reason}")
                    failed.append((fname, reason))
                    emit_progress(progress_cb, idx, total, fname)
                    continue
                # 强制解码以捕获截断或损坏图片
                raw_img.load()
                img = ImageOps.exif_transpose(raw_img)

                w, h = img.size
                new_size: Optional[tuple[int, int]] = None
                if mode == "max_edge" and limit_px is not None:
                    longest = max(w, h)
                    if longest > limit_px:
                        scale = limit_px / float(longest)
                        new_size = (max(1, round(w * scale)), max(1, round(h * scale)))
                elif mode == "max_width" and limit_px is not None:
                    if w > limit_px:
                        scale = limit_px / float(w)
                        new_size = (limit_px, max(1, round(h * scale)))

                if new_size is not None and new_size != (w, h):
                    img = img.resize(new_size, Image.Resampling.LANCZOS)

                save_as_png = (ext == ".png") and keep_png and _has_transparency(img)
                out_ext = ".png" if save_as_png else ".jpg"
                desired_path = Path(resolved_out_dir) / f"{src_path.stem}{out_ext}"
                target_path, _ = resolve_unique_path(desired_path, logger=logger)

                if save_as_png:
                    img.save(target_path, format="PNG", optimize=True)
                else:
                    rgb_img = _convert_to_rgb_for_jpeg(img)
                    rgb_img.save(target_path, format="JPEG", quality=jpg_quality, optimize=True)

            dst_size = Path(target_path).stat().st_size
            orig_bytes += src_size
            new_bytes += dst_size
            if dst_size > src_size:
                increased_count += 1
                increased_bytes += dst_size - src_size
            ok_count += 1
            output_files.append(target_path)
            logger.info(
                f"已处理 {fname} -> {Path(target_path).name} "
                f"({format_bytes(src_size)} -> {format_bytes(dst_size)})"
            )
        except Image.DecompressionBombError as exc:
            reason = "图片像素总数过大（疑似解压炸弹或超大图），已跳过"
            logger.error(f"跳过 {fname}：{reason}", exc)
            failed.append((fname, reason))
        except Exception as exc:
            reason = "图片已损坏或无法读取，已跳过"
            logger.error(f"跳过 {fname}：{reason}", exc)
            failed.append((fname, reason))

        emit_progress(progress_cb, idx, total, fname)

    if ok_count > 0:
        summary_msg = f"图片处理汇总：原总大小 {format_bytes(orig_bytes)} -> 新总大小 {format_bytes(new_bytes)}"
        if increased_count > 0:
            summary_msg += f"（其中 {increased_count} 张体积增大，合计 +{format_bytes(increased_bytes)}）"
        logger.info(summary_msg)

    log_file = logger.finish(ok_count, failed, cancelled=cancelled)
    return make_result(
        ok=ok_count,
        failed=failed,
        out_dir=resolved_out_dir,
        orig_bytes=orig_bytes,
        new_bytes=new_bytes,
        increased_count=increased_count,
        increased_bytes=increased_bytes,
        output_files=output_files,
        cancelled=cancelled,
        log_file=log_file,
    )
