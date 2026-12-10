"""模块 B：PDF 合并 (F-03) 与 PDF 拆分 (F-04)。"""

from __future__ import annotations

import os
import re
from pathlib import Path
from typing import Any, Iterable, Optional

from pypdf import PdfReader, PdfWriter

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

ENCRYPTED_OR_BROKEN_MSG = "文件已加密/损坏，无法处理"


def _ensure_pdf_readable(reader: PdfReader) -> bool:
    """检查 PDF 是否可读；若仅设了权限密码（空打开密码），尝试用空密码解锁。"""
    if not reader.is_encrypted:
        return True
    try:
        return bool(reader.decrypt(""))
    except Exception:
        return False


def inspect_pdf(src: str | os.PathLike[str]) -> tuple[Optional[int], Optional[str]]:
    """检查单个 PDF 的页数；若加密或损坏则返回 (None, 中文原因)。"""
    p = Path(src)
    if not p.exists() or not p.is_file():
        return None, "文件不存在或已被移动"
    if p.suffix.lower() != ".pdf":
        return None, "不是 PDF 文件"
    try:
        if p.stat().st_size == 0:
            return None, "空文件"
    except OSError:
        return None, "无法读取文件"
    try:
        with open(p, "rb") as f:
            reader = PdfReader(f)
            if not _ensure_pdf_readable(reader):
                return None, ENCRYPTED_OR_BROKEN_MSG
            page_count = len(reader.pages)
            return page_count, None
    except Exception:
        return None, ENCRYPTED_OR_BROKEN_MSG


def _copy_safe_metadata(reader: PdfReader, writer: PdfWriter) -> None:
    """将源 PDF 的标准文本元数据安全复制到目标 PdfWriter。"""
    try:
        meta = reader.metadata
        if not meta:
            return
        clean: dict[str, str] = {}
        for k, v in meta.items():
            if isinstance(k, str) and k.startswith("/") and isinstance(v, str):
                clean[k] = v
        if clean:
            writer.add_metadata(clean)
    except Exception:
        pass


def parse_page_ranges(spec: str, total_pages: int) -> list[tuple[int, int]]:
    """解析类似 '1-3,5,8-10' 的页码范围，返回 1-based (start, end) 列表。"""
    if not spec or not str(spec).strip():
        raise ValueError("请输入页码范围，例如：1-3,5,8-10")

    normalized = (
        str(spec)
        .replace("，", ",")
        .replace("；", ",")
        .replace(";", ",")
        .replace("－", "-")
        .replace("—", "-")
        .replace("–", "-")
        .replace("~", "-")
        .replace("～", "-")
    )

    tokens = [t.strip() for t in normalized.split(",") if t.strip()]
    if not tokens:
        raise ValueError("请输入有效的页码范围，例如：1-3,5,8-10")

    segments: list[tuple[int, int]] = []
    seen_pages: set[int] = set()
    for token in tokens:
        if "-" in token:
            m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", token)
            if not m:
                raise ValueError(f"页码范围格式有误：「{token}」，请使用如 1-3,5,8-10 的格式")
            start, end = int(m.group(1)), int(m.group(2))
            if start > end:
                raise ValueError(f"页码区间起始页大于结束页：「{token}」")
        else:
            if not token.isdigit():
                raise ValueError(f"页码格式有误：「{token}」，请填写正整数或范围（如 1-3,5）")
            start = end = int(token)

        if start < 1 or end > total_pages:
            raise ValueError(
                f"页码「{token}」超出总页数范围，当前 PDF 共 {total_pages} 页，请填写 1 至 {total_pages} 之间的页码"
            )
        for p in range(start, end + 1):
            if p in seen_pages:
                raise ValueError(f"页码范围存在重叠（第 {p} 页重复出现），请调整后重试：「{spec}」")
            seen_pages.add(p)
        segments.append((start, end))

    return segments


def merge_pdfs(
    src_list: Iterable[str | os.PathLike[str]],
    out_dir: Optional[str | os.PathLike[str]],
    progress_cb: ProgressCallback = None,
    *,
    cancel_event: Any = None,
) -> dict[str, Any]:
    """F-03：按列表顺序合并多个 PDF。

    参数签名严格兼容需求文档第 6 节：
    merge_pdfs(src_list, out_dir, progress_cb) -> dict
    """
    src_paths = [Path(p) for p in src_list]
    fallback = src_paths[0] if src_paths else None
    resolved_out_dir = ensure_output_dir(out_dir, fallback_source=fallback)
    logger = TaskLogger(resolved_out_dir, "PDF 合并")
    logger.info(f"待合并 PDF 数量：{len(src_paths)}")

    failed: list[tuple[str, str]] = []
    if len(src_paths) < 2:
        reason = "PDF 合并至少需要选择 2 个 PDF 文件"
        failed.append(("任务参数", reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, total_pages=0, log_file=log_file)

    writer = PdfWriter()
    total = len(src_paths)
    ok_count = 0
    total_pages = 0
    cancelled = False

    for idx, src_path in enumerate(src_paths, start=1):
        fname = src_path.name or str(src_path)
        if is_cancelled(cancel_event):
            cancelled = True
            logger.warn(f"用户取消了 PDF 合并任务，已处理 {ok_count}/{total} 个文件。")
            break

        emit_progress(progress_cb, idx - 1, total, fname)

        if not src_path.exists() or not src_path.is_file():
            reason = "文件不存在或已被移动"
            logger.warn(f"跳过 {fname}：{reason}")
            failed.append((fname, reason))
            emit_progress(progress_cb, idx, total, fname)
            continue

        if src_path.suffix.lower() != ".pdf":
            reason = f"不支持的文件格式（{src_path.suffix or '无扩展名'}），仅支持 .pdf"
            logger.warn(f"跳过 {fname}：{reason}")
            failed.append((fname, reason))
            emit_progress(progress_cb, idx, total, fname)
            continue

        try:
            if src_path.stat().st_size == 0:
                logger.warn(f"跳过空文件：{fname}")
                failed.append((fname, "空文件"))
                emit_progress(progress_cb, idx, total, fname)
                continue
        except OSError:
            pass

        try:
            reader = PdfReader(str(src_path))
            if not _ensure_pdf_readable(reader):
                logger.warn(f"跳过加密 PDF：{fname}")
                failed.append((fname, ENCRYPTED_OR_BROKEN_MSG))
                emit_progress(progress_cb, idx, total, fname)
                continue

            pages = list(reader.pages)
            if not pages:
                logger.warn(f"跳过空 PDF：{fname}")
                failed.append((fname, "PDF 文件不包含任何页面"))
                emit_progress(progress_cb, idx, total, fname)
                continue

            page_offset = total_pages
            aborted_mid_file = False
            for page in pages:
                if is_cancelled(cancel_event):
                    cancelled = True
                    aborted_mid_file = True
                    logger.warn(f"用户在合入 {fname} 时取消了 PDF 合并任务。")
                    break
                writer.add_page(page)
            if aborted_mid_file:
                break

            if ok_count == 0:
                _copy_safe_metadata(reader, writer)
            try:
                writer.add_outline_item(src_path.stem or fname, page_offset)
            except Exception:
                pass

            ok_count += 1
            total_pages += len(pages)
            logger.info(f"已合入 {fname}：{len(pages)} 页")
        except Exception as exc:
            logger.error(f"跳过损坏或不可读 PDF：{fname}", exc)
            failed.append((fname, ENCRYPTED_OR_BROKEN_MSG))

        emit_progress(progress_cb, idx, total, fname)

    if cancelled or ok_count == 0:
        writer.close()
        log_file = logger.finish(0, failed, cancelled=cancelled, cancel_note="未生成残缺合并文件")
        return make_result(0, failed, resolved_out_dir, total_pages=0, cancelled=cancelled, log_file=log_file)

    desired_name = f"合并_{make_timestamp()}.pdf"
    target_path, _ = resolve_unique_path(Path(resolved_out_dir) / desired_name, logger=logger)

    try:
        with open(target_path, "wb") as f:
            writer.write(f)
        logger.info(f"PDF 合并完成：{target_path} | 成功文件数：{ok_count} | 总页数：{total_pages}")
    except Exception as exc:
        reason = f"保存合并后的 PDF 失败：{exc}"
        logger.error(reason, exc)
        failed.append((Path(target_path).name, reason))
        log_file = logger.finish(0, failed, cancelled=cancelled)
        return make_result(0, failed, resolved_out_dir, total_pages=0, cancelled=cancelled, log_file=log_file)
    finally:
        writer.close()

    log_file = logger.finish(ok_count, failed, cancelled=cancelled)
    return make_result(
        ok=ok_count,
        failed=failed,
        out_dir=resolved_out_dir,
        output_file=target_path,
        total_pages=total_pages,
        cancelled=cancelled,
        log_file=log_file,
    )


def split_pdf(
    src: str | os.PathLike[str],
    mode: str,
    spec: Any,
    out_dir: Optional[str | os.PathLike[str]],
    progress_cb: ProgressCallback = None,
    *,
    cancel_event: Any = None,
) -> dict[str, Any]:
    """F-04：PDF 拆分，支持 mode='range'（如 '1-3,5,8-10'）和 mode='every_n'（如 2）。

    参数签名严格兼容需求文档第 6 节：
    split_pdf(src, mode, spec, out_dir, progress_cb) -> dict
    """
    src_path = Path(src)
    fname = src_path.name or str(src)
    resolved_out_dir = ensure_output_dir(out_dir, fallback_source=src_path)
    logger = TaskLogger(resolved_out_dir, "PDF 拆分")
    logger.info(f"源文件：{src_path} | 模式：{mode} | 参数：{spec}")

    failed: list[tuple[str, str]] = []
    output_files: list[str] = []

    if not src_path.exists() or not src_path.is_file():
        reason = "源文件不存在或已被移动"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, total_pages=0, log_file=log_file)

    if src_path.suffix.lower() != ".pdf":
        reason = f"不支持的文件格式（{src_path.suffix or '无扩展名'}），仅支持 .pdf"
        failed.append((fname, reason))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, total_pages=0, log_file=log_file)

    try:
        if src_path.stat().st_size == 0:
            failed.append((fname, "空文件"))
            log_file = logger.finish(0, failed)
            return make_result(0, failed, resolved_out_dir, total_pages=0, log_file=log_file)
    except OSError:
        pass

    src_f = None
    try:
        src_f = open(src_path, "rb")
        reader = PdfReader(src_f)
        if not _ensure_pdf_readable(reader):
            src_f.close()
            failed.append((fname, ENCRYPTED_OR_BROKEN_MSG))
            log_file = logger.finish(0, failed)
            return make_result(0, failed, resolved_out_dir, total_pages=0, log_file=log_file)
        total_pages = len(reader.pages)
    except Exception as exc:
        if src_f is not None:
            src_f.close()
        logger.error(f"读取 PDF 失败：{fname}", exc)
        failed.append((fname, ENCRYPTED_OR_BROKEN_MSG))
        log_file = logger.finish(0, failed)
        return make_result(0, failed, resolved_out_dir, total_pages=0, log_file=log_file)

    try:
        if total_pages == 0:
            failed.append((fname, "PDF 不包含任何页面，无法拆分"))
            log_file = logger.finish(0, failed)
            return make_result(0, failed, resolved_out_dir, total_pages=0, log_file=log_file)

        # 先校验拆分参数，不合法时直接拦截不生成任何文件
        segments: list[tuple[int, int]] = []
        mode_norm = str(mode or "").strip().lower()
        try:
            if mode_norm == "range":
                segments = parse_page_ranges(str(spec), total_pages)
            elif mode_norm == "every_n":
                try:
                    step = int(str(spec).strip())
                except (TypeError, ValueError) as exc:
                    raise ValueError("每份页数必须是正整数（例如 2）。") from exc
                if step < 1:
                    raise ValueError("每份页数必须大于等于 1。")
                for start in range(1, total_pages + 1, step):
                    end = min(start + step - 1, total_pages)
                    segments.append((start, end))
            else:
                raise ValueError(f"不支持的拆分模式：{mode}（仅支持 range 或 every_n）")
        except ValueError as exc:
            reason = str(exc)
            logger.warn(f"参数校验未通过：{reason}")
            failed.append((fname, reason))
            log_file = logger.finish(0, failed)
            return make_result(0, failed, resolved_out_dir, total_pages=total_pages, log_file=log_file)

        base_stem = sanitize_filename_part(src_path.stem, empty_fallback="pdf")
        total_segs = len(segments)
        ok_count = 0
        cancelled = False

        logger.info(f"源文件共 {total_pages} 页，按规则拆分为 {total_segs} 个文件。")

        for idx, (start, end) in enumerate(segments, start=1):
            if is_cancelled(cancel_event):
                cancelled = True
                logger.warn(f"用户取消了 PDF 拆分任务，已完成 {ok_count}/{total_segs} 份。")
                break

            desired_name = f"{base_stem}_p{start}-{end}.pdf"
            target_path, _ = resolve_unique_path(Path(resolved_out_dir) / desired_name, logger=logger)
            out_name = Path(target_path).name

            emit_progress(progress_cb, idx - 1, total_segs, out_name)

            writer = PdfWriter()
            try:
                for page_num in range(start, end + 1):
                    writer.add_page(reader.pages[page_num - 1])
                _copy_safe_metadata(reader, writer)
                with open(target_path, "wb") as f:
                    writer.write(f)
                ok_count += 1
                output_files.append(target_path)
                logger.info(f"已生成：{out_name}（第 {start}-{end} 页，共 {end - start + 1} 页）")
            except Exception as exc:
                reason = f"写入第 {start}-{end} 页失败：{exc}"
                logger.error(f"{out_name} -> {reason}", exc)
                failed.append((out_name, reason))
            finally:
                writer.close()

            emit_progress(progress_cb, idx, total_segs, out_name)
    finally:
        src_f.close()

    log_file = logger.finish(ok_count, failed, cancelled=cancelled)
    return make_result(
        ok=ok_count,
        failed=failed,
        out_dir=resolved_out_dir,
        output_files=output_files,
        total_pages=total_pages,
        cancelled=cancelled,
        log_file=log_file,
    )
