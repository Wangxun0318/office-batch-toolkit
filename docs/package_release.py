"""打包后校验脚本：检查 EXE 体积、生成 SHA-256，并将 EXE 与 PDF 使用说明打成发布压缩包。"""

from __future__ import annotations

import hashlib
import sys
import zipfile
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
DIST_DIR = ROOT_DIR / "dist"
EXE_NAME = "OfficeBatchToolkit.exe"
ZIP_NAME = "OfficeBatchToolkit.zip"
PDF_NAME = "办公批量小工具箱_使用说明.pdf"
MAX_EXE_MB = 60.0


def _safe_print(text: str, stream: object = None) -> None:
    target = stream if stream is not None else sys.stdout
    try:
        print(text, file=target)  # type: ignore[arg-type]
    except UnicodeEncodeError:
        enc = getattr(target, "encoding", None) or "ascii"
        safe = text.encode(enc, errors="replace").decode(enc, errors="replace")
        print(safe, file=target)  # type: ignore[arg-type]


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def package_release(dist_dir: Path | None = None, pdf_path: Path | None = None) -> Path:
    dist = dist_dir or DIST_DIR
    exe_path = dist / EXE_NAME
    if not exe_path.is_file():
        raise FileNotFoundError(f"未找到打包产物：{exe_path}")

    exe_mb = exe_path.stat().st_size / (1024 * 1024)
    if exe_mb > MAX_EXE_MB:
        raise RuntimeError(f"{EXE_NAME} 体积 ({exe_mb:.2f} MB) 超过 {MAX_EXE_MB:.0f} MB 上限。")

    manual_pdf = pdf_path or (ROOT_DIR / "docs" / PDF_NAME)
    if not manual_pdf.is_file():
        # 若 PDF 尚未生成，自动调用生成脚本补齐
        if str(ROOT_DIR) not in sys.path:
            sys.path.insert(0, str(ROOT_DIR))
        from docs.generate_manual_pdf import build_manual_pdf

        manual_pdf = build_manual_pdf(manual_pdf)

    exe_sha = _sha256_file(exe_path)
    (dist / f"{EXE_NAME}.sha256").write_text(f"{exe_sha}  {EXE_NAME}", encoding="ascii")

    zip_path = dist / ZIP_NAME
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        zf.write(exe_path, arcname=EXE_NAME)
        zf.write(manual_pdf, arcname=PDF_NAME)

    zip_mb = zip_path.stat().st_size / (1024 * 1024)
    zip_sha = _sha256_file(zip_path)
    (dist / f"{ZIP_NAME}.sha256").write_text(f"{zip_sha}  {ZIP_NAME}", encoding="ascii")

    _safe_print(f"[INFO] EXE: {exe_path} ({exe_mb:.2f} MB) | SHA256: {exe_sha}")
    _safe_print(f"[INFO] PDF: {manual_pdf} ({manual_pdf.stat().st_size / 1024.0:.1f} KB)")
    _safe_print(f"[INFO] ZIP: {zip_path} ({zip_mb:.2f} MB) | SHA256: {zip_sha}")
    return zip_path


if __name__ == "__main__":
    try:
        package_release()
    except Exception as exc:
        _safe_print(f"[ERROR] {exc}", stream=sys.stderr)
        sys.exit(1)
