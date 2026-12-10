"""从 office_batch_toolkit.__version__ 生成 PyInstaller Windows 版本资源文件。"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from office_batch_toolkit import __app_name__, __version__


def _parse_version_tuple(ver: str) -> tuple[int, int, int, int]:
    parts = [int(p) for p in ver.strip().split(".") if p.isdigit()]
    while len(parts) < 4:
        parts.append(0)
    return (parts[0], parts[1], parts[2], parts[3])


def generate_version_info(out_path: Path | None = None) -> Path:
    target = out_path or (ROOT_DIR / "build" / "version_info.txt")
    target.parent.mkdir(parents=True, exist_ok=True)
    v_tuple = _parse_version_tuple(__version__)
    v_str = ".".join(str(x) for x in v_tuple)

    content = f"""VSVersionInfo(
  ffi=FixedFileInfo(
    filevers={v_tuple},
    prodvers={v_tuple},
    mask=0x3f,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0, 0)
  ),
  kids=[
    StringFileInfo(
      [
        StringTable(
          '080404B0',
          [
            StringStruct('CompanyName', 'office-batch-toolkit'),
            StringStruct('FileDescription', '{__app_name__}（离线单文件版）'),
            StringStruct('FileVersion', '{v_str}'),
            StringStruct('InternalName', 'OfficeBatchToolkit'),
            StringStruct('LegalCopyright', 'MIT License'),
            StringStruct('OriginalFilename', 'OfficeBatchToolkit.exe'),
            StringStruct('ProductName', '{__app_name__}'),
            StringStruct('ProductVersion', '{__version__}')
          ]
        )
      ]
    ),
    VarFileInfo([VarStruct('Translation', [2052, 1200])])
  ]
)
"""
    target.write_text(content, encoding="utf-8")
    return target


if __name__ == "__main__":
    p = generate_version_info()
    print(f"[INFO] Generated version info: {p} (v{__version__})")
