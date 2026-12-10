"""生成《办公批量小工具箱_使用说明.pdf》（纯 Pillow 实现，无额外依赖）。"""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Sequence

from PIL import Image, ImageDraw, ImageFont

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from office_batch_toolkit import __app_name__, __version__

# A4 @ 150 DPI: 1240 x 1754 px（兼顾清晰打印与小体积）
PAGE_W = 1240
PAGE_H = 1754
MARGIN_X = 82
CONTENT_W = PAGE_W - MARGIN_X * 2

# 主题色（与 Tkinter 界面保持一致）
TEAL = (15, 118, 110)         # #0F766E
TEAL_DARK = (19, 78, 74)      # #134E4A
TEAL_BG = (230, 244, 241)     # #E6F4F1
BORDER = (203, 213, 225)      # #CBD5E1
TEXT_MAIN = (30, 41, 59)      # #1E293B
TEXT_SUB = (71, 85, 105)      # #475569
WARN_BG = (254, 243, 199)     # #FEF3C7
WARN_BORDER = (217, 119, 6)   # #D97706
WARN_TEXT = (146, 64, 14)     # #92400E
WHITE = (255, 255, 255)
CARD_BG = (248, 250, 252)     # #F8FAFC


def _find_font(bold: bool = False) -> Path:
    windir = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
    candidates = (
        [
            windir / "msyhbd.ttc",
            windir / "msyh.ttc",
            windir / "simhei.ttf",
            Path("/System/Library/Fonts/STHeiti Medium.ttc"),
            Path("/System/Library/Fonts/Hiragino Sans GB.ttc"),
            Path("/System/Library/Fonts/PingFang.ttc"),
            Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"),
            Path("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"),
        ]
        if bold
        else [
            windir / "msyh.ttc",
            windir / "simhei.ttf",
            Path("/System/Library/Fonts/Hiragino Sans GB.ttc"),
            Path("/System/Library/Fonts/STHeiti Light.ttc"),
            Path("/System/Library/Fonts/STHeiti Medium.ttc"),
            Path("/System/Library/Fonts/PingFang.ttc"),
            Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
            Path("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"),
        ]
    )
    for path in candidates:
        if path.is_file():
            try:
                ImageFont.truetype(str(path), size=24)
                return path
            except OSError:
                continue
    raise RuntimeError("未找到可用的中文字体文件，无法生成中文 PDF。")


FONT_REGULAR_PATH = _find_font(bold=False)
FONT_BOLD_PATH = _find_font(bold=True)


def _font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(str(FONT_BOLD_PATH if bold else FONT_REGULAR_PATH), size=size)


def _wrap_text(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont, max_width: int) -> list[str]:
    lines: list[str] = []
    for paragraph in text.split("\n"):
        if not paragraph:
            lines.append("")
            continue
        cur = ""
        for ch in paragraph:
            test = cur + ch
            bbox = draw.textbbox((0, 0), test, font=font)
            if bbox[2] - bbox[0] <= max_width or not cur:
                cur = test
            else:
                lines.append(cur)
                cur = ch
        if cur:
            lines.append(cur)
    return lines


class ManualBuilder:
    def __init__(self) -> None:
        self.pages: list[Image.Image] = []
        self.img: Image.Image
        self.draw: ImageDraw.ImageDraw
        self.y: int = 0
        self._new_page(with_banner=True)

    def _new_page(self, with_banner: bool = False) -> None:
        self.img = Image.new("RGB", (PAGE_W, PAGE_H), WHITE)
        self.draw = ImageDraw.Draw(self.img)
        self.pages.append(self.img)
        if with_banner:
            self.draw.rectangle([0, 0, PAGE_W, 188], fill=TEAL)
            self.draw.text((MARGIN_X, 42), f"{__app_name__} · 使用说明书", fill=WHITE, font=_font(44, bold=True))
            self.draw.text(
                (MARGIN_X, 108),
                f"版本 V{__version__}  |  Windows 离线单文件版  |  文件不出电脑，不上传任何数据",
                fill=(204, 251, 241),
                font=_font(22, bold=False),
            )
            self.y = 224
        else:
            # 页眉细条
            self.draw.rectangle([0, 0, PAGE_W, 10], fill=TEAL)
            self.draw.text(
                (MARGIN_X, 30),
                f"{__app_name__}（V{__version__}）使用说明书",
                fill=TEXT_SUB,
                font=_font(18),
            )
            self.draw.line([(MARGIN_X, 62), (PAGE_W - MARGIN_X, 62)], fill=BORDER, width=2)
            self.y = 88

    def _ensure_space(self, needed_h: int) -> None:
        if self.y + needed_h > PAGE_H - 96:
            self._new_page(with_banner=False)

    def add_page_break(self) -> None:
        self._new_page(with_banner=False)

    def add_section_title(self, title: str) -> None:
        self._ensure_space(80)
        self.draw.rectangle([MARGIN_X, self.y + 4, MARGIN_X + 8, self.y + 38], fill=TEAL)
        self.draw.text((MARGIN_X + 20, self.y), title, fill=TEAL_DARK, font=_font(30, bold=True))
        self.y += 50
        self.draw.line([(MARGIN_X, self.y), (PAGE_W - MARGIN_X, self.y)], fill=TEAL_BG, width=3)
        self.y += 18

    def add_sub_title(self, title: str) -> None:
        self._ensure_space(52)
        self.draw.text((MARGIN_X, self.y), title, fill=TEAL, font=_font(24, bold=True))
        self.y += 38

    def add_paragraph(self, text: str, font_size: int = 21, color: tuple[int, int, int] = TEXT_MAIN) -> None:
        f = _font(font_size)
        lines = _wrap_text(self.draw, text, f, CONTENT_W)
        line_h = int(font_size * 1.55)
        self._ensure_space(len(lines) * line_h + 12)
        for line in lines:
            self.draw.text((MARGIN_X, self.y), line, fill=color, font=f)
            self.y += line_h
        self.y += 8

    def add_bullets(self, items: Sequence[tuple[str, str]], font_size: int = 20) -> None:
        f_bold = _font(font_size, bold=True)
        f_reg = _font(font_size, bold=False)
        line_h = int(font_size * 1.52)
        for lead, desc in items:
            full = f"• {lead}：{desc}" if lead else f"• {desc}"
            lines = _wrap_text(self.draw, full, f_reg, CONTENT_W - 14)
            self._ensure_space(len(lines) * line_h + 8)
            for idx, line in enumerate(lines):
                if idx == 0 and lead and line.startswith(f"• {lead}："):
                    prefix = f"• {lead}："
                    rest = line[len(prefix) :]
                    self.draw.text((MARGIN_X + 6, self.y), prefix, fill=TEAL_DARK, font=f_bold)
                    pb = self.draw.textbbox((0, 0), prefix, font=f_bold)
                    self.draw.text((MARGIN_X + 6 + (pb[2] - pb[0]), self.y), rest, fill=TEXT_MAIN, font=f_reg)
                else:
                    self.draw.text((MARGIN_X + 24, self.y), line, fill=TEXT_MAIN, font=f_reg)
                self.y += line_h
            self.y += 6

    def add_callout(
        self,
        title: str,
        lines_in: Sequence[str],
        *,
        warning: bool = False,
    ) -> None:
        f_title = _font(21, bold=True)
        f_body = _font(19)
        line_h = 30
        wrapped: list[str] = []
        for item in lines_in:
            wrapped.extend(_wrap_text(self.draw, item, f_body, CONTENT_W - 44))
        box_h = 20 + 34 + len(wrapped) * line_h + 14
        self._ensure_space(box_h + 16)

        bg = WARN_BG if warning else TEAL_BG
        border = WARN_BORDER if warning else TEAL
        t_color = WARN_TEXT if warning else TEAL_DARK

        self.draw.rounded_rectangle(
            [MARGIN_X, self.y, PAGE_W - MARGIN_X, self.y + box_h],
            radius=10,
            fill=bg,
            outline=border,
            width=2,
        )
        cy = self.y + 16
        self.draw.text((MARGIN_X + 22, cy), title, fill=t_color, font=f_title)
        cy += 36
        for line in wrapped:
            self.draw.text((MARGIN_X + 22, cy), line, fill=TEXT_MAIN, font=f_body)
            cy += line_h
        self.y += box_h + 20

    def add_table(self, headers: Sequence[str], rows: Sequence[Sequence[str]], col_ratios: Sequence[float]) -> None:
        f_head = _font(19, bold=True)
        f_cell = _font(18)
        col_widths = [int(CONTENT_W * r) for r in col_ratios]
        col_widths[-1] = CONTENT_W - sum(col_widths[:-1])

        # 计算表头高度
        head_h = 44
        self._ensure_space(head_h + 60)

        x = MARGIN_X
        self.draw.rectangle([MARGIN_X, self.y, PAGE_W - MARGIN_X, self.y + head_h], fill=TEAL)
        for text, w in zip(headers, col_widths):
            self.draw.text((x + 12, self.y + 11), text, fill=WHITE, font=f_head)
            x += w
        self.y += head_h

        for r_idx, row in enumerate(rows):
            wrapped_cols = [_wrap_text(self.draw, cell, f_cell, w - 24) for cell, w in zip(row, col_widths)]
            max_lines = max(len(c) for c in wrapped_cols)
            row_h = max(40, max_lines * 27 + 16)
            if self.y + row_h > PAGE_H - 96:
                self._new_page(with_banner=False)
                # 跨页重绘表头
                x = MARGIN_X
                self.draw.rectangle([MARGIN_X, self.y, PAGE_W - MARGIN_X, self.y + head_h], fill=TEAL)
                for text, w in zip(headers, col_widths):
                    self.draw.text((x + 12, self.y + 11), text, fill=WHITE, font=f_head)
                    x += w
                self.y += head_h

            bg = CARD_BG if r_idx % 2 == 1 else WHITE
            self.draw.rectangle([MARGIN_X, self.y, PAGE_W - MARGIN_X, self.y + row_h], fill=bg, outline=BORDER, width=1)
            x = MARGIN_X
            for lines, w in zip(wrapped_cols, col_widths):
                cy = self.y + 9
                for line in lines:
                    self.draw.text((x + 12, cy), line, fill=TEXT_MAIN, font=f_cell)
                    cy += 27
                x += w
            self.y += row_h
        self.y += 18

    def finalize(self, out_path: Path) -> None:
        total = len(self.pages)
        f_foot = _font(17)
        for idx, page in enumerate(self.pages, start=1):
            d = ImageDraw.Draw(page)
            d.line([(MARGIN_X, PAGE_H - 68), (PAGE_W - MARGIN_X, PAGE_H - 68)], fill=BORDER, width=1)
            d.text(
                (MARGIN_X, PAGE_H - 52),
                "本工具完全离线运行，不上传任何文件 · 源文件默认只读保护",
                fill=TEXT_SUB,
                font=f_foot,
            )
            page_label = f"第 {idx} / {total} 页"
            pb = d.textbbox((0, 0), page_label, font=f_foot)
            d.text((PAGE_W - MARGIN_X - (pb[2] - pb[0]), PAGE_H - 52), page_label, fill=TEXT_SUB, font=f_foot)

        out_path.parent.mkdir(parents=True, exist_ok=True)
        self.pages[0].save(
            str(out_path),
            format="PDF",
            resolution=150.0,
            save_all=True,
            append_images=self.pages[1:],
        )


def build_manual_pdf(out_path: Path | None = None) -> Path:
    target = out_path or (ROOT_DIR / "docs" / "办公批量小工具箱_使用说明.pdf")
    mb = ManualBuilder()

    # 第 1 部分：简介与快速上手
    mb.add_section_title("一、软件简介与快速上手")
    mb.add_paragraph(
        "《办公批量小工具箱》是一款面向 HR、财务、行政、教师及日常办公人群的 Windows 离线免安装单文件工具。"
        "双击压缩包内的 OfficeBatchToolkit.exe 即可运行，无需安装 Python 或其他运行环境。"
    )
    mb.add_callout(
        "核心安全承诺（可断网验证）",
        [
            "1. 100% 本地离线运行：不联网、不登录、不上传任何表格、PDF 或照片。",
            "2. 源文件默认只读保护：除主动勾选并二次确认的「原地改名」外，所有任务绝不修改或删除原文件。",
            "3. 自动防覆盖：输出目录留空时自动在源文件同级创建 output_时间戳 文件夹；若存在同名文件自动追加 _2、_3。",
            "4. 单实例保护与实时日志：同一时间仅允许运行一个窗口，防并发冲突；任务开始即实时写入 log.txt，后台执行不卡界面，可随时点击「取消」。",
        ],
    )
    mb.add_sub_title("三步完成批量处理")
    mb.add_bullets(
        [
            ("第 1 步 · 选文件", "点击「添加文件 / 添加文件夹」，或直接把文件/文件夹拖入软件窗口（文件夹支持递归扫描子目录）。"),
            ("第 2 步 · 设参数", "按需设置拆分列、页码范围、命名规则或图片尺寸，输出目录可留空使用默认位置。"),
            ("第 3 步 · 执行与核对", "点击「开始处理 / 开始执行 / 开始压缩」，完成后在结果弹窗核对成功/失败项，并一键打开输出文件夹或查看 log.txt。"),
        ]
    )

    mb.add_sub_title("六大核心功能速览")
    mb.add_table(
        ["功能页签", "核心功能", "典型办公场景"],
        [
            ["Excel 工具", "按列拆分（含工资条模式）", "按姓名/部门拆分工资表、台账，逐人裁剪打印工资条"],
            ["Excel 工具", "多表纵向合并", "汇总多月/多部门同表头报表，自动标注来源文件"],
            ["PDF 工具", "PDF 合并", "按顺序合并合同、发票、附件，自动跳过加密/损坏文件"],
            ["PDF 工具", "PDF 拆分", "按页码范围（1-3,5）或按每 N 页批量切分扫描件"],
            ["文件与图片", "批量重命名（先预览后执行）", "统一加前后缀、查找替换、自动编号、一键撤销恢复"],
            ["文件与图片", "图片批量压缩与改尺寸", "手机照片批量瘦身发群/上传，自动校正竖拍方向"],
        ],
        [0.18, 0.34, 0.48],
    )

    # 第 2 部分：Excel 工具（独立新页起排，保持章节完整）
    mb.add_page_break()
    mb.add_section_title("二、Excel 工具使用说明")
    mb.add_sub_title("1. 按列拆分（工资表 / 部门表拆分）")
    mb.add_bullets(
        [
            ("支持格式", ".xlsx / .xls / .csv（CSV 优先 UTF-8，自动回退 UTF-16 / GBK，自动识别逗号/分号/制表符分隔，并保守推断纯数值列；前导零、超 15 位长数字及身份证/编码等列自动保持文本）；不支持带宏的 .xlsm。"),
            ("参数设置", "选择单个源文件后，后台自动加载工作表与列名（已有文件再添加新文件时会先确认替换）；可指定表头行号（1–50）及任意拆分列。"),
            ("输出命名", "按拆分列唯一值生成 {原文件名}_{键值}.xlsx；非法字符自动替换为下划线，空值归入 _空白，整值数字自动去 .0，超 120 字符长键截断并附 6 位短哈希防撞名。"),
            ("工资条模式", "勾选后在每条数据行上方自动重复插入表头行（多行间留空行），方便逐人裁剪打印。"),
            ("安全上限", "单次拆分上限 1,000 个分组文件，防止误选身份证号/流水号列瞬间写爆磁盘。"),
        ]
    )
    mb.add_sub_title("2. 多表合并（纵向汇总）")
    mb.add_bullets(
        [
            ("对齐规则", "以首个有效文件的首行表头为基准；列名集合一致时即使列顺序不同也会自动按列名对齐合并，缺列/多列文件自动跳过并在 log.txt 记录差异列。"),
            ("来源追溯", "可勾选末列追加「来源文件」列；输出合并结果_时间戳.xlsx 自动加粗首行并冻结窗格（单次上限 100 万数据行）；完成后汇报总行数并单独标注 0 行数据的空表。"),
        ]
    )
    mb.add_callout(
        "Excel 样式与公式边界说明",
        [
            "• 公式单元格仅保留计算缓存值（无缓存值则为空），不重新计算公式。",
            "• 普通拆分保留字体、填充、边框、对齐、数字格式、列宽、行高与冻结窗格（工资条模式因逐条重复表头不设冻结）；不保留合并单元格、条件格式、数据验证及图片/图表。",
        ],
        warning=True,
    )

    # 第 3 部分：PDF 工具
    mb.add_section_title("三、PDF 工具使用说明")
    mb.add_sub_title("1. PDF 合并")
    mb.add_bullets(
        [
            ("排序与预览", "添加文件或文件夹后，后台自动统计每个 PDF 的页数，支持通过「上移」「下移」调整合并顺序。"),
            ("容错机制", "加密（需打开密码）、损坏或空文件/空页 PDF 自动跳过并记入日志，不中断其他文件合并；仅设权限密码（空打开密码）的电子发票/回单可正常读取。"),
            ("保留内容", "保留原稿页面与基础文档元数据，并按源文件自动生成顶层导航书签（不合并原嵌套书签，复杂交互表单/批注可能不完整保留）。"),
        ]
    )
    mb.add_sub_title("2. PDF 拆分")
    mb.add_bullets(
        [
            ("按页码范围", "例如输入 1-3,5,8-10（兼容中文逗号、分号、波浪号），每段生成一个 PDF；自动拦截越界及重叠页码（如 1-3,2-4）。"),
            ("按每 N 页拆分", "按固定页数切分，末尾不足 N 页照常输出；命名格式 {原名}_p{起}-{止}.pdf，并保留基础文档元数据。"),
        ]
    )

    # 第 4 部分：文件与图片（独立新页起排，与常见问题均衡分布在末页）
    mb.add_page_break()
    mb.add_section_title("四、文件与图片工具使用说明")
    mb.add_sub_title("1. 批量重命名（强制先预览后执行）")
    mb.add_bullets(
        [
            ("组合规则", "支持加前缀、加后缀、查找替换、序号（非负起始值 / 补零位数 / 名前或名后）、扩展名转大/小写。"),
            ("预览校验", "点击「预览重命名」检查空名、非法字符/保留名、列表重名、超长路径（>255 字符）：红字为阻断冲突须先修正；复制模式下输出目录已有同名文件会标橙提示，执行时自动追加 _2 防覆盖。"),
            ("安全模式与一键撤销", "默认「复制到输出文件夹并改名」不碰原文件。若勾选「原地改名」并二次确认，采用两阶段改名（遇错或取消自动整体回滚），完成后生成一次性撤销清单 rename_undo_时间戳.json，可随时点击「从撤销清单恢复」一键还原（用后自动标记为 .used.json 失效，防重复误操作）。"),
            ("崩溃残留自动恢复", "若原地改名途中遭遇断电崩溃，下次在重命名面板添加该目录或其中文件时，软件会自动检测恢复日志并弹窗提示一键整体还原。"),
        ]
    )
    mb.add_sub_title("2. 图片批量压缩与改尺寸")
    mb.add_bullets(
        [
            ("支持格式与上限", "支持 JPG / JPEG / PNG / BMP / WebP；单次最多 2,000 张、单图上限 100 MB、单边上限 20,000 px 并内置防解压炸弹保护（添加时即轻量预检超限或损坏图片并提示过滤）。"),
            ("尺寸与画质", "支持「最长边不超过 N px」「宽度不超过 N px」「不改尺寸仅压缩」三种模式；JPG 质量 60–95（默认 85，支持滑杆与微调框精确设定），自动按 EXIF 校正手机竖拍方向。"),
            ("透明 PNG 保留", "默认统一输出 JPG（透明图白底合成）；勾选保留选项后，含透明通道的 PNG 自动输出为优化后的 PNG。完成后汇总压缩前后体积、节省比例及体积增大张数提示。"),
        ]
    )

    # 第 5 部分：常见问题与安全核验
    mb.add_section_title("五、常见问题与安全核验")
    mb.add_table(
        ["常见问题", "原因与处理建议"],
        [
            [
                "杀毒软件提示风险或拦截",
                "本程序由 Python + PyInstaller 打包为免安装单文件 EXE，未购买商业代码签名，360/电脑管家/Defender 可能误报。选择「允许运行」或「添加信任」即可，也可断网运行验证无任何联网行为。",
            ],
            [
                "提示文件正被占用",
                "源文件正在 Excel / WPS / PDF 阅读器中打开。请先关闭对应软件再重新点击开始。",
            ],
            [
                "中途点击「取消」后的结果",
                "• 拆分任务（Excel 拆分 / PDF 拆分）：保留已生成的分段文件。\n• 合并任务（Excel 合并 / PDF 合并）：中止且不落盘残缺合并文件。\n• 原地改名 / 撤销恢复：自动整体回滚，原文件保持不变。",
            ],
            [
                "需要发送 log.txt 排查问题",
                "log.txt 仅保存本地，记录了文件路径、文件名及表头列名以便定位问题。发给他人前请务必先检查并脱敏工资表字段、姓名等敏感信息。",
            ],
            [
                "核对程序完整性（SHA-256）",
                "可在 PowerShell 中运行 Get-FileHash .\\OfficeBatchToolkit.exe -Algorithm SHA256，与发布页附带的 .sha256 文件核对一致。",
            ],
        ],
        [0.28, 0.72],
    )

    mb.finalize(target)
    return target


if __name__ == "__main__":
    output = build_manual_pdf()
    size_kb = output.stat().st_size / 1024.0
    print(f"Generated: {output} ({size_kb:.1f} KB)")
