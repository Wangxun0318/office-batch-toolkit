"""验收测试套件（自动化覆盖 T-01 至 T-07、T-09、T-10 及扩展回归用例；T-08 见 README.md）。

运行方式：
    .venv\\Scripts\\python.exe -m unittest tests/test_acceptance.py -v
"""

from __future__ import annotations

import csv
import json
import shutil
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import openpyxl
from PIL import Image
from pypdf import PdfReader, PdfWriter

from office_batch_toolkit.app import _collect_files_from_paths
from office_batch_toolkit.common import TaskLogger, has_illegal_filename_chars, sanitize_filename_part
from office_batch_toolkit.excel_tools import merge_excels, split_excel
from office_batch_toolkit.file_tools import (
    MAX_BATCH_IMAGES,
    apply_rename,
    find_rename_conflicts,
    find_rename_warnings,
    inspect_image_limits,
    plan_rename,
    recover_crashed_renames,
    resize_images,
    undo_rename,
)
from office_batch_toolkit.pdf_tools import inspect_pdf, merge_pdfs, split_pdf


def _create_blank_pdf(path: Path, num_pages: int, password: str | None = None) -> None:
    writer = PdfWriter()
    for _ in range(num_pages):
        writer.add_blank_page(width=595, height=842)
    if password:
        writer.encrypt(user_password=password, algorithm="RC4-128")
    with open(path, "wb") as f:
        writer.write(f)
    writer.close()


def _create_test_image(
    path: Path,
    size: tuple[int, int],
    color: tuple[int, int, int] = (40, 120, 180),
    exif_orientation: int | None = None,
    quality: int = 95,
) -> None:
    # 绘制带渐变条纹的图片，便于验证压缩体积下降与 EXIF 方向校正
    w, h = size
    img = Image.new("RGB", (w, h), color)
    px = img.load()
    for y in range(0, h, 8):
        for x in range(0, w, 8):
            px[x, y] = ((x * 7) % 256, (y * 11) % 256, (x + y) % 256)
    save_kwargs = {}
    if path.suffix.lower() in (".jpg", ".jpeg"):
        save_kwargs["quality"] = quality
        if exif_orientation is not None:
            exif = img.getexif()
            exif[274] = exif_orientation  # 274 = Orientation
            save_kwargs["exif"] = exif.tobytes()
    img.save(path, **save_kwargs)


class AcceptanceTestSuite(unittest.TestCase):
    def setUp(self) -> None:
        # T-08：使用含中文、空格与括号的路径作为根目录
        self.tmp_root = Path(tempfile.mkdtemp(prefix="办公工具箱测试 (中文 路径)_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_root, ignore_errors=True)

    # T-01: 200 行工资表按姓名拆分
    def test_T01_split_200_rows_payroll_by_name(self) -> None:
        src = self.tmp_root / "2026年12月工资表.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "工资明细"
        ws.append(["工号", "姓名", "部门", "基本工资", "实发工资"])

        names = [f"员工{i:02d}" for i in range(1, 41)]  # 40 人，每人 5 行 = 200 行
        for row_idx in range(200):
            name = names[row_idx % len(names)]
            ws.append([f"E{row_idx + 1:04d}", name, "财务部", 8000, 7600])
        wb.save(src)
        wb.close()

        out_dir = self.tmp_root / "out_T01"
        progress_ticks: list[tuple[int, int, str]] = []
        res = split_excel(src, "工资明细", "姓名", out_dir, lambda c, t, f: progress_ticks.append((c, t, f)))

        self.assertEqual(res["ok"], 40)
        self.assertEqual(res["failed"], [])
        self.assertEqual(res["total_data_rows"], 200)
        self.assertTrue(len(progress_ticks) > 0)

        xlsx_files = list(out_dir.glob("*.xlsx"))
        self.assertEqual(len(xlsx_files), 40)

        sum_data_rows = 0
        for f in xlsx_files:
            wb_out = openpyxl.load_workbook(f, read_only=True)
            rows = list(wb_out.active.iter_rows(values_only=True))
            wb_out.close()
            self.assertEqual(list(rows[0]), ["工号", "姓名", "部门", "基本工资", "实发工资"])
            sum_data_rows += len(rows) - 1
        self.assertEqual(sum_data_rows, 200)
        self.assertTrue((out_dir / "log.txt").exists())

    # T-02: 拆分键含空格、斜杠与空值 + 工资条模式 + CSV GBK 回退
    def test_T02_split_special_chars_empty_and_csv_gbk(self) -> None:
        src = self.tmp_root / "部门台账.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["编号", "部门", "金额"])
        ws.append([1, "研发部 / A组", 100])
        ws.append([2, "市场:华东*区?", 200])
        ws.append([3, None, 300])
        ws.append([4, "   ", 400])
        wb.save(src)
        wb.close()

        out_dir = self.tmp_root / "out_T02"
        res = split_excel(src, None, "部门", out_dir, None, payslip_mode=True)
        self.assertEqual(res["ok"], 3)
        self.assertEqual(res["failed"], [])

        names = {p.name for p in out_dir.glob("*.xlsx")}
        self.assertIn("部门台账_研发部 _ A组.xlsx", names)
        self.assertIn("部门台账_市场_华东_区_.xlsx", names)
        self.assertIn("部门台账_空白.xlsx", names)

        # 验证工资条模式在每条数据上方都插入了表头
        wb_blank = openpyxl.load_workbook(out_dir / "部门台账_空白.xlsx")
        ws_blank = wb_blank.active
        self.assertEqual(ws_blank.cell(1, 2).value, "部门")
        self.assertEqual(ws_blank.cell(2, 3).value, 300)
        self.assertEqual(ws_blank.cell(4, 2).value, "部门")
        self.assertEqual(ws_blank.cell(5, 3).value, 400)
        wb_blank.close()

        # 验证 CSV GBK 自动回退
        csv_gbk = self.tmp_root / "gbk_数据.csv"
        with open(csv_gbk, "w", encoding="gbk", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["姓名", "城市"])
            writer.writerow(["张三", "北京"])
            writer.writerow(["李四", "上海"])
        out_csv = self.tmp_root / "out_T02_csv"
        res_csv = split_excel(csv_gbk, None, "城市", out_csv, None)
        self.assertEqual(res_csv["ok"], 2)
        log_text = (out_csv / "log.txt").read_text(encoding="utf-8")
        self.assertIn("GBK", log_text)

    # T-03: 合并 3 份同表头表 + 1 份异表头表
    def test_T03_merge_3_same_1_diff_header(self) -> None:
        files: list[Path] = []
        for i in range(1, 4):
            p = self.tmp_root / f"分表_{i}.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["工号", "姓名", "实发"])
            ws.append([f"A{i}1", f"员工{i}A", 5000 + i])
            ws.append([f"A{i}2", f"员工{i}B", 6000 + i])
            wb.save(p)
            wb.close()
            files.append(p)

        diff = self.tmp_root / "异表头_分表.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["工号", "姓名", "补贴"])  # 缺少 实发，多余 补贴
        ws.append(["X1", "异常员工", 999])
        wb.save(diff)
        wb.close()
        files.append(diff)

        out_dir = self.tmp_root / "out_T03"
        res = merge_excels(files, out_dir, True, None)

        self.assertEqual(res["ok"], 3)
        self.assertEqual(len(res["failed"]), 1)
        self.assertEqual(res["failed"][0][0], "异表头_分表.xlsx")
        self.assertIn("表头不一致", res["failed"][0][1])
        self.assertEqual(res["total_rows"], 6)

        merged_file = Path(res["output_file"])
        wb_m = openpyxl.load_workbook(merged_file)
        ws_m = wb_m.active
        self.assertEqual(ws_m.freeze_panes, "A2")
        self.assertTrue(ws_m.cell(1, 1).font.bold)
        self.assertEqual([ws_m.cell(1, c).value for c in range(1, 5)], ["工号", "姓名", "实发", "来源文件"])
        self.assertEqual(ws_m.max_row, 7)  # 1 header + 6 data
        wb_m.close()

        log_text = (out_dir / "log.txt").read_text(encoding="utf-8")
        self.assertIn("缺少列：实发", log_text)
        self.assertIn("多余列：补贴", log_text)

    # T-04: 合并 5 个 PDF（含 1 个加密）
    def test_T04_merge_5_pdfs_with_1_encrypted(self) -> None:
        pdfs: list[Path] = []
        for i, pages in enumerate([2, 3, 1, 4], start=1):
            p = self.tmp_root / f"合同_{i}.pdf"
            _create_blank_pdf(p, pages)
            pdfs.append(p)

        enc_pdf = self.tmp_root / "加密合同.pdf"
        _create_blank_pdf(enc_pdf, 5, password="secret")
        pdfs.insert(2, enc_pdf)  # 放在中间确保不会中断后续合并

        out_dir = self.tmp_root / "out_T04"
        res = merge_pdfs(pdfs, out_dir, None)

        self.assertEqual(res["ok"], 4)
        self.assertEqual(res["total_pages"], 10)
        self.assertEqual(len(res["failed"]), 1)
        self.assertEqual(res["failed"][0][0], "加密合同.pdf")
        self.assertIn("加密/损坏", res["failed"][0][1])

        reader = PdfReader(res["output_file"])
        self.assertEqual(len(reader.pages), 10)

    # T-05: PDF 按 "1-3,5" 拆分与按每 2 页拆分 + 页码越界拦截
    def test_T05_split_pdf_range_every_n_and_out_of_bounds(self) -> None:
        src = self.tmp_root / "年度报告.pdf"
        _create_blank_pdf(src, 7)

        # 按范围 "1-3,5"
        out_range = self.tmp_root / "out_T05_range"
        res_r = split_pdf(src, "range", "1-3,5", out_range, None)
        self.assertEqual(res_r["ok"], 2)
        self.assertEqual(res_r["failed"], [])
        f1 = out_range / "年度报告_p1-3.pdf"
        f2 = out_range / "年度报告_p5-5.pdf"
        self.assertTrue(f1.exists())
        self.assertTrue(f2.exists())
        self.assertEqual(len(PdfReader(f1).pages), 3)
        self.assertEqual(len(PdfReader(f2).pages), 1)

        # 按每 2 页拆分（7 页 -> 2, 2, 2, 1）
        out_n = self.tmp_root / "out_T05_every_n"
        res_n = split_pdf(src, "every_n", 2, out_n, None)
        self.assertEqual(res_n["ok"], 4)
        expected = [
            ("年度报告_p1-2.pdf", 2),
            ("年度报告_p3-4.pdf", 2),
            ("年度报告_p5-6.pdf", 2),
            ("年度报告_p7-7.pdf", 1),
        ]
        for fname, cnt in expected:
            fp = out_n / fname
            self.assertTrue(fp.exists(), f"missing {fname}")
            self.assertEqual(len(PdfReader(fp).pages), cnt)

        # 页码越界应先报错不执行
        out_oob = self.tmp_root / "out_T05_oob"
        res_oob = split_pdf(src, "range", "1-3,9", out_oob, None)
        self.assertEqual(res_oob["ok"], 0)
        self.assertEqual(len(res_oob["failed"]), 1)
        self.assertIn("1 至 7", res_oob["failed"][0][1])
        self.assertEqual(list(out_oob.glob("*.pdf")), [])

    # T-06: 100 个文件批量加前缀 + 序号重命名
    def test_T06_batch_rename_100_files(self) -> None:
        src_dir = self.tmp_root / "原始作业"
        src_dir.mkdir()
        src_files: list[Path] = []
        for i in range(1, 101):
            p = src_dir / f"doc_{i}.TXT"
            p.write_text(f"content {i}", encoding="utf-8")
            src_files.append(p)

        rules = {
            "prefix": "语文作业_",
            "suffix": "",
            "find": "doc_",
            "replace": "学生",
            "use_seq": True,
            "seq_start": 1,
            "seq_digits": 3,
            "seq_pos": "suffix",
            "ext_case": "lower",
        }
        plan = plan_rename(src_files, rules)
        self.assertEqual(len(plan), 100)
        self.assertEqual(find_rename_conflicts(plan), {})

        out_dir = self.tmp_root / "out_T06"
        res = apply_rename(plan, out_dir, in_place=False)
        self.assertEqual(res["ok"], 100)
        self.assertEqual(res["failed"], [])

        # 原文件全部完好未改动
        for p in src_files:
            self.assertTrue(p.exists())

        # 新名全部符合预览
        for _, expected_name in plan:
            self.assertTrue((out_dir / expected_name).exists(), f"missing {expected_name}")
        self.assertTrue((out_dir / "语文作业_学生1_001.txt").exists())
        self.assertTrue((out_dir / "语文作业_学生100_100.txt").exists())

    # T-07: 50 张手机照片压缩（含竖拍 EXIF 校正与损坏图 1 张）
    def test_T07_compress_50_photos_with_portrait_and_broken(self) -> None:
        img_dir = self.tmp_root / "手机照片"
        img_dir.mkdir()
        imgs: list[Path] = []

        # 48 张普通大图 (2400x1600)
        for i in range(1, 49):
            p = img_dir / f"IMG_{i:03d}.jpg"
            _create_test_image(p, (2400, 1600), quality=95)
            imgs.append(p)

        # 1 张竖拍图：原始存储为横图 2400x1600，EXIF Orientation=6 (顺时针旋转 90 度变成竖图 1600x2400)
        portrait = img_dir / "竖拍照片.jpg"
        _create_test_image(portrait, (2400, 1600), exif_orientation=6, quality=95)
        imgs.append(portrait)

        # 1 张损坏图
        broken = img_dir / "损坏照片.jpg"
        broken.write_bytes(b"not-a-valid-jpeg-file-data")
        imgs.append(broken)

        out_dir = self.tmp_root / "out_T07"
        res = resize_images(imgs, {"mode": "max_edge", "size": 1200}, 75, out_dir, None)

        self.assertEqual(res["ok"], 49)
        self.assertEqual(len(res["failed"]), 1)
        self.assertEqual(res["failed"][0][0], "损坏照片.jpg")
        self.assertLess(res["new_bytes"], res["orig_bytes"])

        # 验证竖拍照片方向校正后高 > 宽，且最长边 == 1200
        with Image.open(out_dir / "竖拍照片.jpg") as im_out:
            w, h = im_out.size
            self.assertEqual((w, h), (800, 1200))

    # T-09: 处理中途点取消
    def test_T09_cancel_mid_process_preserves_completed(self) -> None:
        src = self.tmp_root / "待取消测试.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["姓名", "金额"])
        for i in range(1, 21):
            ws.append([f"人员{i:02d}", i * 100])
        wb.save(src)
        wb.close()

        out_dir = self.tmp_root / "out_T09"
        cancel_ev = threading.Event()

        def _cb(cur: int, total: int, fname: str) -> None:
            if cur >= 5:
                cancel_ev.set()

        res = split_excel(src, None, "姓名", out_dir, _cb, cancel_event=cancel_ev)
        self.assertTrue(res["cancelled"])
        self.assertGreaterEqual(res["ok"], 5)
        self.assertLess(res["ok"], 20)
        self.assertEqual(len(list(out_dir.glob("*.xlsx"))), res["ok"])

    # T-10: 输出目录已存在同名文件时再跑一次（绝不覆盖，自动追加 _2）
    def test_T10_no_overwrite_auto_suffix(self) -> None:
        src = self.tmp_root / "重复运行.pdf"
        _create_blank_pdf(src, 4)

        out_dir = self.tmp_root / "out_T10"
        res1 = split_pdf(src, "every_n", 2, out_dir, None)
        self.assertEqual(res1["ok"], 2)
        first_file = out_dir / "重复运行_p1-2.pdf"
        first_mtime = first_file.stat().st_mtime_ns

        # 第二次输出到同一目录
        res2 = split_pdf(src, "every_n", 2, out_dir, None)
        self.assertEqual(res2["ok"], 2)
        second_file = out_dir / "重复运行_p1-2_2.pdf"

        self.assertTrue(first_file.exists())
        self.assertTrue(second_file.exists())
        self.assertEqual(first_file.stat().st_mtime_ns, first_mtime)

        log_text = (out_dir / "log.txt").read_text(encoding="utf-8")
        self.assertIn("输出文件重名，已自动改名为：重复运行_p1-2_2.pdf", log_text)

    # 回归测试：原地链式/互换重命名不产生误判冲突
    def test_in_place_chain_and_swap_rename(self) -> None:
        d = self.tmp_root / "in_place_chain"
        d.mkdir()
        f1 = d / "001.txt"
        f2 = d / "002.txt"
        f1.write_text("file1", encoding="utf-8")
        f2.write_text("file2", encoding="utf-8")

        # 链式移位：001.txt -> 002.txt, 002.txt -> 003.txt
        plan = [(str(f1), "002.txt"), (str(f2), "003.txt")]
        self.assertEqual(find_rename_conflicts(plan, in_place=True), {})
        res = apply_rename(plan, None, in_place=True)

        self.assertEqual(res["ok"], 2)
        self.assertEqual(res["failed"], [])
        self.assertEqual(res["conflicts"], [])
        self.assertFalse(f1.exists())
        self.assertEqual((d / "002.txt").read_text(encoding="utf-8"), "file1")
        self.assertEqual((d / "003.txt").read_text(encoding="utf-8"), "file2")
        self.assertEqual(res["path_mapping"][str(f1)], str(d / "002.txt"))
        self.assertEqual(res["path_mapping"][str(f2)], str(d / "003.txt"))

    # 回归测试：多后缀保留名、"."/".." 以及替换后仅剩扩展名的冲突拦截
    def test_illegal_filename_and_empty_stem_checks(self) -> None:
        self.assertTrue(has_illegal_filename_chars("CON.txt.bak"))
        self.assertTrue(has_illegal_filename_chars("."))
        self.assertTrue(has_illegal_filename_chars(".."))
        self.assertEqual(sanitize_filename_part("CON.txt"), "_CON.txt")

        f = self.tmp_root / "foo.txt"
        f.write_text("hi", encoding="utf-8")
        plan = plan_rename([f], {"find": "foo", "replace": "", "use_seq": False})
        self.assertEqual(plan[0][1], ".txt")
        conflicts = find_rename_conflicts(plan)
        self.assertIn(0, conflicts)

    # 回归测试：文件夹添加支持递归子目录扫描与扩展名过滤
    def test_collect_files_from_paths_recursive(self) -> None:
        root_dir = self.tmp_root / "nested_docs"
        sub_dir = root_dir / "子目录A" / "更深目录"
        sub_dir.mkdir(parents=True)
        top_xlsx = root_dir / "top.xlsx"
        deep_xlsx = sub_dir / "deep.xlsx"
        ignored_txt = sub_dir / "note.txt"
        top_xlsx.write_bytes(b"a")
        deep_xlsx.write_bytes(b"b")
        ignored_txt.write_text("ignore", encoding="utf-8")

        found = _collect_files_from_paths([str(root_dir)], allowed_exts={".xlsx"})
        found_names = {Path(p).name for p in found}
        self.assertEqual(found_names, {"top.xlsx", "deep.xlsx"})

    # 回归测试：TaskLogger 在 finish() 前即实时落盘，避免中途崩溃丢日志
    def test_task_logger_flushes_immediately(self) -> None:
        log_dir = self.tmp_root / "log_realtime"
        logger = TaskLogger(log_dir, "实时日志测试")
        logger.info("步骤 1 完成")
        log_file = log_dir / "log.txt"
        self.assertTrue(log_file.exists())
        text = log_file.read_text(encoding="utf-8")
        self.assertIn("步骤 1 完成", text)

    # 回归测试：重命名预览检测目标目录已有文件 + 拒绝负/小数序号 + 原地改名撤销清单与取消回滚
    def test_rename_preview_disk_conflict_undo_and_rollback(self) -> None:
        src_dir = self.tmp_root / "rn_disk"
        out_dir = self.tmp_root / "rn_out"
        src_dir.mkdir()
        out_dir.mkdir()

        f1 = src_dir / "a.txt"
        f2 = src_dir / "b.txt"
        f1.write_text("1", encoding="utf-8")
        f2.write_text("2", encoding="utf-8")

        # 负序号与小数序号应报错
        with self.assertRaises(ValueError):
            plan_rename([f1], {"use_seq": True, "seq_start": -1})
        with self.assertRaises(ValueError):
            plan_rename([f1], {"use_seq": True, "seq_start": 1.5})

        # 复制模式：输出目录已存在同名文件为非阻断提示（允许走 _2 防覆盖），不阻断执行
        (out_dir / "a.txt").write_text("existing", encoding="utf-8")
        self.assertEqual(find_rename_conflicts([(str(f1), "a.txt")], in_place=False, out_dir=out_dir), {})
        warnings = find_rename_warnings([(str(f1), "a.txt")], in_place=False, out_dir=out_dir)
        self.assertIn(0, warnings)
        self.assertIn("_2", warnings[0])

        # 原地模式：同目录存在非本批同名文件必须硬阻断
        other = src_dir / "existing.txt"
        other.write_text("keep", encoding="utf-8")
        in_place_conflicts = find_rename_conflicts([(str(f1), "existing.txt")], in_place=True)
        self.assertIn(0, in_place_conflicts)
        self.assertIn("同目录已存在同名文件", in_place_conflicts[0])

        # 原地模式：成功时应生成撤销清单 JSON，且 undo_rename 能一键恢复原名
        plan_ok = [(str(f1), "a_new.txt"), (str(f2), "b_new.txt")]
        res_ok = apply_rename(plan_ok, None, in_place=True)
        self.assertEqual(res_ok["ok"], 2)
        self.assertTrue(res_ok["undo_file"] and Path(res_ok["undo_file"]).exists())
        undo_data = json.loads(Path(res_ok["undo_file"]).read_text(encoding="utf-8"))
        self.assertEqual(len(undo_data), 2)

        res_undo = undo_rename(res_ok["undo_file"])
        self.assertEqual(res_undo["ok"], 2)
        self.assertTrue(f1.exists() and f2.exists())
        self.assertFalse((src_dir / "a_new.txt").exists())

        # 原地模式：中途取消应整体回滚且不残留 .__tmp_rename_*
        cancel_ev = threading.Event()
        cancel_ev.set()
        res_cancel = apply_rename(
            [(str(f1), "x.txt"), (str(f2), "y.txt")],
            None,
            in_place=True,
            cancel_event=cancel_ev,
        )
        self.assertTrue(res_cancel["cancelled"])
        self.assertEqual(res_cancel["ok"], 0)
        self.assertTrue(f1.exists() and f2.exists())
        self.assertEqual(list(src_dir.glob(".__tmp_*")), [])

    # 回归测试：Excel 拆分分组上限、合并按列名自动对齐列顺序、分号分隔 CSV
    def test_excel_split_limit_merge_reorder_and_semicolon_csv(self) -> None:
        # 1. 拆分分组上限拦截
        src = self.tmp_root / "many_groups.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["ID", "值"])
        for i in range(1, 6):
            ws.append([f"K{i}", i])
        wb.save(src)
        wb.close()
        res_limit = split_excel(src, None, "ID", self.tmp_root / "out_limit", None, max_groups=3)
        self.assertEqual(res_limit["ok"], 0)
        self.assertIn("上限", res_limit["failed"][0][1])

        # 2. 多表合并列顺序不同自动按列名对齐
        t1 = self.tmp_root / "order1.xlsx"
        t2 = self.tmp_root / "order2.xlsx"
        wb1 = openpyxl.Workbook()
        wb1.active.append(["工号", "姓名", "金额"])
        wb1.active.append(["01", "张三", 100])
        wb1.save(t1)
        wb1.close()

        wb2 = openpyxl.Workbook()
        wb2.active.append(["金额", "工号", "姓名"])  # 列顺序不同但列名集合一致
        wb2.active.append([200, "02", "李四"])
        wb2.save(t2)
        wb2.close()

        res_m = merge_excels([t1, t2], self.tmp_root / "out_reorder", False, None)
        self.assertEqual(res_m["ok"], 2)
        self.assertEqual(res_m["failed"], [])
        wb_res = openpyxl.load_workbook(res_m["output_file"], read_only=True)
        rows = list(wb_res.active.iter_rows(values_only=True))
        wb_res.close()
        self.assertEqual(list(rows[0]), ["工号", "姓名", "金额"])
        self.assertEqual(list(rows[2]), ["02", "李四", 200])

        # 3. 分号分隔 CSV 自动识别
        semi_csv = self.tmp_root / "semi.csv"
        semi_csv.write_text("姓名;城市\n王五;深圳\n赵六;广州\n", encoding="utf-8")
        res_semi = split_excel(semi_csv, None, "城市", self.tmp_root / "out_semi", None)
        self.assertEqual(res_semi["ok"], 2)

    # 回归测试：PDF 重叠页码拦截、书签保留、合并取消不落盘、图片非法字符串规则报错
    def test_pdf_overlap_bookmarks_cancel_and_image_invalid_rule(self) -> None:
        p1 = self.tmp_root / "doc1.pdf"
        p2 = self.tmp_root / "doc2.pdf"
        _create_blank_pdf(p1, 5)
        _create_blank_pdf(p2, 2)

        # 重叠页码应拦截
        res_ov = split_pdf(p1, "range", "1-3,2-4", self.tmp_root / "out_ov", None)
        self.assertEqual(res_ov["ok"], 0)
        self.assertIn("重叠", res_ov["failed"][0][1])

        # 正常合并生成顶层书签
        out_bm = self.tmp_root / "out_bm"
        res_bm = merge_pdfs([p1, p2], out_bm, None)
        self.assertEqual(res_bm["ok"], 2)
        reader = PdfReader(res_bm["output_file"])
        self.assertEqual(len(reader.outline), 2)

        # 合并取消不应落盘部分 PDF
        out_c = self.tmp_root / "out_pdf_cancel"
        ev = threading.Event()
        ev.set()
        res_c = merge_pdfs([p1, p2], out_c, None, cancel_event=ev)
        self.assertTrue(res_c["cancelled"])
        self.assertEqual(res_c["ok"], 0)
        self.assertEqual(list(out_c.glob("*.pdf")), [])

        # 图片非法字符串规则及缺少 mode 的字典规则均应报错，不静默降级
        img_p = self.tmp_root / "sample.jpg"
        _create_test_image(img_p, (400, 300))
        res_img = resize_images([img_p], "max_edge", 85, self.tmp_root / "out_bad_rule", None)
        self.assertEqual(res_img["ok"], 0)
        self.assertEqual(len(res_img["failed"]), 1)

        res_img2 = resize_images([img_p], {"size": 200}, 85, self.tmp_root / "out_bad_dict", None)
        self.assertEqual(res_img2["ok"], 0)
        self.assertIn("mode", res_img2["failed"][0][1])

    # 回归测试：原地改名执行前冲突复核、撤销不二次生成清单、图片单次张数上限
    def test_in_place_precheck_undo_no_secondary_manifest_and_image_batch_cap(self) -> None:
        d = self.tmp_root / "precheck_dir"
        d.mkdir()
        src = d / "src.txt"
        existing = d / "target.txt"
        src.write_text("source", encoding="utf-8")
        existing.write_text("keep", encoding="utf-8")

        # 1. 绕过预览直接调用 apply_rename(in_place=True)，执行前复核应拦截且不修改任何文件
        res_block = apply_rename([(str(src), "target.txt")], None, in_place=True)
        self.assertEqual(res_block["ok"], 0)
        self.assertTrue(any("执行前复核失败" in reason for _, reason in res_block["failed"]))
        self.assertEqual(src.read_text(encoding="utf-8"), "source")
        self.assertEqual(existing.read_text(encoding="utf-8"), "keep")

        # 2. 正常原地改名后执行 undo_rename，不应再次生成第二个 rename_undo_*.json，且原清单自动标记为 .used.json 失效
        res_ok = apply_rename([(str(src), "renamed.txt")], None, in_place=True)
        self.assertEqual(res_ok["ok"], 1)
        undo_path = Path(res_ok["undo_file"])
        res_undo = undo_rename(undo_path)
        self.assertEqual(res_undo["ok"], 1)
        self.assertEqual(res_undo["undo_file"], "")
        self.assertFalse(undo_path.exists())
        used_files = list(d.glob("rename_undo_*.used.json"))
        self.assertEqual(len(used_files), 1)
        res_reuse = undo_rename(used_files[0])
        self.assertEqual(res_reuse["ok"], 0)
        self.assertIn("已使用过", res_reuse["failed"][0][1])

        # .used_2.json 也必须被失效守卫拦截
        used2 = d / "rename_undo_dup.used_2.json"
        used2.write_text("[]", encoding="utf-8")
        res_reuse2 = undo_rename(used2)
        self.assertEqual(res_reuse2["ok"], 0)
        self.assertIn("已使用过", res_reuse2["failed"][0][1])

        # 3. 模拟阶段 2 中途崩溃（1 个已落盘 final，1 个仍在 tmp），recover_crashed_renames 应整体恢复并清理日志
        tmp_f = d / ".__tmp_rename_deadbeef.txt"
        orig_f = d / "recovered_orig.txt"
        tmp_f.write_text("saved_data", encoding="utf-8")

        final_f2 = d / "committed_final.txt"
        orig_f2 = d / "recovered_orig2.txt"
        final_f2.write_text("committed_data", encoding="utf-8")

        journal_f = d / ".__rename_journal_20261207_000000.json"
        journal_f.write_text(
            json.dumps(
                [
                    {"orig": str(orig_f), "tmp": str(tmp_f)},
                    {"orig": str(orig_f2), "tmp": str(d / ".__tmp_rename_gone.txt"), "final": str(final_f2)},
                ]
            ),
            encoding="utf-8",
        )
        rec = recover_crashed_renames(d)
        self.assertEqual(rec["ok"], 2)
        self.assertEqual(rec["failed"], [])
        self.assertEqual(orig_f.read_text(encoding="utf-8"), "saved_data")
        self.assertEqual(orig_f2.read_text(encoding="utf-8"), "committed_data")
        self.assertFalse(tmp_f.exists())
        self.assertFalse(final_f2.exists())
        self.assertFalse(journal_f.exists())

        # 4. 图片批量超过 MAX_BATCH_IMAGES 张数上限应直接拦截
        fake_imgs = [d / f"img_{i}.jpg" for i in range(MAX_BATCH_IMAGES + 1)]
        res_cap = resize_images(fake_imgs, "compress_only", 85, self.tmp_root / "out_cap", None)
        self.assertEqual(res_cap["ok"], 0)
        self.assertIn(str(MAX_BATCH_IMAGES), res_cap["failed"][0][1])

    # 回归测试：链式互换阶段 2 崩溃恢复、原名冲突上报、孤儿 .tmp 清理、真实 resolve_unique_path 产出 .used_2.json 拦截
    def test_crash_recovery_chain_swap_idempotency_and_real_used_2(self) -> None:
        d = self.tmp_root / "swap_rec_dir"
        d.mkdir()

        # 1. 孤儿 .__rename_journal_*.tmp 应被自动清理
        orphan_tmp = d / ".__rename_journal_20261207_120000.tmp"
        orphan_tmp.write_text("partial", encoding="utf-8")

        # 2. 模拟互换改名 A<->B 在阶段 2 崩溃：A 已落盘到 B，B 仍在 tmp
        file_a = d / "A.txt"
        file_b = d / "B.txt"
        tmp_b = d / ".__tmp_rename_b.txt"
        file_b.write_text("content_A", encoding="utf-8")  # A 已经改名为 B
        tmp_b.write_text("content_B", encoding="utf-8")   # B 还在临时名
        jpath = d / ".__rename_journal_swap.json"
        jpath.write_text(
            json.dumps(
                [
                    {"orig": str(file_a), "tmp": str(d / ".__tmp_rename_a.txt"), "final": str(file_b)},
                    {"orig": str(file_b), "tmp": str(tmp_b)},
                ]
            ),
            encoding="utf-8",
        )

        rec = recover_crashed_renames(d)
        self.assertEqual(rec["ok"], 2)
        self.assertEqual(rec["failed"], [])
        self.assertFalse(orphan_tmp.exists())
        self.assertFalse(jpath.exists())
        self.assertEqual(file_a.read_text(encoding="utf-8"), "content_A")
        self.assertEqual(file_b.read_text(encoding="utf-8"), "content_B")

        # 3. 模拟恢复时原名被外部重建 -> 保留临时文件、保留日志、明确记入 failed
        conflict_orig = d / "conflict.txt"
        conflict_tmp = d / ".__tmp_rename_c.txt"
        conflict_orig.write_text("external_new", encoding="utf-8")
        conflict_tmp.write_text("old_data", encoding="utf-8")
        jpath2 = d / ".__rename_journal_conflict.json"
        jpath2.write_text(json.dumps([{"orig": str(conflict_orig), "tmp": str(conflict_tmp)}]), encoding="utf-8")

        rec2 = recover_crashed_renames(d)
        self.assertEqual(rec2["ok"], 0)
        self.assertEqual(len(rec2["failed"]), 1)
        self.assertIn("目标原名已存在", rec2["failed"][0][1])
        self.assertTrue(conflict_tmp.exists())
        self.assertTrue(jpath2.exists())

        # 4. 真实驱动 resolve_unique_path 产出 .used_2.json，验证二次复用被拦截
        u_dir = self.tmp_root / "real_used_2"
        u_dir.mkdir()
        s = u_dir / "one.txt"
        s.write_text("1", encoding="utf-8")
        res_rn = apply_rename([(str(s), "two.txt")], None, in_place=True)
        undo_p = Path(res_rn["undo_file"])
        # 预先制造同名 .used.json，迫使 undo_rename 通过 resolve_unique_path 生成 .used_2.json
        pre_used = undo_p.with_name(undo_p.stem + ".used.json")
        pre_used.write_text("[]", encoding="utf-8")

        res_u = undo_rename(undo_p)
        self.assertEqual(res_u["ok"], 1)
        real_used2 = undo_p.with_name(undo_p.stem + ".used_2.json")
        self.assertTrue(real_used2.exists())
        res_u2 = undo_rename(real_used2)
        self.assertEqual(res_u2["ok"], 0)
        self.assertIn("已使用过", res_u2["failed"][0][1])

    # 回归测试：回滚冲突保留恢复日志并上报 failed + 撤销改名失败时原子内容锁定 {"used": true}
    def test_rollback_conflict_preserves_journal_and_undo_content_lock_fallback(self) -> None:
        d = self.tmp_root / "rb_conflict_dir"
        d.mkdir()
        f1 = d / "alpha.txt"
        f2 = d / "beta.txt"
        f1.write_text("alpha", encoding="utf-8")
        f2.write_text("beta", encoding="utf-8")

        real_rename = __import__("os").rename
        phase2_hit = {"count": 0}

        def _flaky_rename(src: str, dst: str) -> None:
            # 阶段 2 第一个文件落盘时，先模拟外部重建 alpha.txt 再抛错触发回滚
            if Path(dst).name == "alpha_new.txt" and phase2_hit["count"] == 0:
                phase2_hit["count"] += 1
                f1.write_text("external_recreated", encoding="utf-8")
                raise OSError("simulated phase2 failure")
            real_rename(src, dst)

        with patch("office_batch_toolkit.file_tools.os.rename", side_effect=_flaky_rename):
            res = apply_rename([(str(f1), "alpha_new.txt"), (str(f2), "beta_new.txt")], None, in_place=True)

        self.assertEqual(res["ok"], 0)
        self.assertTrue(any("回滚冲突" in reason for _, reason in res["failed"]))
        # 回滚有冲突时恢复日志必须保留，不得删除
        self.assertEqual(len(list(d.glob(".__rename_journal_*.json"))), 1)

        # 测试 undo_rename 在改名 .used.json 失败时兜底原子写入 {"used": true}
        u_dir = self.tmp_root / "undo_lock_fallback"
        u_dir.mkdir()
        s = u_dir / "item.txt"
        s.write_text("data", encoding="utf-8")
        res_ok = apply_rename([(str(s), "item_new.txt")], None, in_place=True)
        undo_p = Path(res_ok["undo_file"])

        def _fail_used_rename(src: str, dst: str) -> None:
            if ".used" in Path(dst).name:
                raise PermissionError("locked by antivirus")
            real_rename(src, dst)

        with patch("office_batch_toolkit.file_tools.os.rename", side_effect=_fail_used_rename):
            res_undo = undo_rename(undo_p)
        self.assertEqual(res_undo["ok"], 1)
        self.assertEqual(res_undo["failed"], [])
        self.assertEqual(json.loads(undo_p.read_text(encoding="utf-8")), {"used": True})

        # 再次调用被内容锁拦截
        res_again = undo_rename(undo_p)
        self.assertEqual(res_again["ok"], 0)
        self.assertIn("已使用过", res_again["failed"][0][1])

    # 回归测试：发布打包脚本将 EXE 与 PDF 使用说明打进 zip 并生成对应 SHA-256
    def test_package_release_zip_contains_exe_and_pdf_manual(self) -> None:
        from docs.package_release import EXE_NAME, PDF_NAME, package_release

        fake_dist = self.tmp_root / "fake_dist"
        fake_dist.mkdir()
        (fake_dist / EXE_NAME).write_bytes(b"MZ-fake-exe-payload")

        zip_path = package_release(dist_dir=fake_dist)
        self.assertTrue(zip_path.exists())
        self.assertTrue((fake_dist / f"{EXE_NAME}.sha256").exists())
        self.assertTrue((fake_dist / f"{zip_path.name}.sha256").exists())

        with zipfile.ZipFile(zip_path, "r") as zf:
            names = set(zf.namelist())
        self.assertEqual(names, {EXE_NAME, PDF_NAME})

    # 回归测试：阶段 1 出错整体回滚并删日志；阶段 2 成功但写撤销清单失败仍删日志；多目录按各自目录写恢复日志
    def test_stage1_full_rollback_journal_cleanup_and_multidir_journals(self) -> None:
        # 1. 阶段 1 第 2 个文件被占用 -> 第 1 个已暂存文件整体回滚且恢复日志被清理
        d1 = self.tmp_root / "s1_rollback"
        d1.mkdir()
        a = d1 / "a.txt"
        b = d1 / "b.txt"
        a.write_text("A", encoding="utf-8")
        b.write_text("B", encoding="utf-8")

        real_rename = __import__("os").rename

        def _lock_second(src: str, dst: str) -> None:
            if Path(src).name == "b.txt":
                raise PermissionError("locked by excel")
            real_rename(src, dst)

        with patch("office_batch_toolkit.file_tools.os.rename", side_effect=_lock_second):
            res_s1 = apply_rename([(str(a), "a_new.txt"), (str(b), "b_new.txt")], None, in_place=True)

        self.assertEqual(res_s1["ok"], 0)
        self.assertEqual(len(res_s1["failed"]), 1)
        self.assertTrue(a.exists() and b.exists())
        self.assertFalse((d1 / "a_new.txt").exists())
        self.assertEqual(list(d1.glob(".__rename_journal_*.json")), [])

        # 2. 多目录原地改名：各自目录都写入恢复日志，完成后全部清理
        dir_x = self.tmp_root / "multi_x"
        dir_y = self.tmp_root / "multi_y"
        dir_x.mkdir()
        dir_y.mkdir()
        fx = dir_x / "x.txt"
        fy = dir_y / "y.txt"
        fx.write_text("X", encoding="utf-8")
        fy.write_text("Y", encoding="utf-8")

        seen_journals: dict[str, int] = {"x": 0, "y": 0}
        real_replace = __import__("os").replace

        def _spy_replace(src: str, dst: str) -> None:
            real_replace(src, dst)
            p = Path(dst)
            if p.parent.resolve() == dir_x.resolve() and p.name.startswith(".__rename_journal_"):
                seen_journals["x"] += 1
            elif p.parent.resolve() == dir_y.resolve() and p.name.startswith(".__rename_journal_"):
                seen_journals["y"] += 1

        with patch("office_batch_toolkit.file_tools.os.replace", side_effect=_spy_replace):
            res_multi = apply_rename([(str(fx), "x2.txt"), (str(fy), "y2.txt")], None, in_place=True)

        self.assertEqual(res_multi["ok"], 2)
        self.assertGreater(seen_journals["x"], 0)
        self.assertGreater(seen_journals["y"], 0)
        self.assertEqual(list(dir_x.glob(".__rename_journal_*.json")), [])
        self.assertEqual(list(dir_y.glob(".__rename_journal_*.json")), [])

        # 3. 阶段 2 正常完成但写撤销清单失败（failed 非空）-> 恢复日志仍必须被清理，避免下次误还原
        d3 = self.tmp_root / "s2_undo_fail"
        d3.mkdir()
        u1 = d3 / "doc.txt"
        u1.write_text("hello", encoding="utf-8")
        real_open = open

        def _fail_undo_open(file, mode="r", *args, **kwargs):
            if "w" in str(mode) and "rename_undo_" in str(file):
                raise PermissionError("cannot write undo json")
            return real_open(file, mode, *args, **kwargs)

        with patch("builtins.open", side_effect=_fail_undo_open):
            res_u = apply_rename([(str(u1), "doc_renamed.txt")], None, in_place=True)

        self.assertEqual(res_u["ok"], 1)
        self.assertTrue(any("撤销清单写入失败" in r for _, r in res_u["failed"]))
        self.assertTrue((d3 / "doc_renamed.txt").exists())
        self.assertEqual(list(d3.glob(".__rename_journal_*.json")), [])

    # 回归测试：P1-1 AES-128/AES-256 电子发票权限密码 PDF、用户密码加密、损坏/空 PDF；P2-1 无原始堆栈；P2-2 保留名单独文案
    def test_aes_pdfs_clean_logs_and_reserved_name_message(self) -> None:
        pdf_dir = self.tmp_root / "aes_pdfs"
        pdf_dir.mkdir()

        def _make_enc_pdf(name: str, pages: int, user_pw: str, owner_pw: str, algo: str) -> Path:
            p = pdf_dir / name
            w = PdfWriter()
            for _ in range(pages):
                w.add_blank_page(width=595, height=842)
            w.encrypt(user_password=user_pw, owner_password=owner_pw, algorithm=algo)
            with open(p, "wb") as f:
                w.write(f)
            w.close()
            return p

        aes128_owner = _make_enc_pdf("发票_AES128.pdf", 2, "", "owner123", "AES-128")
        aes256_owner = _make_enc_pdf("回单_AES256.pdf", 3, "", "owner456", "AES-256")
        aes256_user = _make_enc_pdf("需密码_AES256.pdf", 2, "secret", "owner789", "AES-256")
        broken_pdf = pdf_dir / "损坏.pdf"
        broken_pdf.write_bytes(b"not-a-pdf-at-all")
        empty_pdf = pdf_dir / "空文件.pdf"
        empty_pdf.write_bytes(b"")

        # 仅权限密码（空打开密码）的 AES-128 / AES-256 均应可读
        self.assertEqual(inspect_pdf(aes128_owner), (2, None))
        self.assertEqual(inspect_pdf(aes256_owner), (3, None))
        # 有打开密码、损坏、空文件均应被识别为不可读，且 0KB 空文件单独提示“空文件”
        self.assertIsNone(inspect_pdf(aes256_user)[0])
        self.assertIsNone(inspect_pdf(broken_pdf)[0])
        self.assertEqual(inspect_pdf(empty_pdf), (None, "空文件"))

        # 混合合并：2 个权限密码 AES 正常合入（共 5 页），3 个异常文件跳过，且 log.txt 不含原始 Traceback
        out_aes = self.tmp_root / "out_aes"
        res = merge_pdfs([aes128_owner, aes256_owner, aes256_user, broken_pdf, empty_pdf], out_aes, None)
        self.assertEqual(res["ok"], 2)
        self.assertEqual(res["total_pages"], 5)
        self.assertEqual(len(res["failed"]), 3)
        log_text = (out_aes / "log.txt").read_text(encoding="utf-8")
        self.assertNotIn("Traceback (most recent call last):", log_text)

        # P2-2：Windows 保留名应单独提示“Windows 系统保留名”而非“非法字符”
        rn_dir = self.tmp_root / "reserved_msg"
        rn_dir.mkdir()
        f = rn_dir / "sample.txt"
        f.write_text("x", encoding="utf-8")
        conflicts_res = find_rename_conflicts([(str(f), "CON.txt")], in_place=False)
        self.assertIn(0, conflicts_res)
        self.assertIn("系统保留名", conflicts_res[0])
        self.assertNotIn("非法字符", conflicts_res[0])

        conflicts_char = find_rename_conflicts([(str(f), "bad*name.txt")], in_place=False)
        self.assertIn(0, conflicts_char)
        self.assertIn("非法字符", conflicts_char[0])

    # 回归测试：P3-1 图片头预检、P3-2 体积增大统计、P3-3 超长拆分键哈希防撞名与告警、P3-5 版本资源生成
    def test_p3_image_precheck_increased_stats_long_split_keys_and_version_info(self) -> None:
        # 1. P3-1 损坏图/超宽图轻量预检
        bad_img = self.tmp_root / "bad_header.jpg"
        bad_img.write_bytes(b"broken")
        self.assertIsNotNone(inspect_image_limits(bad_img))

        good_img = self.tmp_root / "tiny.png"
        Image.new("RGB", (64, 64), (10, 20, 30)).save(good_img, format="PNG")
        self.assertIsNone(inspect_image_limits(good_img))

        # 2. P3-2 小纯色 PNG 转高质量 JPG 体积增大时，返回 increased_count / increased_bytes
        res_inc = resize_images([good_img], "compress_only", 95, self.tmp_root / "out_inc", None)
        self.assertEqual(res_inc["ok"], 1)
        self.assertGreaterEqual(res_inc["increased_count"], 1)
        self.assertGreater(res_inc["increased_bytes"], 0)

        # 3. P3-3 两个前 130 字符完全相同的超长拆分键：生成 2 个不撞名文件且日志记录截断告警
        long_prefix = "甲" * 130
        k1 = long_prefix + "_分支A"
        k2 = long_prefix + "_分支B"
        long_xlsx = self.tmp_root / "long_keys.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["键", "值"])
        ws.append([k1, 1])
        ws.append([k2, 2])
        wb.save(long_xlsx)
        wb.close()

        out_long = self.tmp_root / "out_long"
        res_long = split_excel(long_xlsx, None, "键", out_long, None)
        self.assertEqual(res_long["ok"], 2)
        out_names = [Path(p).name for p in res_long["output_files"]]
        self.assertEqual(len(set(out_names)), 2)
        self.assertFalse(any(n.endswith("_2.xlsx") for n in out_names))
        log_long = (out_long / "log.txt").read_text(encoding="utf-8")
        self.assertIn("拆分键值过长", log_long)

        # 4. P3-5 生成 Windows 版本资源文件，包含当前 __version__
        from docs.generate_version_info import generate_version_info
        from office_batch_toolkit import __version__

        ver_file = generate_version_info(self.tmp_root / "version_info.txt")
        ver_text = ver_file.read_text(encoding="utf-8")
        self.assertIn(f"StringStruct('ProductVersion', '{__version__}')", ver_text)

    # 回归测试：CSV 数值列保守推断（001/18位身份证/N/A留文本，100.50转数值且保分组键）、合并空表统计与超限累计明细
    def test_csv_numeric_inference_empty_merge_and_limit_message(self) -> None:
        # 1. CSV 拆分数值推断边界全覆盖
        csv_p = self.tmp_root / "csv_types.csv"
        csv_p.write_text(
            "分组,编码,前导零,长数字,混杂列,金额,件数\n"
            "100.50,123456,001,110101199001011234,10,100.50,3\n"
            "100.50,123457,002,110101199001011235,N/A,200.00,5\n",
            encoding="utf-8",
        )
        out_csv = self.tmp_root / "out_csv_types"
        res_split = split_excel(csv_p, None, "分组", out_csv, None)
        self.assertEqual(res_split["ok"], 1)
        # 分组键保留原始字符串 "100.50"，不会变成 "100.5"
        expected_file = out_csv / "csv_types_100.50.xlsx"
        self.assertTrue(expected_file.exists())

        wb_out = openpyxl.load_workbook(expected_file)
        ws_out = wb_out.active
        # 编码（表头含“编码”）、前导零（001）、长数字（18位）、混杂列（含 N/A）均应保留 str
        self.assertIsInstance(ws_out.cell(2, 2).value, str)
        self.assertEqual(ws_out.cell(2, 3).value, "001")
        self.assertIsInstance(ws_out.cell(2, 3).value, str)
        self.assertEqual(ws_out.cell(2, 4).value, "110101199001011234")
        self.assertIsInstance(ws_out.cell(2, 4).value, str)
        self.assertEqual(ws_out.cell(2, 5).value, "10")
        self.assertIsInstance(ws_out.cell(2, 5).value, str)
        # 金额 -> float，件数 -> int
        self.assertIsInstance(ws_out.cell(2, 6).value, float)
        self.assertAlmostEqual(ws_out.cell(2, 6).value, 100.5)
        self.assertIsInstance(ws_out.cell(2, 7).value, int)
        self.assertEqual(ws_out.cell(2, 7).value, 3)
        wb_out.close()

        log_csv = (out_csv / "log.txt").read_text(encoding="utf-8")
        self.assertIn("金额", log_csv)
        self.assertIn("件数", log_csv)

        # 2. 多表合并：含 1 个 0 行空表时 ok 仍计入，但 empty_files 明确记录
        f_data = self.tmp_root / "merge_data.csv"
        f_data.write_text("姓名,金额\n张三,100.50\n", encoding="utf-8")
        f_empty = self.tmp_root / "merge_empty.xlsx"
        wb_e = openpyxl.Workbook()
        wb_e.active.append(["姓名", "金额"])
        wb_e.save(f_empty)
        wb_e.close()

        out_m = self.tmp_root / "out_merge_empty"
        res_m = merge_excels([f_data, f_empty], out_m, False, None)
        self.assertEqual(res_m["ok"], 2)
        self.assertEqual(res_m["total_rows"], 1)
        self.assertEqual(res_m["empty_files"], ["merge_empty.xlsx"])
        self.assertIn("0 行数据", (out_m / "log.txt").read_text(encoding="utf-8"))

        # 3. 合并超限报错应写清“已累计 / 本文件 / 合计”
        f_big1 = self.tmp_root / "big1.csv"
        f_big2 = self.tmp_root / "big2.csv"
        f_big1.write_text("A\n1\n2\n3\n", encoding="utf-8")
        f_big2.write_text("A\n4\n5\n", encoding="utf-8")
        with patch("office_batch_toolkit.excel_tools.MAX_MERGE_ROWS", 4):
            res_lim = merge_excels([f_big1, f_big2], self.tmp_root / "out_lim", False, None)
        self.assertEqual(res_lim["ok"], 0)
        msg = res_lim["failed"][0][1]
        self.assertIn("已累计 3 行", msg)
        self.assertIn("本文件 2 行", msg)
        self.assertIn("合计 5 行", msg)

    # 回归测试：流式 write_only 合并的样式、冻结窗格、来源列、CSV 数值类型、取消不落盘与 xlsx 超限
    def test_streaming_merge_styles_cancel_and_xlsx_overflow(self) -> None:
        x1 = self.tmp_root / "s1.xlsx"
        wb = openpyxl.Workbook()
        wb.active.append(["姓名", "金额"])
        wb.active.append(["张三", 100])
        wb.active.append(["李四", 200])
        wb.save(x1)
        wb.close()

        c2 = self.tmp_root / "s2.csv"
        c2.write_text("金额,姓名\n300.50,王五\n400.00,赵六\n", encoding="utf-8")

        out_ok = self.tmp_root / "out_stream_ok"
        res = merge_excels([x1, c2], out_ok, True, None)
        self.assertEqual(res["ok"], 2)
        self.assertEqual(res["total_rows"], 4)
        wb_r = openpyxl.load_workbook(res["output_file"])
        ws_r = wb_r.active
        self.assertEqual(ws_r.freeze_panes, "A2")
        self.assertTrue(ws_r.cell(1, 1).font.bold)
        self.assertEqual([ws_r.cell(1, c).value for c in range(1, 4)], ["姓名", "金额", "来源文件"])
        self.assertEqual(ws_r.cell(4, 1).value, "王五")
        self.assertIsInstance(ws_r.cell(4, 2).value, float)
        self.assertAlmostEqual(ws_r.cell(4, 2).value, 300.5)
        self.assertEqual(ws_r.cell(4, 3).value, "s2.csv")
        wb_r.close()

        # 中途取消不应在目标目录留下任何合并结果 .xlsx
        out_cancel = self.tmp_root / "out_stream_cancel"
        ev = threading.Event()
        ev.set()
        res_c = merge_excels([x1, c2], out_cancel, True, None, cancel_event=ev)
        self.assertTrue(res_c["cancelled"])
        self.assertEqual(res_c["ok"], 0)
        self.assertEqual(list(out_cancel.glob("*.xlsx")), [])

        # xlsx 流式超限应准确汇报已累计 / 本文件 / 合计
        x2 = self.tmp_root / "s3.xlsx"
        wb2 = openpyxl.Workbook()
        wb2.active.append(["姓名", "金额"])
        wb2.active.append(["A", 1])
        wb2.active.append(["B", 2])
        wb2.active.append(["C", 3])
        wb2.save(x2)
        wb2.close()
        with patch("office_batch_toolkit.excel_tools.MAX_MERGE_ROWS", 4):
            res_ov = merge_excels([x1, x2], self.tmp_root / "out_stream_ov", False, None)
        self.assertEqual(res_ov["ok"], 0)
        ov_msg = res_ov["failed"][0][1]
        self.assertIn("已累计 2 行", ov_msg)
        self.assertIn("本文件 3 行", ov_msg)
        self.assertIn("合计 5 行", ov_msg)


if __name__ == "__main__":
    unittest.main()
