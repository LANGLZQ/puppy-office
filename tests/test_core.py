import os
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
os.environ.setdefault("PUPPY_OFFICE_HOME", tempfile.mkdtemp())

from officecore import core  # noqa: E402

try:
    import pypdf  # noqa: F401
    HAS_PYPDF = True
except ImportError:
    HAS_PYPDF = False
try:
    import PIL  # noqa: F401
    HAS_PIL = True
except ImportError:
    HAS_PIL = False
HAS_FITZ = core._import_pymupdf() is not None


class TestPages(unittest.TestCase):
    def test_parse(self):
        self.assertEqual(core.parse_pages("1,3,5-7", 10), [0, 2, 4, 5, 6])
        self.assertEqual(core.parse_pages("", 3), [0, 1, 2])
        self.assertEqual(core.parse_pages("2,2,1", 5), [1, 0])

    def test_parse_bad(self):
        with self.assertRaises(core.OfficeError):
            core.parse_pages("99", 10)
        with self.assertRaises(core.OfficeError):
            core.parse_pages("abc", 10)


class TestDoc(unittest.TestCase):
    def test_stats_and_replace(self):
        s = core.text_stats("你好 world\n第二行")
        self.assertEqual(s["lines"], 2)
        self.assertGreaterEqual(s["words"], 4)
        text, n = core.find_replace("aaa", "a", "b")
        self.assertEqual((text, n), ("bbb", 3))

    def test_md_html(self):
        html = core.md_to_html("# 标题\n\n**粗** 和 [链接](https://example.com)\n\n- 一\n- 二\n")
        self.assertIn('<h1 id="标题">标题</h1>', html)  # v1.3 标题带目录锚点
        self.assertIn("<strong>粗</strong>", html)
        self.assertIn('href="https://example.com"', html)
        self.assertIn("<li>一</li>", html)
        # XSS 转义
        self.assertNotIn("<script>", core.md_to_html("<script>alert(1)</script>"))

    def test_docx_roundtrip(self):
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / "a.docx"
            core.text_to_docx("# 标题一\n正文一行\n## 小节\n内容", out)
            text = core.docx_to_text(out)
            self.assertIn("标题一", text)
            self.assertIn("正文一行", text)
            md = core.docx_to_text(out, markdown=True)
            self.assertIn("# 标题一", md)
            self.assertIn("## 小节", md)

    def test_docx_bad(self):
        with tempfile.TemporaryDirectory() as d:
            bad = Path(d) / "bad.docx"
            bad.write_bytes(b"not zip")
            with self.assertRaises(core.OfficeError):
                core.docx_to_text(bad)


class TestTable(unittest.TestCase):
    def test_csv_xlsx_roundtrip_and_stats(self):
        with tempfile.TemporaryDirectory() as d:
            rows = [["名字", "分数"], ["小明", "90"], ["小红", "80"]]
            csv_path = Path(d) / "a.csv"
            core.write_csv_rows(rows, csv_path)
            self.assertEqual(core.read_csv_rows(csv_path), rows)
            xlsx = Path(d) / "a.xlsx"
            core.rows_to_xlsx(rows, xlsx)
            back = core.xlsx_to_rows(xlsx)
            self.assertEqual(back[0], ["名字", "分数"])
            self.assertEqual(back[1][0], "小明")
            self.assertEqual(float(back[1][1]), 90)
            stats = core.table_stats(rows)
            self.assertEqual(stats[1]["sum"], 170)
            self.assertEqual(stats[1]["average"], 85)
            self.assertEqual(stats[1]["max"], 90)


class TestPptx(unittest.TestCase):
    def test_outline(self):
        # 用 python-pptx 造文件；没有则跳过（解析本身是标准库）
        try:
            import pptx
        except ImportError:
            self.skipTest("需要 python-pptx 造测试文件")
        with tempfile.TemporaryDirectory() as d:
            prs = pptx.Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = "第一页标题"
            slide.placeholders[1].text = "要点一"
            out = Path(d) / "a.pptx"
            prs.save(str(out))
            outline = core.pptx_outline(out)
            self.assertEqual(len(outline), 1)
            self.assertIn("第一页标题", outline[0]["texts"])
            self.assertIn("第一页标题", core.outline_to_md(outline))


@unittest.skipUnless(HAS_PIL, "需要 Pillow")
class TestImagesPdf(unittest.TestCase):
    def test_images_to_pdf_and_text_pdf(self):
        from PIL import Image
        with tempfile.TemporaryDirectory() as d:
            img = Path(d) / "a.png"
            Image.new("RGB", (200, 100), "red").save(img)
            pdf = core.images_to_pdf([img], Path(d) / "a.pdf")
            self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))
            pdf2 = core.text_to_pdf("你好小狗办公\n第二行", Path(d) / "b.pdf")
            self.assertTrue(pdf2.read_bytes().startswith(b"%PDF"))


@unittest.skipUnless(HAS_PYPDF and HAS_PIL, "需要 pypdf+Pillow")
class TestPdf(unittest.TestCase):
    def _make(self, d, name, text):
        return core.text_to_pdf(text, Path(d) / name)

    def test_pdf_toolbox(self):
        with tempfile.TemporaryDirectory() as d:
            a = self._make(d, "a.pdf", "第一份")
            b = self._make(d, "b.pdf", "第二份")
            merged = core.pdf_merge([a, b], Path(d) / "m.pdf")
            self.assertEqual(core.pdf_info(merged)["pages"], 2)
            ext = core.pdf_extract(merged, "2", Path(d) / "e.pdf")
            self.assertEqual(core.pdf_info(ext)["pages"], 1)
            parts = core.pdf_split(merged, Path(d) / "parts")
            self.assertEqual(len(parts), 2)
            rot = core.pdf_rotate(merged, 90, "1", Path(d) / "r.pdf")
            self.assertEqual(core.pdf_info(rot)["pages"], 2)
            with self.assertRaises(core.OfficeError):
                core.pdf_rotate(merged, 45)
            comp = core.pdf_compress(merged, Path(d) / "c.pdf")
            self.assertTrue(Path(comp["out"]).exists())
            wm = core.pdf_watermark(merged, text="DRAFT", out=Path(d) / "w.pdf")
            self.assertEqual(core.pdf_info(wm)["pages"], 2)
            with self.assertRaises(core.OfficeError):
                core.pdf_watermark(merged, text="中文水印", out=Path(d) / "w2.pdf")
            enc = core.pdf_encrypt(merged, "1234", Path(d) / "enc.pdf")
            self.assertTrue(core.pdf_info(enc, "1234")["encrypted"])
            with self.assertRaises(core.OfficeError):
                core.pdf_info(enc, "wrong")
            dec = core.pdf_decrypt(enc, "1234", Path(d) / "dec.pdf")
            self.assertFalse(core.pdf_info(dec)["encrypted"])
            self.assertEqual(core.pdf_info(dec)["pages"], 2)
            reordered = core.pdf_reorder(merged, "2,1", Path(d) / "re.pdf")
            self.assertEqual(core.pdf_info(reordered)["pages"], 2)
            deleted = core.pdf_delete_pages(merged, "1", Path(d) / "del.pdf")
            self.assertEqual(core.pdf_info(deleted)["pages"], 1)
            with self.assertRaises(core.OfficeError):
                core.pdf_delete_pages(merged, "1-2", Path(d) / "del2.pdf")
            numbered = core.pdf_add_page_numbers(merged, Path(d) / "num.pdf")
            self.assertEqual(core.pdf_info(numbered)["pages"], 2)
            cleaned = core.pdf_clean_metadata(merged, Path(d) / "clean.pdf")
            self.assertFalse(core.pdf_info(cleaned)["title"])


class TestConvertRecent(unittest.TestCase):
    def test_convert_and_batch(self):
        with tempfile.TemporaryDirectory() as d:
            src = Path(d) / "a.md"
            src.write_text("# 你好\n内容", encoding="utf-8")
            html = core.convert_file(src, Path(d) / "a.html")
            self.assertIn("你好", html.read_text(encoding="utf-8"))
            docx = core.convert_file(src, Path(d) / "a.docx")
            self.assertIn("你好", core.docx_to_text(docx))
            with self.assertRaises(core.OfficeError):
                core.convert_file(src, Path(d) / "a.xyz")
            results = core.batch_convert([src, Path(d) / "不存在.md"], ".html", Path(d) / "out")
            self.assertTrue(results[0]["ok"])
            self.assertFalse(results[1]["ok"])
            self.assertIn(str(src.resolve()), core.recent_list())


def _text_pdf(path, text="Hello puppy office contract total 100"):
    content = f"BT /F1 14 Tf 1 0 0 1 72 720 Tm ({text}) Tj ET".encode()
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R "
            b"/Resources << /Font << /F1 5 0 R >> >> >>",
            b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    Path(path).write_bytes(core._assemble_pdf(objs))
    return Path(path)


@unittest.skipUnless(HAS_PYPDF and HAS_PIL, "需要 pypdf+Pillow")
class TestAnnotateSign(unittest.TestCase):
    def test_annotate_list_export_remove(self):
        with tempfile.TemporaryDirectory() as d:
            src = _text_pdf(Path(d) / "a.pdf")
            out = core.pdf_annotate(src, "note", text="这里要改一下", author="小狗",
                                    out=Path(d) / "n.pdf")
            out = core.pdf_annotate(out, "highlight", rect="72,714,300,732",
                                    text="重点", out=Path(d) / "h.pdf")
            out = core.pdf_annotate(out, "underline", rect=(72, 690, 300, 708),
                                    color="blue", out=Path(d) / "u.pdf")
            out = core.pdf_annotate(out, "box", rect="60,680,320,740", color="red",
                                    out=Path(d) / "b.pdf")
            items = core.pdf_list_annotations(out)
            self.assertEqual([i["subtype"] for i in items],
                             ["/Text", "/Highlight", "/Underline", "/Square"])
            self.assertEqual(items[0]["contents"], "这里要改一下")
            self.assertEqual(items[0]["author"], "小狗")
            md = core.pdf_export_annotations(out, "md")
            self.assertIn("共 4 条", md)
            self.assertIn("这里要改一下", md)
            self.assertIn("/Highlight", core.pdf_export_annotations(out, "json"))
            r = core.pdf_remove_annotations(out, kinds=["highlight"], out=Path(d) / "r1.pdf")
            self.assertEqual(r["removed"], 1)
            self.assertEqual(len(core.pdf_list_annotations(r["out"])), 3)
            r = core.pdf_remove_annotations(out, out=Path(d) / "r2.pdf")
            self.assertEqual(r["removed"], 4)
            self.assertEqual(core.pdf_list_annotations(r["out"]), [])
            with self.assertRaises(core.OfficeError):
                core.pdf_annotate(src, "note", text="")  # 便签没内容
            with self.assertRaises(core.OfficeError):
                core.pdf_annotate(src, "highlight", rect="0,0,9999,10")  # 超页面
            with self.assertRaises(core.OfficeError):
                core.pdf_annotate(src, "不存在的类型")
            with self.assertRaises(core.OfficeError):
                core.pdf_annotate(src, "freetext", text="中文文本框")  # 诚实限制
            ft = core.pdf_annotate(src, "freetext", text="Approved", out=Path(d) / "ft.pdf")
            self.assertEqual(core.pdf_list_annotations(ft)[0]["contents"], "Approved")

    @unittest.skipUnless(HAS_FITZ, "需要 PyMuPDF")
    def test_markup_text_by_keyword(self):
        with tempfile.TemporaryDirectory() as d:
            src = _text_pdf(Path(d) / "a.pdf", "contract contract other")
            r = core.pdf_markup_text(src, "contract", out=Path(d) / "m.pdf")
            self.assertEqual(r["hits"], 2)
            self.assertEqual(r["pages"], [1])
            self.assertEqual(len(core.pdf_list_annotations(r["out"])), 2)
            r = core.pdf_markup_text(src, "不存在的词", out=Path(d) / "m2.pdf")
            self.assertEqual(r["hits"], 0)

    def test_stamp_image_and_handwriting(self):
        from PIL import Image, ImageDraw
        with tempfile.TemporaryDirectory() as d:
            src = core.pdf_merge([_text_pdf(Path(d) / "a.pdf"), _text_pdf(Path(d) / "b.pdf")],
                                 Path(d) / "two.pdf")
            # 白纸拍照式签名：白底红字
            sig = Path(d) / "sig.jpg"
            im = Image.new("RGB", (400, 160), "white")
            ImageDraw.Draw(im).line([(20, 120), (150, 40), (280, 110), (380, 60)],
                                    fill=(200, 0, 0), width=6)
            im.save(sig)
            r = core.pdf_stamp_image(src, sig, remove_white=True, out=Path(d) / "s.pdf")
            self.assertEqual(r["pages"], [2])  # 默认最后一页
            self.assertIn("contract", core.pdf_extract_text(r["out"]))  # 原文仍在
            r = core.pdf_stamp_image(src, sig, pages_spec="all", position="top-left",
                                     width=120, out=Path(d) / "s2.pdf")
            self.assertEqual(r["pages"], [1, 2])
            with self.assertRaises(core.OfficeError):
                core.pdf_stamp_image(src, sig, width=9999, out=Path(d) / "s3.pdf")
            with self.assertRaises(core.OfficeError):
                core.pdf_stamp_image(src, Path(d) / "没有.png", out=Path(d) / "s4.pdf")
            # 手写笔迹 -> 透明 PNG -> 盖章
            png = core.strokes_to_png([[(10, 100), (80, 30), (160, 90)], [(200, 60), (300, 60)]],
                                      Path(d) / "hand.png")
            self.assertEqual(Image.open(png).mode, "RGBA")
            r = core.pdf_stamp_image(src, png, pages_spec="1", x=350, y=80, width=180,
                                     out=Path(d) / "s5.pdf")
            self.assertEqual(r["pages"], [1])
            with self.assertRaises(core.OfficeError):
                core.strokes_to_png([], Path(d) / "empty.png")


class TestFormula(unittest.TestCase):
    ROWS = [["姓名", "区域", "销售额", "数量"],
            ["小明", "华东", "100", "2"], ["小红", "华北", "200", "3"],
            ["小刚", "华东", "50", "1"]]

    def ev(self, f):
        return core.evaluate_formula(f, self.ROWS)

    def test_arithmetic_and_refs(self):
        self.assertEqual(self.ev("=1+2*3"), 7)
        self.assertEqual(self.ev("=(1+2)*3"), 9)
        self.assertEqual(self.ev("=C2/D2"), 50)
        self.assertEqual(self.ev("=SUM(C2:C4)"), 350)
        self.assertEqual(self.ev("=SUM(C:C)"), 350)  # 整列（表头文本被忽略）
        self.assertEqual(self.ev("=AVERAGE(C2:C4)"), 350 / 3)
        self.assertEqual(self.ev("=MAX(C2:C4)-MIN(C2:C4)"), 150)
        self.assertEqual(self.ev("=COUNT(C2:C4)"), 3)
        self.assertEqual(self.ev("=COUNTA(A2:A4)"), 3)
        self.assertEqual(self.ev("=50%*200"), 100)
        self.assertEqual(self.ev('="共"&SUM(C2:C4)&"元"'), "共350元")
        self.assertEqual(self.ev("=ROUND(2.567,2)"), 2.57)
        self.assertEqual(self.ev("=ROUND(2.5,0)"), 3)  # Excel 四舍五入远离零

    def test_condition_and_lookup(self):
        self.assertEqual(self.ev('=SUMIF(B2:B4,"华东",C2:C4)'), 150)
        self.assertEqual(self.ev('=COUNTIF(C2:C4,">=100")'), 2)
        self.assertEqual(self.ev('=COUNTIF(A2:A4,"小*")'), 3)
        self.assertEqual(self.ev('=SUMIFS(C2:C4,B2:B4,"华东",C2:C4,">60")'), 100)
        self.assertEqual(self.ev('=COUNTIFS(B2:B4,"华东",C2:C4,">=50")'), 2)
        self.assertEqual(self.ev('=AVERAGEIF(B2:B4,"华东",C2:C4)'), 75)
        self.assertEqual(self.ev('=IF(C2>=100,"达标","未达标")'), "达标")
        self.assertEqual(self.ev('=IF(AND(C2>0,D2>0),"ok","no")'), "ok")
        self.assertEqual(self.ev('=VLOOKUP("小红",A2:C4,3,FALSE)'), 200)
        self.assertEqual(self.ev('=XLOOKUP("小刚",A2:A4,C2:C4,"没找到")'), 50)
        self.assertEqual(self.ev('=XLOOKUP("没人",A2:A4,C2:C4,"没找到")'), "没找到")
        self.assertEqual(self.ev('=INDEX(C2:C4,MATCH("小红",A2:A4,0))'), 200)
        self.assertEqual(self.ev('=TEXTJOIN("-",TRUE,A2:A4)'), "小明-小红-小刚")
        self.assertEqual(self.ev('=LEFT(A2,1)&RIGHT(A2,1)'), "小明")
        self.assertEqual(self.ev('=SUMPRODUCT(C2:C4,D2:D4)'), 850)

    def test_errors_and_circular(self):
        self.assertEqual(self.ev("=1/0"), "#DIV/0!")
        self.assertEqual(self.ev('=IFERROR(1/0,"-")'), "-")
        self.assertEqual(self.ev('=VLOOKUP("没人",A2:C4,3,FALSE)'), "#N/A")
        self.assertEqual(self.ev("=NOSUCHFN(1)"), "#NAME?")
        self.assertEqual(self.ev('="abc"+1'), "#VALUE!")
        self.assertEqual(self.ev("=AVERAGE(E2:E4)"), "#DIV/0!")
        with self.assertRaises(core.OfficeError):
            self.ev("=SUM(C2:C4")  # 括号没闭合
        with self.assertRaises(core.OfficeError):
            self.ev("=Sheet2!A1")  # 跨表不支持，明说
        circ = [["a", "b"], ["1", "=B2+1"]]
        self.assertEqual(core.evaluate_table(circ)[1][1], "#CIRC!")
        report = core.table_formula_report(circ)
        self.assertEqual(report["errors"], {"B2": "#CIRC!"})

    def test_table_evaluate_and_xlsx_formula_roundtrip(self):
        rows = [["名称", "单价", "数量", "金额"],
                ["苹果", "5", "3", "=B2*C2"], ["香蕉", "4", "2", "=B3*C3"],
                ["合计", "", "", "=SUM(D2:D3)"],
                ["评级", "", "", '=IF(D4>=20,"好","一般")']]
        shown = core.evaluate_table(rows)
        self.assertEqual(shown[1][3], "15")
        self.assertEqual(shown[3][3], "23")
        self.assertEqual(shown[4][3], "好")
        with tempfile.TemporaryDirectory() as d:
            xlsx = core.rows_to_xlsx(rows, Path(d) / "f.xlsx")
            # 公式文本和缓存值都在：WPS 打开有数、改输入能重算
            self.assertEqual(core.xlsx_to_rows(xlsx, formulas=True)[1][3], "=B2*C2")
            self.assertEqual(core.xlsx_to_rows(xlsx)[1][3], "15")
            self.assertEqual(core.xlsx_computed_rows(xlsx)[3][3], "23")
            csv_out = core.convert_file(xlsx, Path(d) / "f.csv")
            self.assertIn("23", csv_out.read_text(encoding="utf-8-sig"))


@unittest.skipUnless(HAS_PIL, "需要 Pillow")
class TestChartGroup(unittest.TestCase):
    ROWS = [["区域", "销售额", "利润"],
            ["华东", "100", "20"], ["华北", "200", "50"],
            ["华东", "50", "10"], ["西部", "80", "-5"]]

    def test_group_sort_filter(self):
        grouped = core.group_summary(self.ROWS, "区域", "销售额", "sum")
        self.assertEqual(grouped[0], ["区域", "销售额合计", "行数"])
        self.assertIn(["华东", "150", "2"], grouped)
        self.assertEqual(grouped[-1], ["总计", "430", "4"])
        counted = core.group_summary(self.ROWS, "区域", agg="count")
        self.assertIn(["华东", "2", "2"], counted)
        sorted_rows = core.sort_rows(self.ROWS, "销售额", descending=True)
        self.assertEqual(sorted_rows[1][0], "华北")
        self.assertEqual(sorted_rows[-1][1], "50")
        filtered = core.filter_rows(self.ROWS, "销售额", ">=", "100")
        self.assertEqual(len(filtered), 3)  # 表头+2行
        filtered = core.filter_rows(self.ROWS, "区域", "contains", "华")
        self.assertEqual(len(filtered), 4)
        with self.assertRaises(core.OfficeError):
            core.group_summary(self.ROWS, "不存在的列", "销售额")
        with self.assertRaises(core.OfficeError):
            core.filter_rows(self.ROWS, "区域", "~~", "华")

    def test_chart_png_all_kinds(self):
        with tempfile.TemporaryDirectory() as d:
            for kind in ("bar", "hbar", "line", "pie"):
                out = core.chart_to_png(
                    self.ROWS, kind=kind, label_col="区域",
                    value_cols="销售额" if kind == "pie" else "销售额，利润",
                    title="区域销售", out=Path(d) / f"{kind}.png")
                data = out.read_bytes()
                self.assertTrue(data.startswith(b"\x89PNG"), kind)
                self.assertGreater(len(data), 5000, kind)
            with self.assertRaises(core.OfficeError):
                core.chart_to_png(self.ROWS, kind="pie", label_col="区域",
                                  value_cols="利润", out=Path(d) / "bad.png")  # 负数饼图
            with self.assertRaises(core.OfficeError):
                core.chart_to_png(self.ROWS, kind="radar", out=Path(d) / "bad2.png")

    def test_chart_xlsx_native(self):
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            self.skipTest("需要 openpyxl")
        import zipfile
        with tempfile.TemporaryDirectory() as d:
            out = core.rows_to_xlsx_with_chart(
                self.ROWS, Path(d) / "c.xlsx", kind="bar",
                label_col="区域", value_cols="销售额，利润", title="区域销售")
            names = zipfile.ZipFile(out).namelist()
            self.assertTrue(any("charts/chart" in n for n in names), names)
            self.assertEqual(core.xlsx_to_rows(out)[1][0], "华东")


class TestRichDocV13(unittest.TestCase):
    MD = ("# 季度报告\n\n[TOC]\n\n## 概览\n这是**重点**和*斜体*、~~删除~~、"
          "`code`、[链接](https://example.com)。\n\n- 要点一\n  - 子要点\n"
          "- [x] 已完成\n\n1. 第一步\n2. 第二步\n\n> 引用一句\n\n"
          "| 区域 | 销售额 |\n| --- | ---: |\n| 华东 | 100 |\n")

    def test_rich_docx_roundtrip(self):
        import zipfile
        with tempfile.TemporaryDirectory() as d:
            out = core.md_to_docx(self.MD, Path(d) / "r.docx", author="小狗")
            names = zipfile.ZipFile(out).namelist()
            for part in ("word/styles.xml", "word/numbering.xml",
                         "word/footer1.xml", "docProps/core.xml"):
                self.assertIn(part, names)
            md = core.docx_to_text(out, markdown=True)
            self.assertIn("# 季度报告", md)
            self.assertIn("## 概览", md)
            self.assertIn("**重点**", md)
            self.assertIn("- 要点一", md)
            self.assertIn("| 区域 | 销售额 |", md)
            self.assertIn("| 华东 | 100 |", md)
            # 超链接关系在 document.xml.rels
            rels = zipfile.ZipFile(out).read(
                "word/_rels/document.xml.rels").decode()
            self.assertIn("https://example.com", rels)

    def test_html_table_task_toc(self):
        html = core.md_to_html(self.MD)
        self.assertIn("<table>", html)
        self.assertIn('type="checkbox" disabled checked', html)
        self.assertIn('class="toc"', html)
        self.assertIn("<del>删除</del>", html)
        self.assertEqual([e["text"] for e in core.doc_toc(self.MD)],
                         ["季度报告", "概览"])

    def test_templates_and_mail_merge(self):
        names = [t["name"] for t in core.template_list()]
        self.assertIn("周报", names)
        self.assertIn("会议纪要", names)
        text = core.template_render("通知", {"事项": "放假", "截止日期": "周五"})
        self.assertIn("关于放假的通知", text)
        self.assertIn("{{联系人}}", text)  # 没填的保留
        with self.assertRaises(core.OfficeError):
            core.template_render("不存在的模板")
        with tempfile.TemporaryDirectory() as d:
            tpl = Path(d) / "tpl.md"
            tpl.write_text("# 通知\n\n{{姓名}} 同学，你的成绩是 {{成绩}} 分。\n",
                           encoding="utf-8")
            csv_path = Path(d) / "data.csv"
            core.write_csv_rows([["姓名", "成绩"], ["小明", "90"], ["小红", "85"]],
                                csv_path)
            results = core.mail_merge_files(tpl, csv_path, Path(d) / "out")
            self.assertEqual(len(results), 2)
            self.assertTrue(all(r["ok"] for r in results))
            self.assertIn("小明", core.docx_to_text(results[0]["out"]))
            self.assertIn("90", core.docx_to_text(results[0]["out"]))

    def test_doc_lint(self):
        issues = core.doc_lint("# 标题\n\n### 跳级\n\nTODO 待填\n重复\n重复\n")
        kinds = [i["kind"] for i in issues]
        self.assertIn("标题跳级", kinds)
        self.assertIn("待填占位", kinds)
        self.assertIn("连续重复行", kinds)
        self.assertEqual(core.doc_lint("# 标题\n\n## 小节\n\n正文。\n"), [])


@unittest.skipUnless(HAS_PYPDF and HAS_FITZ, "需要 pypdf+PyMuPDF")
class TestFormRedactV13(unittest.TestCase):
    def test_form_create_fill_flatten(self):
        with tempfile.TemporaryDirectory() as d:
            form = core.pdf_create_form(Path(d) / "f.pdf", [
                {"name": "name", "label": "姓名", "type": "text"},
                {"name": "agree", "label": "同意", "type": "checkbox"},
                {"name": "city", "label": "城市", "type": "combobox",
                 "options": ["北京", "上海"]},
            ], title="报名表")
            fields = {f["name"]: f for f in core.pdf_form_fields(form)}
            self.assertEqual(fields["city"]["options"], ["北京", "上海"])
            r = core.pdf_fill_form(form, {"name": "张三", "agree": True,
                                          "city": "上海"},
                                   out=Path(d) / "filled.pdf")
            values = {f["name"]: f["value"]
                      for f in core.pdf_form_fields(r["out"])}
            self.assertEqual(values["name"], "张三")
            self.assertEqual(values["city"], "上海")
            flat = core.pdf_fill_form(form, {"name": "张三", "agree": True,
                                             "city": "上海"},
                                      out=Path(d) / "flat.pdf", flatten=True)
            self.assertEqual(flat["fields_left"], 0)
            text = core.pdf_extract_text(flat["out"])
            self.assertIn("张三", text)   # 中文拍平不乱码
            self.assertIn("上海", text)
            with self.assertRaises(core.OfficeError):
                core.pdf_fill_form(form, {"不存在": "x"})
            with self.assertRaises(core.OfficeError):
                core.pdf_create_form(Path(d) / "x.pdf",
                                     [{"name": "a", "type": "combobox"}])

    def test_redact_true_removal(self):
        fitz = core._import_pymupdf()
        with tempfile.TemporaryDirectory() as d:
            doc = fitz.open()
            page = doc.new_page()
            page.insert_text((72, 100), "phone 13800001111 public", fontsize=14)
            src = Path(d) / "s.pdf"
            doc.save(str(src)); doc.close()
            r = core.pdf_redact_text(src, ["13800001111"], out=Path(d) / "r.pdf")
            self.assertEqual(r["hits"], 1)
            self.assertEqual(r["remaining"], [])
            self.assertNotIn("13800001111", core.pdf_extract_text(r["out"]))
            self.assertIn("public", core.pdf_extract_text(r["out"]))


class TestOcrV13(unittest.TestCase):
    def test_ocr_status_and_missing_engine(self):
        st = core.ocr_status()
        self.assertIn("languages", st)
        if not st["tesseract"]:
            with self.assertRaises(core.OfficeError) as ctx:
                core.image_ocr("whatever.png")
            self.assertIn("Tesseract", str(ctx.exception))

    @unittest.skipUnless(HAS_FITZ and HAS_PYPDF and __import__("os").name!="nt", "需要 PyMuPDF+pypdf，假引擎脚本仅POSIX")
    def test_pdf_ocr_pipeline_with_stub_engine(self):
        # 用假 tesseract 验证管线（渲染->识别->加文字层->合并），
        # 不冒充真实识别率；真引擎缺失时 ocr_status 会如实报告
        import stat
        fitz = core._import_pymupdf()
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            # 扫描件：只有图片、没有文字层
            from PIL import Image, ImageDraw
            img = Image.new("RGB", (600, 200), "white")
            ImageDraw.Draw(img).text((20, 80), "SCAN PAGE", fill="black")
            img.save(d / "scan.png")
            src = core.images_to_pdf([d / "scan.png"], d / "scan.pdf")
            stub = d / "tesseract"
            stub.write_text(
                "#!/usr/bin/env python3\n"
                "import sys\n"
                "args = sys.argv[1:]\n"
                "if '--version' in args:\n"
                "    print('tesseract 5.0-stub'); raise SystemExit(0)\n"
                "if '--list-langs' in args:\n"
                "    print('List of available languages (2):'); print('eng'); print('chi_sim'); raise SystemExit(0)\n"
                "base = args[1]\n"
                "if base == 'stdout':\n"
                "    print('stub ocr text'); raise SystemExit(0)\n"
                "content = b'BT /F1 14 Tf 1 0 0 1 72 720 Tm (stub ocr text) Tj ET'\n"
                "objs = [b'<< /Type /Catalog /Pages 2 0 R >>',"
                " b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',"
                " b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>',"
                " b'<< /Length ' + str(len(content)).encode() + b' >>\\nstream\\n' + content + b'\\nendstream',"
                " b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']\n"
                "out = [b'%PDF-1.4']; offsets = []\n"
                "for i, body in enumerate(objs, 1):\n"
                "    offsets.append(sum(len(x) + 1 for x in out))\n"
                "    out.append(str(i).encode() + b' 0 obj\\n' + body + b'\\nendobj')\n"
                "xref = sum(len(x) + 1 for x in out)\n"
                "out.append(b'xref\\n0 ' + str(len(objs) + 1).encode() + b'\\n0000000000 65535 f ')\n"
                "for off in offsets:\n"
                "    out.append(b'%010d 00000 n ' % off)\n"
                "out.append(b'trailer\\n<< /Size ' + str(len(objs) + 1).encode() + b' /Root 1 0 R >>\\nstartxref\\n' + str(xref).encode() + b'\\n%%EOF')\n"
                "open(base + '.pdf', 'wb').write(b'\\n'.join(out))\n"
                "open(base + '.txt', 'w').write('stub ocr text')\n",
                encoding="utf-8")
            stub.chmod(stub.stat().st_mode | stat.S_IEXEC)
            old_path = os.environ.get("PATH", "")
            os.environ["PATH"] = str(d) + os.pathsep + old_path
            try:
                self.assertTrue(core.ocr_status()["has_chinese"])
                r = core.pdf_ocr(src, out=d / "searchable.pdf")
            finally:
                os.environ["PATH"] = old_path
            self.assertEqual(r["ocr_pages"], [1])
            self.assertIn("stub ocr text", core.pdf_extract_text(r["out"]))


class TestTableV13(unittest.TestCase):
    ROWS = [["区域", "产品", "销售额"],
            ["华东", "A", "100"], ["华东", "B", "50"],
            ["华北", "A", "200"], ["华北", "B", ""],
            ["华东", "A", "100"]]

    def test_pivot_cross(self):
        pivot = core.pivot_table(self.ROWS, "区域", "产品", "销售额")
        self.assertEqual(pivot[0], ["区域 \\ 产品", "A", "B", "总计"])
        self.assertIn(["华东", "200", "50", "250"], pivot)
        self.assertEqual(pivot[-1], ["总计", "400", "50", "450"])
        avg = core.pivot_table(self.ROWS, "区域", "产品", "销售额", "average")
        # 总平均按原始值算：450/4=112.5，不是行平均的平均
        self.assertEqual(avg[-1][-1], "112.5")
        counted = core.pivot_table(self.ROWS, "区域", "产品", agg="count")
        self.assertIn(["华东", "2", "1", "3"], counted)

    def test_dedupe_clean_profile(self):
        self.assertEqual(len(core.dedupe_rows(self.ROWS)), 5)
        self.assertEqual(len(core.dedupe_rows(self.ROWS, "区域，产品")), 5)  # 表头+4组
        self.assertEqual(core.table_clean([[" a ", ""], ["1", ""], ["", ""]]),
                         [["a"], ["1"]])
        profile = {p["column"]: p for p in core.table_profile(self.ROWS)}
        self.assertEqual(profile["销售额"]["type"], "整数")
        self.assertEqual(profile["销售额"]["missing"], 1)
        self.assertEqual(profile["区域"]["unique"], 2)

    def test_styled_xlsx(self):
        try:
            import openpyxl
        except ImportError:
            self.skipTest("需要 openpyxl")
        with tempfile.TemporaryDirectory() as d:
            out = core.rows_to_xlsx_styled(self.ROWS, Path(d) / "s.xlsx")
            wb = openpyxl.load_workbook(str(out))
            ws = wb.active
            self.assertEqual(ws.freeze_panes, "A2")
            self.assertIsNotNone(ws.auto_filter.ref)
            self.assertTrue(ws["A1"].font.bold)


class TestPptxV13(unittest.TestCase):
    OUTLINE = ("# 汇报\n副标题\n\n## 进展\n- 完成一期\n  - 子项\n"
               "> 备注：强调时间\n\n## 计划\n- 三期\n")

    def test_create_and_edit(self):
        try:
            import pptx  # noqa: F401
        except ImportError:
            self.skipTest("需要 python-pptx")
        with tempfile.TemporaryDirectory() as d:
            deck = core.outline_to_pptx(self.OUTLINE, Path(d) / "deck.pptx",
                                        theme="dark")
            outline = core.pptx_outline(deck)
            self.assertEqual([s["title"] for s in outline],
                             ["汇报", "进展", "计划"])
            r = core.pptx_replace_text(deck, "一期", "首期",
                                       out=Path(d) / "d2.pptx")
            self.assertEqual(r["replaced"], 1)
            self.assertIn("完成首期",
                          core.pptx_outline(r["out"])[1]["texts"])
            # 重排后大纲按放映顺序读（旧版按文件名读是错的）
            r = core.pptx_reorder(deck, "3,1,2", out=Path(d) / "d3.pptx")
            self.assertEqual([s["title"] for s in core.pptx_outline(r["out"])],
                             ["计划", "汇报", "进展"])
            r = core.pptx_delete_slide(deck, "2", out=Path(d) / "d4.pptx")
            self.assertEqual(r["pages_left"], 2)
            with self.assertRaises(core.OfficeError):
                core.pptx_delete_slide(deck, "1-3")
            r = core.pptx_set_notes(deck, 2, "新备注", out=Path(d) / "d5.pptx")
            prs = pptx.Presentation(r["out"])
            notes = list(prs.slides)[1].notes_slide.placeholders[1].text
            self.assertEqual(notes, "新备注")
            with self.assertRaises(core.OfficeError):
                core.outline_to_pptx("# 只有标题", Path(d) / "x.pptx")
            with self.assertRaises(core.OfficeError):
                core.outline_to_pptx(self.OUTLINE, Path(d) / "x.pptx",
                                     theme="不存在")


class TestOdfV14(unittest.TestCase):
    def test_odt_roundtrip_and_package(self):
        import zipfile
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / "a.odt"
            core.md_to_odt("# 周报\n正文 **重点** 与 [链接](https://example.com)\n"
                           "- 要点一\n  - 子要点\n- [ ] 待办\n\n"
                           "| 项目 | 进度 |\n| --- | --- |\n| 甲 | 80% |\n", out,
                           title="周报")
            with zipfile.ZipFile(out) as zf:
                first = zf.infolist()[0]
                self.assertEqual(first.filename, "mimetype")
                self.assertEqual(first.compress_type, zipfile.ZIP_STORED)
                self.assertIn("META-INF/manifest.xml", zf.namelist())
            md = core.odt_to_text(out, markdown=True)
            self.assertIn("# 周报", md)
            self.assertIn("- 要点一", md)
            self.assertIn("  - 子要点", md)
            self.assertIn("| 甲 | 80% |", md)
            info = core.odf_info(out)
            self.assertEqual(info["title"], "周报")
            self.assertEqual(info["page_setup"]["width_mm"], 210.0)
            # docx <-> odt 往返
            docx = Path(d) / "a.docx"
            core.md_to_docx("# 标题\n正文一段\n", docx)
            odt2 = core.convert_file(docx, Path(d) / "b.odt")
            self.assertIn("正文一段", core.odt_to_text(odt2))
            back = core.convert_file(out, Path(d) / "back.docx")
            self.assertIn("周报", core.docx_to_text(back))

    def test_ods_roundtrip_formula_and_repeats(self):
        import zipfile
        with tempfile.TemporaryDirectory() as d:
            rows = [["名字", "分数"], ["小明", "90"], ["小红", "80"],
                    ["总分", "=SUM(B2:B3)"], ["及格", "=IF(B2>=60,\"是\",\"否\")"]]
            out = Path(d) / "a.ods"
            core.rows_to_ods(rows, out)
            self.assertEqual(core.ods_to_rows(out, formulas=True)[3][1], "=SUM(B2:B3)")
            computed = core.ods_computed_rows(out)
            self.assertEqual(computed[3][1], "170")
            self.assertEqual(computed[4][1], "是")
            # csv/xlsx/ods 互转
            csv_path = core.convert_file(out, Path(d) / "a.csv")
            self.assertIn("170", core.read_text_file(csv_path))
            xlsx = core.convert_file(out, Path(d) / "a.xlsx")
            self.assertEqual(core.xlsx_computed_rows(xlsx)[3][1], "170")
            ods2 = core.convert_file(xlsx, Path(d) / "b.ods")
            self.assertEqual(core.ods_computed_rows(ods2)[3][1], "170")
            # 手工造重复行/列 + 尾部百万空行（LibreOffice 写法）
            content = (
                '<?xml version="1.0"?>'
                '<office:document-content '
                'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
                'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
                '<office:body><office:spreadsheet><table:table table:name="S">'
                '<table:table-row>'
                '<table:table-cell office:value-type="string"><text:p>甲</text:p></table:table-cell>'
                '<table:table-cell table:number-columns-repeated="2"/>'
                '<table:table-cell office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell>'
                '<table:table-cell table:number-columns-repeated="16380"/>'
                '</table:table-row>'
                '<table:table-row table:number-rows-repeated="2">'
                '<table:table-cell office:value-type="string"><text:p>重复行</text:p></table:table-cell>'
                '</table:table-row>'
                '<table:table-row table:number-rows-repeated="1048576">'
                '<table:table-cell table:number-columns-repeated="16384"/>'
                '</table:table-row>'
                '</table:table></office:spreadsheet></office:body>'
                '</office:document-content>')
            manual = Path(d) / "manual.ods"
            with zipfile.ZipFile(manual, "w") as zf:
                zf.writestr(zipfile.ZipInfo("mimetype"),
                            "application/vnd.oasis.opendocument.spreadsheet",
                            compress_type=zipfile.ZIP_STORED)
                zf.writestr("content.xml", content)
            got = core.ods_to_rows(manual)
            self.assertEqual(got[0], ["甲", "", "", "5"])
            self.assertEqual(got[1:], [["重复行"], ["重复行"]])


class TestCompareReviewV14(unittest.TestCase):
    def test_compare_paragraphs_and_documents(self):
        r = core.compare_paragraphs(
            ["标题", "第一段内容", "要删的段", "结尾"],
            ["标题", "第一段改了内容", "结尾", "新增段"])
        s = r["summary"]
        self.assertEqual(s["unchanged"], 2)
        self.assertEqual(s["modified"], 1)
        self.assertEqual(s["deleted"], 1)
        self.assertEqual(s["added"], 1)
        mod = [c for c in r["changes"] if c["type"] == "modified"][0]
        self.assertTrue(mod["word_diff"])
        self.assertIn("修改", core.format_compare(r))
        with tempfile.TemporaryDirectory() as d:
            old = Path(d) / "old.docx"
            new = Path(d) / "new.odt"
            core.md_to_docx("第一段\n\n第二段\n", old)
            core.md_to_odt("第一段\n\n第二段改了\n\n第三段\n", new)
            r2 = core.compare_documents(old, new)
            self.assertEqual(r2["summary"]["added"], 1)
            self.assertEqual(r2["summary"]["modified"], 1)

    def _make_review_docx(self, path):
        import zipfile
        w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        document = (
            f'<?xml version="1.0"?><w:document xmlns:w="{w}"><w:body><w:p>'
            '<w:commentRangeStart w:id="0"/>'
            '<w:r><w:t>被批注的文字</w:t></w:r>'
            '<w:commentRangeEnd w:id="0"/>'
            '<w:r><w:commentReference w:id="0"/></w:r>'
            '<w:ins w:id="1" w:author="小明" w:date="2026-12-22T10:00:00Z">'
            '<w:r><w:t>新增句</w:t></w:r></w:ins>'
            '<w:del w:id="2" w:author="小红" w:date="2026-12-22T11:00:00Z">'
            '<w:r><w:delText>删掉句</w:delText></w:r></w:del>'
            '</w:p></w:body></w:document>')
        comments = (
            f'<?xml version="1.0"?><w:comments xmlns:w="{w}">'
            '<w:comment w:id="0" w:author="小明" w:date="2026-12-22T09:00:00Z">'
            '<w:p><w:r><w:t>这里要改</w:t></w:r></w:p></w:comment></w:comments>')
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("word/document.xml", document)
            zf.writestr("word/comments.xml", comments)

    def test_review_docx_and_odt(self):
        import zipfile
        with tempfile.TemporaryDirectory() as d:
            docx = Path(d) / "r.docx"
            self._make_review_docx(docx)
            review = core.document_review(docx)
            self.assertEqual(review["summary"]["comments"], 1)
            self.assertEqual(review["summary"]["revisions"], 2)
            self.assertEqual(review["comments"][0]["anchored_text"], "被批注的文字")
            self.assertEqual(review["comments"][0]["author"], "小明")
            types = {r["type"] for r in review["revisions"]}
            self.assertEqual(types, {"insertion", "deletion"})
            self.assertIn("这里要改", core.format_review(review))
            # odt 批注 + 修订
            content = (
                '<?xml version="1.0"?>'
                '<office:document-content '
                'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/">'
                '<office:body><office:text>'
                '<text:tracked-changes><text:changed-region text:id="ct1">'
                '<text:deletion><office:change-info><dc:creator>小红</dc:creator>'
                '<dc:date>2026-12-22T11:00:00</dc:date></office:change-info>'
                '<text:p>旧句</text:p></text:deletion>'
                '</text:changed-region></text:tracked-changes>'
                '<text:p>正文<office:annotation><dc:creator>小明</dc:creator>'
                '<dc:date>2026-12-22T10:00:00</dc:date>'
                '<text:p>批注内容</text:p></office:annotation></text:p>'
                '</office:text></office:body></office:document-content>')
            odt = Path(d) / "r.odt"
            with zipfile.ZipFile(odt, "w") as zf:
                zf.writestr(zipfile.ZipInfo("mimetype"),
                            "application/vnd.oasis.opendocument.text",
                            compress_type=zipfile.ZIP_STORED)
                zf.writestr("content.xml", content)
            review2 = core.document_review(odt)
            self.assertEqual(review2["summary"]["comments"], 1)
            self.assertEqual(review2["summary"]["revisions"], 1)
            self.assertEqual(review2["revisions"][0]["text"], "旧句")
            self.assertNotIn("批注内容", core.odt_to_text(odt))  # 不混入正文
            # 纯文本诚实说明
            txt = Path(d) / "a.txt"
            txt.write_text("你好", encoding="utf-8")
            self.assertTrue(core.document_review(txt)["notes"])


class TestBatchPageSecurityV14(unittest.TestCase):
    def test_batch_directory_report_no_overwrite(self):
        with tempfile.TemporaryDirectory() as d:
            src = Path(d) / "src"
            (src / "sub").mkdir(parents=True)
            (src / "a.md").write_text("# 甲\n正文\n", encoding="utf-8")
            (src / "sub" / "b.md").write_text("# 乙\n正文\n", encoding="utf-8")
            (src / "bad.docx").write_bytes(b"not zip")
            (src / "ignore.bin").write_bytes(b"x")
            out = Path(d) / "out"
            report = out / "报告.md"
            results = core.batch_convert([src], ".odt", out, recursive=True,
                                         report_path=report)
            ok = [r for r in results if r["ok"]]
            failed = [r for r in results if not r["ok"]]
            self.assertEqual(len(ok), 2)       # bad.docx 失败隔离
            self.assertEqual(len(failed), 1)
            self.assertTrue((out / "sub" / "b.odt").exists())  # 保留子路径
            self.assertIn("成功 2", report.read_text(encoding="utf-8"))
            # 再跑一遍不覆盖已有输出、更不覆盖源文件
            results2 = core.batch_convert([src / "a.md"], ".odt", out)
            self.assertTrue(results2[0]["out"].endswith("a(1).odt"))
            self.assertEqual((src / "a.md").read_text(encoding="utf-8"), "# 甲\n正文\n")
            with self.assertRaises(core.OfficeError):
                core.convert_file(src / "a.md", src / "a.md")

    def test_page_setup_and_preview(self):
        setup = core.normalize_page_setup("a4", "横向", 15)
        self.assertEqual(setup["orientation"], "landscape")
        self.assertEqual(setup["width_mm"], 297.0)
        with self.assertRaises(core.OfficeError):
            core.normalize_page_setup("A4", "portrait", 200)
        with self.assertRaises(core.OfficeError):
            core.normalize_page_setup("不存在的纸")
        data = core.print_preview_data(text="你好世界\n" * 200)
        self.assertGreaterEqual(data["pages_est"], 2)
        self.assertGreater(data["lines_per_page"], 10)
        narrow = core.print_preview_data(text="字" * 500, margins_mm=5)
        self.assertTrue(narrow["warnings"])
        with tempfile.TemporaryDirectory() as d:
            odt = Path(d) / "a.odt"
            core.md_to_odt("正文\n", odt,
                           page_setup={"paper": "A5", "orientation": "landscape",
                                       "margins_mm": 10})
            doc_setup = core.page_setup_from_document(odt)
            self.assertEqual(doc_setup["orientation"], "landscape")
            self.assertEqual(doc_setup["margins_mm"]["top"], 10.0)

    def test_security_xxe_zipslip_macro(self):
        import zipfile
        with tempfile.TemporaryDirectory() as d:
            # XXE/实体扩张：DOCTYPE 直接拒绝
            evil = Path(d) / "evil.odt"
            with zipfile.ZipFile(evil, "w") as zf:
                zf.writestr("content.xml",
                            '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "boom">]>'
                            '<office:document-content/>')
            with self.assertRaises(core.OfficeError):
                core.odt_to_text(evil)
            # zip-slip 条目名拒绝
            slip = Path(d) / "slip.docx"
            with zipfile.ZipFile(slip, "w") as zf:
                zf.writestr("../evil.txt", "x")
                zf.writestr("word/document.xml", "<x/>")
            with self.assertRaises(core.OfficeError):
                core.docx_to_text(slip)
            with self.assertRaises(core.OfficeError):
                core._safe_join(Path(d) / "out", "..", "evil.txt")
            # 宏只检测不执行
            macro = Path(d) / "m.xlsm"
            with zipfile.ZipFile(macro, "w") as zf:
                zf.writestr("xl/vbaProject.bin", b"fake")
            scan = core.macro_scan(macro)
            self.assertTrue(scan["has_macros"])
            self.assertFalse(scan["executed"])
            self.assertIn("不执行宏", scan["policy"])

    def test_cli_new_commands(self):
        from officecore import cli
        with tempfile.TemporaryDirectory() as d:
            old = Path(d) / "old.txt"
            new = Path(d) / "new.txt"
            old.write_text("第一段\n\n第二段\n", encoding="utf-8")
            new.write_text("第一段\n\n第二段改\n", encoding="utf-8")
            out = Path(d) / "cmp.md"
            self.assertEqual(cli.main(["compare", str(old), str(new),
                                       "-o", str(out)]), 0)
            self.assertIn("修改", out.read_text(encoding="utf-8"))
            self.assertEqual(cli.main(["review", str(old)]), 0)
            self.assertEqual(cli.main(["page-setup", str(new),
                                       "--paper", "A5"]), 0)
            self.assertEqual(cli.main(["macro-scan", str(old)]), 0)
            odt = Path(d) / "a.odt"
            self.assertEqual(cli.main(["convert", str(new), "-o", str(odt)]), 0)
            self.assertEqual(cli.main(["odf-info", str(odt)]), 0)
            batch_out = Path(d) / "batch"
            self.assertEqual(cli.main(["batch", d, "--to", ".odt",
                                       "-o", str(batch_out)]), 0)
            self.assertTrue((batch_out / "old.odt").exists())


class TestV15PagesRegex(unittest.TestCase):
    def test_parse_pages_odd_even_expr(self):
        self.assertEqual(core.parse_pages("odd", 6), [0, 2, 4])
        self.assertEqual(core.parse_pages("even", 6), [1, 3, 5])
        self.assertEqual(core.parse_pages("奇数页", 5), [0, 2, 4])
        self.assertEqual(core.parse_pages("偶数页", 5), [1, 3])
        self.assertEqual(core.parse_pages("2n-1", 6), [0, 2, 4])
        self.assertEqual(core.parse_pages("2n", 6), [1, 3, 5])
        self.assertEqual(core.parse_pages("odd,2", 6), [0, 2, 4, 1])  # 混写去重保序
        self.assertEqual(core.parse_pages("1,3,5-7", 10), [0, 2, 4, 5, 6])  # 原行为不变
        with self.assertRaises(core.OfficeError):
            core.parse_pages("0n", 6)

    def test_regex_functions(self):
        ev = lambda f: core.evaluate_formula(  # noqa: E731
            f, [["x"], ["abc123def456"], ["a\nb"]])
        self.assertIs(ev(r'=REGEXTEST(A2,"\d+")'), True)
        self.assertIs(ev(r'=REGEXTEST(A2,"^\d+$")'), False)
        self.assertIs(ev(r'=REGEXTEST("Hello","hello","i")'), True)
        self.assertIs(ev(r'=REGEXTEST(A3,"a.b","s")'), True)
        self.assertIs(ev(r'=REGEXTEST(A3,"^b","m")'), True)
        self.assertEqual(ev(r'=REGEXEXTRACT(A2,"\d+")'), "123")
        self.assertEqual(ev(r'=REGEXEXTRACT(A2,"([a-z]+)(\d+)",2)'), "123")
        self.assertEqual(ev(r'=REGEXEXTRACT(A2,"zzz")'), "#N/A")
        self.assertEqual(ev(r'=REGEXEXTRACT(A2,"(\d+)",5)'), "#VALUE!")  # 组号越界
        self.assertEqual(ev(r'=REGEXREPLACE(A2,"\d+","#")'), "abc#def#")
        self.assertEqual(ev(r'=REGEXREPLACE(A2,"\d+","#",0)'), "abc#def#")
        self.assertEqual(ev(r'=REGEXREPLACE(A2,"\d+","#",2)'), "abc123def#")
        self.assertEqual(ev(r'=REGEXREPLACE(A2,"\d+","#",9)'), "abc123def456")  # 无第9个不变
        self.assertEqual(ev(r'=REGEXREPLACE("2026-12-22","(\d+)-(\d+)-(\d+)","$3/$2/$1")'),
                         "22/12/2026")
        # 非法正则 / 未知 flag / 超长 pattern / 负 occurrence：错误值不崩
        self.assertEqual(ev(r'=REGEXTEST(A2,"([")'), "#VALUE!")
        self.assertEqual(ev(r'=REGEXTEST(A2,"a","x")'), "#VALUE!")
        self.assertEqual(ev('=REGEXTEST(A2,"' + "a" * 501 + '")'), "#VALUE!")
        self.assertEqual(ev(r'=REGEXREPLACE(A2,"\d","#",-1)'), "#VALUE!")
        self.assertIn("REGEXTEST", core.SUPPORTED_FUNCTIONS)


def _multi_text_pdf(path, texts):
    """造多页 PDF：texts 每项一页文字，空字符串=空白页（标准库拼装）。"""
    n = len(texts)
    font_id = 3 + 2 * n
    kids = " ".join(f"{3 + 2 * i} 0 R" for i in range(n))
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>",
            f"<< /Type /Pages /Kids [{kids}] /Count {n} >>".encode()]
    for i, text in enumerate(texts):
        content = (f"BT /F1 14 Tf 1 0 0 1 72 720 Tm ({text}) Tj ET".encode()
                   if text else b"")
        objs.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
                    f"/Contents {4 + 2 * i} 0 R /Resources << /Font << /F1 {font_id} 0 R >> >> >>".encode())
        objs.append(b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n"
                    + content + b"\nendstream")
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    Path(path).write_bytes(core._assemble_pdf(objs))
    return Path(path)


@unittest.skipUnless(HAS_PYPDF, "需要 pypdf")
class TestV15PdfCropBlank(unittest.TestCase):
    def test_pdf_crop(self):
        import pypdf
        with tempfile.TemporaryDirectory() as d:
            src = _multi_text_pdf(Path(d) / "a.pdf", ["Page one text here", "Page two text here"])
            before = src.read_bytes()
            out = core.pdf_crop(src, margins_mm=10)
            self.assertNotEqual(out, src)
            self.assertEqual(src.read_bytes(), before)  # 不覆盖源文件
            page = pypdf.PdfReader(str(out)).pages[0]
            self.assertAlmostEqual(float(page.cropbox.width), 595 - 2 * 10 * 72 / 25.4, places=1)
            self.assertAlmostEqual(float(page.cropbox.height), 842 - 2 * 10 * 72 / 25.4, places=1)
            # 单边覆盖 + 只裁奇数页
            out2 = core.pdf_crop(src, out=Path(d) / "b.pdf", margins_mm=0,
                                 left=25.4, pages_spec="odd")
            pages = pypdf.PdfReader(str(out2)).pages
            self.assertAlmostEqual(float(pages[0].cropbox.width), 595 - 72, places=1)
            self.assertAlmostEqual(float(pages[1].cropbox.width), 595, places=1)
            with self.assertRaises(core.OfficeError):  # 负数
                core.pdf_crop(src, margins_mm=-1)
            with self.assertRaises(core.OfficeError):  # 裁没整页
                core.pdf_crop(src, margins_mm=200)
            with self.assertRaises(core.OfficeError):  # 不覆盖源文件
                core.pdf_crop(src, out=src)

    def test_pdf_remove_blank_pages(self):
        with tempfile.TemporaryDirectory() as d:
            src = _multi_text_pdf(Path(d) / "a.pdf",
                                  ["Page one has plenty of text", "", "ab",
                                   "Page four also has plenty of text"])
            removed_out = Path(d) / "removed.pdf"
            r = core.pdf_remove_blank_pages(src, removed_out=removed_out)
            self.assertEqual(r["kept"], [1, 4])
            self.assertEqual(r["removed"], [2, 3])
            self.assertEqual(core.pdf_info(r["out"])["pages"], 2)
            self.assertEqual(core.pdf_info(removed_out)["pages"], 2)  # 被删页另存核对
            self.assertEqual(core.pdf_info(src)["pages"], 4)  # 源文件不动
            # 阈值调到 0：只有真空白页被删，"ab" 页保留
            r0 = core.pdf_remove_blank_pages(src, out=Path(d) / "c.pdf", threshold_chars=0)
            self.assertEqual(r0["removed"], [2])
            # 全空白：报错且不生成空 PDF
            blank = _multi_text_pdf(Path(d) / "blank.pdf", ["", ""])
            out_blank = Path(d) / "blank-out.pdf"
            with self.assertRaises(core.OfficeError):
                core.pdf_remove_blank_pages(blank, out=out_blank)
            self.assertFalse(out_blank.exists())
            with self.assertRaises(core.OfficeError):  # 不覆盖源文件
                core.pdf_remove_blank_pages(src, out=src)

    def test_cli_crop_remove_blank(self):
        from officecore import cli
        with tempfile.TemporaryDirectory() as d:
            src = _multi_text_pdf(Path(d) / "a.pdf", ["Plenty of text on page one", ""])
            self.assertEqual(cli.main(["pdf-crop", str(src), "--margin", "5",
                                       "-o", str(Path(d) / "crop.pdf")]), 0)
            self.assertEqual(cli.main(["pdf-remove-blank", str(src),
                                       "--removed-out", str(Path(d) / "rm.pdf"),
                                       "-o", str(Path(d) / "nb.pdf")]), 0)
            self.assertEqual(core.pdf_info(Path(d) / "nb.pdf")["pages"], 1)
            self.assertEqual(core.pdf_info(Path(d) / "rm.pdf")["pages"], 1)


if __name__ == "__main__":
    unittest.main()
