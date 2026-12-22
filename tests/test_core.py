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

    @unittest.skipUnless(HAS_FITZ and HAS_PYPDF, "需要 PyMuPDF+pypdf")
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


if __name__ == "__main__":
    unittest.main()
