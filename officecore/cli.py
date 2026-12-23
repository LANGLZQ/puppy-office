"""小狗办公命令行。"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import core
from .core import OfficeError


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="puppy-office", description="小狗办公：PDF工具箱/文档/表格/演示（无广告无会员）")
    sub = p.add_subparsers(dest="cmd")

    def add(name, help_):
        return sub.add_parser(name, help=help_)

    s = add("pdf-info", "看 PDF 页数/信息"); s.add_argument("file"); s.add_argument("--password")
    s = add("pdf-merge", "合并多个 PDF"); s.add_argument("files", nargs="+"); s.add_argument("-o", "--out", required=True)
    s = add("pdf-split", "每页拆成一个 PDF"); s.add_argument("file"); s.add_argument("-o", "--out-dir", required=True); s.add_argument("--password")
    s = add("pdf-extract", "提取指定页"); s.add_argument("file"); s.add_argument("--pages", required=True, help="如 1,3,5-8 或 odd/even/2n-1"); s.add_argument("-o", "--out", required=True); s.add_argument("--password")
    s = add("pdf-rotate", "旋转页面"); s.add_argument("file"); s.add_argument("--degrees", type=int, default=90); s.add_argument("--pages", default=""); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-compress", "压缩 PDF"); s.add_argument("file"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-watermark", "加水印"); s.add_argument("file"); s.add_argument("--text"); s.add_argument("--image"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-encrypt", "给 PDF 加密码"); s.add_argument("file"); s.add_argument("--password", required=True); s.add_argument("-o", "--out")
    s = add("pdf-decrypt", "去掉自己 PDF 的密码"); s.add_argument("file"); s.add_argument("--password", required=True); s.add_argument("-o", "--out")
    s = add("pdf-text", "提取 PDF 文字"); s.add_argument("file"); s.add_argument("--password")
    s = add("pdf-images", "PDF 转图片/提取内嵌图"); s.add_argument("file"); s.add_argument("-o", "--out-dir", required=True); s.add_argument("--password")
    s = add("pdf-reorder", "重排页面"); s.add_argument("file"); s.add_argument("--order", required=True, help="如 3,1,2"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-delete", "删除指定页"); s.add_argument("file"); s.add_argument("--pages", required=True); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-pagenum", "加页码"); s.add_argument("file"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-clean-meta", "清除元数据"); s.add_argument("file"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-crop", "裁剪 PDF 四边（mm，改 cropbox 不动内容，另存新文件）"); s.add_argument("file")
    s.add_argument("--margin", type=float, default=10, help="四边统一裁剪 mm（默认10）")
    s.add_argument("--left", type=float, help="左边距 mm（覆盖 --margin）")
    s.add_argument("--right", type=float, help="右边距 mm（覆盖 --margin）")
    s.add_argument("--top", type=float, help="上边距 mm（覆盖 --margin）")
    s.add_argument("--bottom", type=float, help="下边距 mm（覆盖 --margin）")
    s.add_argument("--pages", default="", help="只裁这些页，如 1,3,5-8 或 odd/even，不给裁全部")
    s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-remove-blank", "去掉空白页（另存新文件；扫描件无文字层会被误判，见提示）"); s.add_argument("file")
    s.add_argument("--threshold", type=int, default=5, help="非空白字数<=此值且无图片/批注算空白（默认5，保守请调小）")
    s.add_argument("--removed-out", help="把被删的空白页另存到这个 PDF 供核对")
    s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("images-pdf", "图片转 PDF"); s.add_argument("files", nargs="+"); s.add_argument("-o", "--out", required=True)
    s = add("pdf-annotate", "加批注：便签/高亮/下划线/删除线/波浪线/框/椭圆/直线/文本框")
    s.add_argument("file"); s.add_argument("--kind", required=True, help="note/highlight/underline/strikeout/squiggly/box/ellipse/line/freetext")
    s.add_argument("--page", type=int, default=1); s.add_argument("--rect", help="x1,y1,x2,y2（点，左下角原点），不给放页面上方")
    s.add_argument("--text", default=""); s.add_argument("--color", default="yellow"); s.add_argument("--author", default="")
    s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-markup-text", "按关键词整词高亮/下划线/删除线（需 PyMuPDF）")
    s.add_argument("file"); s.add_argument("--keyword", required=True); s.add_argument("--kind", default="highlight")
    s.add_argument("--color", default="yellow"); s.add_argument("--pages", default=""); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-annotations", "列出/导出批注清单"); s.add_argument("file")
    s.add_argument("--format", default="md", choices=["md", "txt", "json"]); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-remove-annotations", "删除批注（全部/指定页/指定类型）"); s.add_argument("file")
    s.add_argument("--pages", default=""); s.add_argument("--kinds", default="", help="如 highlight,note"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-sign", "签名/印章图片盖章（透明叠加；不是证书数字签名）"); s.add_argument("file")
    s.add_argument("--image", required=True, help="签名/印章图片 PNG/JPG"); s.add_argument("--pages", default="last", help="last/all/1,3,5-7")
    s.add_argument("--width", type=float, default=180, help="章宽（点，约2.83点=1mm）")
    s.add_argument("--position", default="bottom-right"); s.add_argument("--x", type=float); s.add_argument("--y", type=float)
    s.add_argument("--remove-white", action="store_true", help="白纸拍照去白底"); s.add_argument("--opacity", type=float, default=1.0)
    s.add_argument("-o", "--out"); s.add_argument("--password")

    s = add("doc-text", "docx/odt 转文字"); s.add_argument("file"); s.add_argument("--md", action="store_true")
    s = add("stats", "文档字数统计"); s.add_argument("file")
    s = add("table", "看 csv/xlsx 并统计（公式自动求值）"); s.add_argument("file")
    s.add_argument("--formulas", action="store_true", help="显示公式原文而不是结果")
    s = add("formula", "对表格求一个公式，如 =SUM(B2:B5)"); s.add_argument("file")
    s.add_argument("expr", help="公式，如 =SUM(B2:B5) 或 =IF(B2>=60,\"及格\",\"不及格\")")
    s = add("calc", "整表公式求值并导出（csv/xlsx，xlsx 带公式+缓存值）"); s.add_argument("file")
    s.add_argument("-o", "--out", help="不给则打印到屏幕")
    s = add("chart", "表格画成图表 PNG（bar柱状/hbar条形/line折线/pie饼图）"); s.add_argument("file")
    s.add_argument("--kind", default="bar"); s.add_argument("--label", default="1", help="分类列：表头名/字母/序号")
    s.add_argument("--values", default="", help="数值列，逗号分隔；不给自动找数值列")
    s.add_argument("--title", default=""); s.add_argument("-o", "--out", required=True)
    s = add("chart-xlsx", "生成带原生图表的 xlsx（WPS/Excel 里可编辑）"); s.add_argument("file")
    s.add_argument("--kind", default="bar"); s.add_argument("--label", default="1")
    s.add_argument("--values", default=""); s.add_argument("--title", default="")
    s.add_argument("-o", "--out", required=True)
    s = add("group", "分组汇总（透视表轻量版）"); s.add_argument("file")
    s.add_argument("--by", required=True, help="分组列"); s.add_argument("--value", default="", help="数值列")
    s.add_argument("--agg", default="sum", help="sum/average/count/max/min"); s.add_argument("-o", "--out")
    s = add("sort", "按列排序"); s.add_argument("file"); s.add_argument("--by", required=True)
    s.add_argument("--desc", action="store_true"); s.add_argument("-o", "--out")
    s = add("filter", "按条件筛选"); s.add_argument("file"); s.add_argument("--col", required=True)
    s.add_argument("--op", required=True, help="=/!=/>/>=/</<=/contains"); s.add_argument("--value", required=True)
    s.add_argument("-o", "--out")
    s = add("pdf-form-fields", "列出 PDF 表单字段"); s.add_argument("file"); s.add_argument("--password")
    s = add("pdf-form-create", "制作可填写 PDF 表单（--field 字段名:标签:类型[:选项1|选项2]，可重复）")
    s.add_argument("--title", default="表单"); s.add_argument("--field", action="append", required=True,
                   help="如 name:姓名:text / agree:同意:checkbox / city:城市:combobox:北京|上海")
    s.add_argument("-o", "--out", required=True)
    s = add("pdf-form-fill", "填写 PDF 表单（--set 字段=值 可重复；--flatten 拍平不可再改）")
    s.add_argument("file"); s.add_argument("--set", action="append", default=[], dest="sets")
    s.add_argument("--flatten", action="store_true"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-form-flatten", "拍平已填写表单（值保留、字段删除）")
    s.add_argument("file"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s = add("pdf-redact", "真涂黑关键词（从内容流删除并验证，需 PyMuPDF）")
    s.add_argument("file"); s.add_argument("--keywords", required=True, help="逗号分隔，如 13800001111,身份证")
    s.add_argument("-o", "--out"); s.add_argument("--password")
    add("ocr-status", "OCR 引擎体检（Tesseract/中文语言包）")
    s = add("pdf-ocr", "扫描 PDF 加可搜索文字层（需 Tesseract）"); s.add_argument("file")
    s.add_argument("--lang", default="chi_sim+eng"); s.add_argument("-o", "--out"); s.add_argument("--password")
    s.add_argument("--force", action="store_true", help="已有文字层的页也重新识别")
    s = add("image-ocr", "图片 OCR 提取文字（需 Tesseract）"); s.add_argument("file")
    s.add_argument("--lang", default="chi_sim+eng")
    add("templates", "列出内置模板（周报/会议纪要/简历等）")
    s = add("template", "用模板生成文档（--set 占位符=值 可重复，输出按扩展名 docx/html/md/txt）")
    s.add_argument("name"); s.add_argument("--set", action="append", default=[], dest="sets")
    s.add_argument("-o", "--out")
    s = add("mail-merge", "邮件合并：模板文件 + CSV 数据 -> 每行一份文档")
    s.add_argument("template"); s.add_argument("csv"); s.add_argument("-o", "--out-dir", required=True)
    s.add_argument("--format", default="docx", choices=["docx", "html", "md", "txt", "odt"])
    s.add_argument("--name-field", default="", help="用哪列做文件名（默认第一列）")
    s = add("doc-lint", "文档体检：标题跳级/待填占位/重复行/超长段落"); s.add_argument("file")
    s = add("doc-toc", "提取文档标题目录"); s.add_argument("file")
    s = add("pivot", "二维交叉透视（行维度 x 列维度）"); s.add_argument("file")
    s.add_argument("--row", required=True, help="行维度列"); s.add_argument("--col", required=True, help="列维度列")
    s.add_argument("--value", default=""); s.add_argument("--agg", default="sum"); s.add_argument("-o", "--out")
    s = add("dedupe", "去重（整行或 --cols 指定列）"); s.add_argument("file")
    s.add_argument("--cols", default=""); s.add_argument("-o", "--out")
    s = add("clean-table", "数据清洗：去空格/删空行空列"); s.add_argument("file"); s.add_argument("-o", "--out")
    s = add("profile", "数据体检：每列类型/空值/唯一/重复/范围"); s.add_argument("file")
    s = add("styled-xlsx", "美化 xlsx：表头样式/冻结/筛选/色阶"); s.add_argument("file")
    s.add_argument("-o", "--out", required=True)
    s = add("pptx-create", "大纲 md 生成 16:9 演示（## 分页，- 要点，> 备注）")
    s.add_argument("file"); s.add_argument("--theme", default="blue", help="blue/dark/green/orange")
    s.add_argument("-o", "--out", required=True)
    s = add("pptx-replace", "演示全稿查找替换"); s.add_argument("file")
    s.add_argument("--find", required=True); s.add_argument("--replace", required=True); s.add_argument("-o", "--out")
    s = add("pptx-delete", "删除演示指定页"); s.add_argument("file")
    s.add_argument("--pages", required=True); s.add_argument("-o", "--out")
    s = add("pptx-reorder", "重排演示页序"); s.add_argument("file")
    s.add_argument("--order", required=True); s.add_argument("-o", "--out")
    s = add("pptx-notes", "给演示指定页写演讲备注"); s.add_argument("file")
    s.add_argument("--page", type=int, required=True); s.add_argument("--notes", required=True)
    s.add_argument("-o", "--out")
    s = add("outline", "pptx 大纲"); s.add_argument("file")
    s = add("odf-info", "odt/ods 信息（标题/页设置/批注修订数）"); s.add_argument("file")
    s = add("compare", "文档比较：段落级增/删/改（可跨格式 docx/odt/txt/md 等）")
    s.add_argument("old"); s.add_argument("new")
    s.add_argument("--format", default="md", choices=["md", "txt", "json"])
    s.add_argument("--all", action="store_true", help="连未变段落一起列")
    s.add_argument("-o", "--out")
    s = add("review", "修订/批注清单汇总（docx/odt/ods/xlsx/pptx/pdf，只提取不改文件）")
    s.add_argument("file"); s.add_argument("--format", default="md", choices=["md", "txt", "json"])
    s.add_argument("-o", "--out")
    s = add("page-setup", "页面设置/打印预览数据（纸张/边距/方向/估算页数）")
    s.add_argument("file", nargs="?", help="不给则按参数估算空文档")
    s.add_argument("--paper", default="A4", help="A3/A4/A5/B5/Letter/Legal")
    s.add_argument("--orientation", default="portrait", help="portrait纵向/landscape横向")
    s.add_argument("--margin", type=float, default=20, help="四边边距 mm")
    s.add_argument("--font-size", type=float, default=11)
    s.add_argument("--line-spacing", type=float, default=1.15)
    s = add("macro-scan", "检测文件是否带宏（只检测不执行；宏政策说明）"); s.add_argument("file")
    s = add("convert", "单文件转换（含 odt/ods）"); s.add_argument("file"); s.add_argument("-o", "--out", required=True)
    s = add("batch", "批量转换（多文件或目录，失败隔离+汇总报告，不覆盖源文件）")
    s.add_argument("files", nargs="+", help="文件或文件夹")
    s.add_argument("--to", required=True, help="目标格式如 .pdf/.odt/.docx")
    s.add_argument("-o", "--out-dir", required=True)
    s.add_argument("--recursive", action="store_true", help="目录递归转换，保留子路径")
    s.add_argument("--report", help="汇总报告文件（.md/.json/.txt）")
    add("recent", "最近文件")
    add("gui", "打开图形界面")
    add("version", "版本号")
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    cmd = args.cmd or "gui"
    try:
        if cmd == "version":
            print(f"小狗办公 puppy-office v{core.VERSION}")
        elif cmd == "gui":
            from .gui import run_gui
            run_gui()
        elif cmd == "pdf-info":
            print(json.dumps(core.pdf_info(args.file, args.password), ensure_ascii=False, indent=1))
        elif cmd == "pdf-merge":
            print("已合并：", core.pdf_merge(args.files, args.out))
        elif cmd == "pdf-split":
            for f in core.pdf_split(args.file, args.out_dir, args.password):
                print("已拆出：", f)
        elif cmd == "pdf-extract":
            print("已提取：", core.pdf_extract(args.file, args.pages, args.out, args.password))
        elif cmd == "pdf-rotate":
            print("已旋转：", core.pdf_rotate(args.file, args.degrees, args.pages, args.out, args.password))
        elif cmd == "pdf-compress":
            r = core.pdf_compress(args.file, args.out, args.password)
            print(f"已压缩：{r['out']}（{r['before']} → {r['after']} 字节，省 {r['saved_percent']}%）")
        elif cmd == "pdf-watermark":
            print("已加水印：", core.pdf_watermark(args.file, args.text, args.image, args.out, args.password))
        elif cmd == "pdf-encrypt":
            print("已加密：", core.pdf_encrypt(args.file, args.password, args.out))
        elif cmd == "pdf-decrypt":
            print("已解密：", core.pdf_decrypt(args.file, args.password, args.out))
        elif cmd == "pdf-text":
            print(core.pdf_extract_text(args.file, args.password))
        elif cmd == "pdf-images":
            for f in core.pdf_to_images(args.file, args.out_dir, args.password):
                print("已导出：", f)
        elif cmd == "pdf-reorder":
            print("已重排：", core.pdf_reorder(args.file, args.order, args.out, args.password))
        elif cmd == "pdf-delete":
            print("已删页：", core.pdf_delete_pages(args.file, args.pages, args.out, args.password))
        elif cmd == "pdf-pagenum":
            print("已加页码：", core.pdf_add_page_numbers(args.file, args.out, args.password))
        elif cmd == "pdf-clean-meta":
            print("已清元数据：", core.pdf_clean_metadata(args.file, args.out, args.password))
        elif cmd == "pdf-crop":
            print("已裁剪：", core.pdf_crop(args.file, out=args.out, margins_mm=args.margin,
                  left=args.left, right=args.right, top=args.top, bottom=args.bottom,
                  pages_spec=args.pages, password=args.password))
        elif cmd == "pdf-remove-blank":
            print("提示：按文字层判定空白，扫描件没有文字层会被误判为空白"
                  "（整页图片页除外）；建议用 --removed-out 核对被删页。")
            r = core.pdf_remove_blank_pages(args.file, out=args.out,
                                            threshold_chars=args.threshold,
                                            removed_out=args.removed_out,
                                            password=args.password)
            print(f"已去空白：共 {r['total']} 页，保留第{r['kept']}页，"
                  f"删除第{r['removed']}页：{r['out']}"
                  + (f"；被删页另存供核对：{r['removed_out']}" if r["removed_out"] else ""))
        elif cmd == "pdf-annotate":
            print("已加批注：", core.pdf_annotate(args.file, args.kind, page=args.page, rect=args.rect,
                  text=args.text, color=args.color, author=args.author, out=args.out, password=args.password))
        elif cmd == "pdf-markup-text":
            r = core.pdf_markup_text(args.file, args.keyword, kind=args.kind, color=args.color,
                                     pages_spec=args.pages, out=args.out, password=args.password)
            print(f"已标记「{r['keyword']}」{r['hits']} 处（第{r['pages']}页）：{r['out']}"
                  if r["hits"] else f"没找到「{r['keyword']}」（扫描件没有文字层会找不到）：{r['out']}")
        elif cmd == "pdf-annotations":
            text = core.pdf_export_annotations(args.file, fmt=args.format, password=args.password)
            if args.out:
                Path(args.out).write_text(text, encoding="utf-8"); print("已导出批注清单：", args.out)
            else:
                print(text, end="")
        elif cmd == "pdf-remove-annotations":
            kinds = [k for k in args.kinds.split(",") if k.strip()] or None
            r = core.pdf_remove_annotations(args.file, pages_spec=args.pages, kinds=kinds,
                                            out=args.out, password=args.password)
            print(f"已删除 {r['removed']} 条批注：{r['out']}")
        elif cmd == "pdf-sign":
            r = core.pdf_stamp_image(args.file, args.image, pages_spec=args.pages, width=args.width,
                                     x=args.x, y=args.y, position=args.position,
                                     remove_white=args.remove_white, opacity=args.opacity,
                                     out=args.out, password=args.password)
            print(f"已盖章到第{r['pages']}页（{r['width_pt']:.0f}x{r['height_pt']:.0f} 点）：{r['out']}")
            print("提示：这是签名图片，不是带证书的数字签名，不防篡改。")
        elif cmd == "images-pdf":
            print("已生成：", core.images_to_pdf(args.files, args.out))
        elif cmd == "doc-text":
            if Path(args.file).suffix.lower() == ".odt":
                print(core.odt_to_text(args.file, markdown=args.md))
            else:
                print(core.docx_to_text(args.file, markdown=args.md))
        elif cmd == "stats":
            _ext = Path(args.file).suffix.lower()
            text = (core.docx_to_text(args.file) if _ext == ".docx"
                    else core.odt_to_text(args.file) if _ext == ".odt"
                    else core.read_text_file(args.file))
            print(json.dumps(core.text_stats(text), ensure_ascii=False, indent=1))
        elif cmd == "table":
            rows = core.read_table(args.file)
            report = core.table_formula_report(rows)
            shown = rows if args.formulas else core.evaluate_table(rows)
            for row in shown[:20]:
                print(" | ".join(row))
            if len(shown) > 20:
                print(f"…共 {len(shown)} 行，只显示前 20 行")
            if report["formulas"]:
                print(f"（{report['formulas']} 个公式已求值"
                      + (f"；出错：{report['errors']}" if report["errors"] else "") + "）")
            print(json.dumps(core.table_stats(shown), ensure_ascii=False, indent=1))
        elif cmd == "formula":
            rows = core.read_table(args.file)
            value = core.evaluate_formula(args.expr, rows)
            print(core.format_cell_value(value))
        elif cmd == "calc":
            rows = core.read_table(args.file)
            report = core.table_formula_report(rows)
            if args.out and Path(args.out).suffix.lower() == ".xlsx":
                print("已导出（公式+缓存值）：", core.rows_to_xlsx(rows, args.out))
            elif args.out and Path(args.out).suffix.lower() == ".ods":
                print("已导出（公式+缓存值）：", core.rows_to_ods(rows, args.out))
            elif args.out:
                print("已导出（求值结果）：", core.write_csv_rows(core.evaluate_table(rows), args.out))
            else:
                for row in core.evaluate_table(rows):
                    print(" | ".join(row))
            if report["errors"]:
                print(f"注意：{len(report['errors'])} 个公式出错：{report['errors']}", file=sys.stderr)
        elif cmd == "chart":
            rows = core.read_table(args.file)
            print("已生成图表：", core.chart_to_png(
                rows, kind=args.kind, label_col=args.label,
                value_cols=args.values or None, title=args.title, out=args.out))
        elif cmd == "chart-xlsx":
            rows = core.read_table(args.file)
            print("已生成带图表的 xlsx：", core.rows_to_xlsx_with_chart(
                rows, args.out, kind=args.kind, label_col=args.label,
                value_cols=args.values or None, title=args.title))
        elif cmd in ("group", "sort", "filter"):
            rows = core.read_table(args.file)
            if cmd == "group":
                result = core.group_summary(rows, args.by, args.value or None, args.agg)
            elif cmd == "sort":
                result = core.sort_rows(rows, args.by, descending=args.desc)
            else:
                result = core.filter_rows(rows, args.col, args.op, args.value)
            if args.out and Path(args.out).suffix.lower() == ".xlsx":
                print("已导出：", core.rows_to_xlsx(result, args.out))
            elif args.out and Path(args.out).suffix.lower() == ".ods":
                print("已导出：", core.rows_to_ods(result, args.out))
            elif args.out:
                print("已导出：", core.write_csv_rows(result, args.out))
            else:
                for row in result:
                    print(" | ".join(row))
        elif cmd == "pdf-form-fields":
            fields = core.pdf_form_fields(args.file, args.password)
            print(json.dumps(fields, ensure_ascii=False, indent=1) if fields
                  else "这个 PDF 没有可填写的表单字段")
        elif cmd == "pdf-form-create":
            fields = []
            for spec in args.field:
                parts = spec.split(":")
                if len(parts) < 2:
                    raise OfficeError(f"字段格式不对：{spec}（字段名:标签:类型[:选项1|选项2]）")
                field = {"name": parts[0], "label": parts[1],
                         "type": parts[2] if len(parts) > 2 else "text"}
                if len(parts) > 3:
                    field["options"] = parts[3].split("|")
                fields.append(field)
            print("已生成表单：", core.pdf_create_form(args.out, fields, title=args.title))
        elif cmd in ("pdf-form-fill", "pdf-form-flatten"):
            if cmd == "pdf-form-flatten":
                r = core.pdf_flatten_form(args.file, out=args.out, password=args.password)
            else:
                values = {}
                for item in args.sets:
                    if "=" not in item:
                        raise OfficeError(f"--set 格式不对：{item}（字段=值）")
                    k, v = item.split("=", 1)
                    values[k.strip()] = (True if v.strip().lower() in ("true", "yes", "是", "1")
                                         else False if v.strip().lower() in ("false", "no", "否", "0")
                                         and k.strip() else v)
                    # 非复选框字段的 true/false 还原成原文
                    field_types = {f["name"]: f["type"]
                                   for f in core.pdf_form_fields(args.file, args.password)}
                    if field_types.get(k.strip()) != "button":
                        values[k.strip()] = v
                if not values:
                    raise OfficeError("请用 --set 字段=值 给填写内容（先 pdf-form-fields 看字段名）")
                r = core.pdf_fill_form(args.file, values, out=args.out,
                                       flatten=args.flatten, password=args.password)
            print(f"已填写 {r['filled']}，{'已拍平、字段已删除' if r['flatten'] else f'剩余字段 {r['fields_left']} 个'}：{r['out']}")
        elif cmd == "pdf-redact":
            r = core.pdf_redact_text(args.file, args.keywords, out=args.out,
                                     password=args.password)
            print(f"已涂黑 {r['hits']} 处（第{r['pages']}页）：{r['out']}")
            print("验证：文字层已无关键词" if not r["remaining"]
                  else f"注意：文字层仍含 {r['remaining']}，请检查")
            if not r["hits"]:
                print("提示：一处都没找到（扫描件没有文字层会找不到）")
        elif cmd == "ocr-status":
            st = core.ocr_status()
            print(json.dumps(st, ensure_ascii=False, indent=1))
            if not st["tesseract"]:
                print("未安装 Tesseract。Windows 装 UB-Mannheim 版并勾选 Chinese (Simplified)；"
                      "macOS: brew install tesseract tesseract-lang；"
                      "Ubuntu: sudo apt install tesseract-ocr tesseract-ocr-chi-sim")
            elif not st["has_chinese"]:
                print("已装 Tesseract 但缺中文语言包 chi_sim，中文识别会失败")
        elif cmd == "pdf-ocr":
            r = core.pdf_ocr(args.file, out=args.out, lang=args.lang,
                             skip_text=not args.force, password=args.password)
            print(f"OCR 完成：第{r['ocr_pages']}页已识别（约 {r['chars']} 字），"
                  f"跳过已有文字层第{r['skipped_pages']}页：{r['out']}（请人工核对）")
        elif cmd == "image-ocr":
            print(core.image_ocr(args.file, lang=args.lang), end="")
        elif cmd == "templates":
            for t in core.template_list():
                print(f"{t['name']}：{t['desc']}（占位符：{'、'.join(t['placeholders'])}）")
        elif cmd == "template":
            values = {}
            for item in args.sets:
                if "=" not in item:
                    raise OfficeError(f"--set 格式不对：{item}（占位符=值）")
                k, v = item.split("=", 1)
                values[k.strip()] = v
            text = core.template_render(args.name, values)
            if not args.out:
                print(text, end="")
            elif Path(args.out).suffix.lower() == ".docx":
                print("已生成：", core.md_to_docx(text, args.out))
            elif Path(args.out).suffix.lower() == ".odt":
                print("已生成：", core.md_to_odt(text, args.out, title=args.name))
            elif Path(args.out).suffix.lower() == ".html":
                Path(args.out).write_text(core.md_to_html(text, title=args.name),
                                          encoding="utf-8")
                print("已生成：", args.out)
            else:
                Path(args.out).write_text(text, encoding="utf-8")
                print("已生成：", args.out)
            missing = core.template_placeholders(text)
            if missing:
                print(f"提示：还有没填的占位符：{'、'.join(missing)}")
        elif cmd == "mail-merge":
            for r in core.mail_merge_files(args.template, args.csv, args.out_dir,
                                           fmt=args.format, name_field=args.name_field):
                print(("✅ " + r["out"] + (f"（没填：{'、'.join(r['missing'])}）"
                                           if r["missing"] else ""))
                      if r["ok"] else f"❌ {r['error']}")
        elif cmd in ("doc-lint", "doc-toc"):
            _ext = Path(args.file).suffix.lower()
            text = (core.docx_to_text(args.file, markdown=True) if _ext == ".docx"
                    else core.odt_to_text(args.file, markdown=True) if _ext == ".odt"
                    else core.read_text_file(args.file))
            if cmd == "doc-toc":
                toc = core.doc_toc(text)
                print("\n".join("  " * (e["level"] - 1) + e["text"] for e in toc)
                      if toc else "（没有标题）")
            else:
                issues = core.doc_lint(text)
                print("\n".join(f"第{i['line']}行 [{i['kind']}] {i['detail']}"
                                for i in issues) if issues else "体检通过，没有发现问题")
        elif cmd in ("pivot", "dedupe", "clean-table"):
            rows = core.read_table(args.file)
            if cmd == "pivot":
                result = core.pivot_table(rows, args.row, args.col,
                                          args.value or None, args.agg)
            elif cmd == "dedupe":
                result = core.dedupe_rows(rows, args.cols or None)
                print(f"去重：{len(rows) - 1} 行 -> {len(result) - 1} 行"
                      f"（删掉 {len(rows) - len(result)} 行重复）", file=sys.stderr)
            else:
                result = core.table_clean(rows)
                print(f"清洗：{len(rows)} 行 -> {len(result)} 行", file=sys.stderr)
            if args.out and Path(args.out).suffix.lower() == ".xlsx":
                print("已导出：", core.rows_to_xlsx(result, args.out))
            elif args.out and Path(args.out).suffix.lower() == ".ods":
                print("已导出：", core.rows_to_ods(result, args.out))
            elif args.out:
                print("已导出：", core.write_csv_rows(result, args.out))
            else:
                for row in result:
                    print(" | ".join(row))
        elif cmd == "profile":
            print(json.dumps(core.table_profile(core.read_table(args.file)),
                             ensure_ascii=False, indent=1))
        elif cmd == "styled-xlsx":
            print("已生成美化 xlsx：",
                  core.rows_to_xlsx_styled(core.read_table(args.file), args.out))
        elif cmd == "pptx-create":
            print("已生成演示：", core.outline_to_pptx(
                core.read_text_file(args.file), args.out, theme=args.theme))
        elif cmd == "pptx-replace":
            r = core.pptx_replace_text(args.file, args.find, args.replace, out=args.out)
            print(f"已替换 {r['replaced']} 处：{r['out']}")
        elif cmd == "pptx-delete":
            r = core.pptx_delete_slide(args.file, args.pages, out=args.out)
            print(f"已删除第{r['deleted']}页，剩 {r['pages_left']} 页：{r['out']}")
        elif cmd == "pptx-reorder":
            r = core.pptx_reorder(args.file, args.order, out=args.out)
            print(f"已按 {r['order']} 重排：{r['out']}")
        elif cmd == "pptx-notes":
            r = core.pptx_set_notes(args.file, args.page, args.notes, out=args.out)
            print(f"已给第 {r['page']} 页写备注：{r['out']}")
        elif cmd == "outline":
            print(core.outline_to_md(core.pptx_outline(args.file)))
        elif cmd == "odf-info":
            print(json.dumps(core.odf_info(args.file), ensure_ascii=False, indent=1))
        elif cmd == "compare":
            text = core.format_compare(
                core.compare_documents(args.old, args.new, include_unchanged=args.all),
                fmt=args.format)
            if args.out:
                Path(args.out).write_text(text, encoding="utf-8")
                print("已导出比较报告：", args.out)
            else:
                print(text, end="")
        elif cmd == "review":
            text = core.format_review(core.document_review(args.file), fmt=args.format)
            if args.out:
                Path(args.out).write_text(text, encoding="utf-8")
                print("已导出修订/批注清单：", args.out)
            else:
                print(text, end="")
        elif cmd == "page-setup":
            data = core.print_preview_data(
                path=args.file, paper=args.paper, orientation=args.orientation,
                margins_mm=args.margin, font_size_pt=args.font_size,
                line_spacing=args.line_spacing)
            print(json.dumps(data, ensure_ascii=False, indent=1))
        elif cmd == "macro-scan":
            r = core.macro_scan(args.file)
            print(json.dumps(r, ensure_ascii=False, indent=1))
        elif cmd == "convert":
            print("已转换：", core.convert_file(args.file, args.out))
        elif cmd == "batch":
            results = core.batch_convert(args.files, args.to, args.out_dir,
                                         recursive=args.recursive,
                                         report_path=args.report)
            for r in results:
                print(("✅ " + r["out"]) if r["ok"]
                      else (f"{'⏭' if r.get('status') == 'skipped' else '❌'} "
                            f"{r['src']}：{r['error']}"))
            ok = sum(1 for r in results if r["ok"])
            print(f"汇总：共 {len(results)} 个，成功 {ok}、"
                  f"失败/跳过 {len(results) - ok}"
                  + (f"；报告：{args.report}" if args.report else ""))
        elif cmd == "recent":
            items = core.recent_list()
            print("\n".join(items) if items else "（暂无最近文件）")
        return 0
    except OfficeError as e:
        print("出错了：", e, file=sys.stderr)
        return 1
    except FileNotFoundError as e:
        print("出错了：文件不存在：", e.filename, file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
