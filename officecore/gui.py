"""小狗办公图形界面（tkinter）：首页/PDF/文档/表格/演示/批量转换。"""
from __future__ import annotations

import threading
from pathlib import Path

from . import core
from .core import OfficeError

LIGHT = {"bg": "#f5f6f8", "fg": "#1c1e21", "panel": "#ffffff", "accent": "#2f7cf6", "muted": "#6b7280"}
DARK = {"bg": "#1e2126", "fg": "#e8eaed", "panel": "#2a2e35", "accent": "#5b9bff", "muted": "#9aa3af"}


def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog, ttk

    root = tk.Tk()
    root.title(f"小狗办公 v{core.VERSION}（无广告·无会员）")
    root.geometry("960x640")
    theme = {"dark": False}
    status = tk.StringVar(value="就绪。文件只在本机处理，不上传。")

    def colors():
        return DARK if theme["dark"] else LIGHT

    def apply_theme():
        c = colors()
        root.configure(bg=c["bg"])
        style = ttk.Style(root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=c["bg"])
        style.configure("TLabel", background=c["bg"], foreground=c["fg"], font=("", 11))
        style.configure("TButton", font=("", 11), padding=6)
        style.configure("Accent.TButton", background=c["accent"], foreground="white", font=("", 11, "bold"))
        style.configure("TNotebook", background=c["bg"])
        style.configure("TNotebook.Tab", font=("", 12), padding=(14, 6))
        for w in text_widgets:
            try:
                w.configure(bg=c["panel"], fg=c["fg"], insertbackground=c["fg"])
            except tk.TclError:
                w.configure(bg=c["panel"], fg=c["fg"])

    text_widgets = []

    def run_async(label, fn, done=None):
        status.set(label + "…")
        def work():
            try:
                result = fn()
            except Exception as e:  # 人话报错，不崩
                root.after(0, lambda: (status.set("出错了"), messagebox.showerror("出错了", str(e))))
                return
            def finish():
                status.set("完成：" + str(result)[:120])
                if done:
                    done(result)
            root.after(0, finish)
        threading.Thread(target=work, daemon=True).start()

    def pick(title, types):
        f = filedialog.askopenfilename(title=title, filetypes=types)
        if f:
            core.recent_add(f)
            refresh_recent()
        return f

    def save_as(title, ext):
        return filedialog.asksaveasfilename(title=title, defaultextension=ext)

    # 顶部栏
    top = ttk.Frame(root)
    top.pack(fill="x", padx=10, pady=8)
    ttk.Label(top, text="🐶 小狗办公", font=("", 16, "bold")).pack(side="left")
    ttk.Label(top, text="  PDF · 文档 · 表格 · 演示").pack(side="left")
    def toggle_theme():
        theme["dark"] = not theme["dark"]
        apply_theme()
    ttk.Button(top, text="深色/浅色", command=toggle_theme).pack(side="right")

    bar = ttk.Frame(root)
    bar.pack(side="bottom", fill="x", padx=10, pady=6)
    ttk.Label(bar, textvariable=status).pack(side="left")
    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=10)

    # ---------- 首页 / 最近
    home = ttk.Frame(nb); nb.add(home, text="首页")
    ttk.Label(home, text="最近文件（双击在系统里打开）", font=("", 12, "bold")).pack(anchor="w", pady=6)
    recent_box = tk.Listbox(home, font=("", 11), height=16)
    recent_box.pack(fill="both", expand=True)
    text_widgets.append(recent_box)

    def refresh_recent():
        recent_box.delete(0, "end")
        for p in core.recent_list():
            recent_box.insert("end", p)

    def open_recent(_e=None):
        sel = recent_box.curselection()
        if not sel:
            return
        import os, subprocess, sys
        p = recent_box.get(sel[0])
        try:
            if sys.platform.startswith("win"):
                os.startfile(p)  # noqa
            elif sys.platform == "darwin":
                subprocess.Popen(["open", p])
            else:
                subprocess.Popen(["xdg-open", p])
        except Exception as e:
            messagebox.showerror("打不开", str(e))
    recent_box.bind("<Double-Button-1>", open_recent)
    refresh_recent()

    # ---------- PDF 工具箱
    pdf_tab = ttk.Frame(nb); nb.add(pdf_tab, text="PDF 工具箱")
    ttk.Label(pdf_tab, text="合并 / 拆分 / 提取 / 旋转 / 压缩 / 水印 / 加密 / 转图片，全部免费无水印",
              font=("", 12, "bold")).pack(anchor="w", pady=6)
    pdf_grid = ttk.Frame(pdf_tab); pdf_grid.pack(fill="x")

    def pdf_one(label, fn, save_ext=".pdf", ask=None):
        def handler():
            src = pick("选择 PDF", [("PDF", "*.pdf")])
            if not src:
                return
            extra = ask() if ask else None
            if ask and extra is None:
                return
            out = save_as("保存到", save_ext) if save_ext else filedialog.askdirectory(title="选择输出文件夹")
            if not out:
                return
            run_async(label, lambda: fn(src, extra, out))
        return handler

    pdf_buttons = [
        ("合并 PDF", lambda: _merge()),
        ("拆分（每页一个）", pdf_one("拆分", lambda s, e, o: core.pdf_split(s, o), save_ext=None)),
        ("提取指定页", pdf_one("提取", lambda s, e, o: core.pdf_extract(s, e, o),
                              ask=lambda: simpledialog.askstring("提取页", "页码，如 1,3,5-8"))),
        ("旋转 90°", pdf_one("旋转", lambda s, e, o: core.pdf_rotate(s, 90, out=o))),
        ("压缩 PDF", pdf_one("压缩", lambda s, e, o: core.pdf_compress(s, o)["out"])),
        ("文字水印", pdf_one("加水印", lambda s, e, o: core.pdf_watermark(s, text=e, out=o),
                            ask=lambda: simpledialog.askstring("水印", "水印文字（英文/数字）"))),
        ("加密（加密码）", pdf_one("加密", lambda s, e, o: core.pdf_encrypt(s, e, o),
                                  ask=lambda: simpledialog.askstring("密码", "设置打开密码", show="*"))),
        ("解密（去密码）", pdf_one("解密", lambda s, e, o: core.pdf_decrypt(s, e, o),
                                  ask=lambda: simpledialog.askstring("密码", "输入原密码", show="*"))),
        ("PDF 转图片", pdf_one("转图片", lambda s, e, o: core.pdf_to_images(s, o), save_ext=None)),
        ("图片转 PDF", lambda: _images_pdf()),
        ("提取 PDF 文字", lambda: _pdf_text()),
        ("PDF 信息", lambda: _pdf_info()),
        ("重排页面", pdf_one("重排", lambda s, e, o: core.pdf_reorder(s, e, o),
                            ask=lambda: simpledialog.askstring("重排", "新页序，如 3,1,2"))),
        ("删除指定页", pdf_one("删页", lambda s, e, o: core.pdf_delete_pages(s, e, o),
                              ask=lambda: simpledialog.askstring("删页", "要删的页，如 2,4-5"))),
        ("加页码", pdf_one("加页码", lambda s, e, o: core.pdf_add_page_numbers(s, o))),
        ("清元数据", pdf_one("清元数据", lambda s, e, o: core.pdf_clean_metadata(s, o))),
        ("加便签批注", lambda: _annotate_note()),
        ("按词高亮", lambda: _markup_text()),
        ("批注清单", lambda: _annotations_list()),
        ("删除批注", lambda: _remove_annotations()),
        ("签名/印章图片盖章", lambda: _stamp_image()),
        ("手写签名", lambda: _handwrite_sign()),
        ("表单字段", lambda: _form_fields()),
        ("填写表单", lambda: _form_fill()),
        ("拍平表单", pdf_one("拍平表单", lambda s, e, o: core.pdf_flatten_form(s, o)["out"])),
        ("真涂黑关键词", pdf_one("真涂黑", lambda s, e, o: (lambda r: f"涂黑 {r['hits']} 处：{r['out']}")(core.pdf_redact_text(s, e, out=o)),
                              ask=lambda: simpledialog.askstring("真涂黑", "要涂黑的关键词（逗号分隔，从内容流真删除）"))),
        ("OCR 体检", lambda: _ocr_status()),
        ("扫描 PDF OCR", pdf_one("OCR", lambda s, e, o: (lambda r: f"OCR 第{r['ocr_pages']}页：{r['out']}（请核对）")(core.pdf_ocr(s, out=o)))),
        ("裁剪 PDF 四边", pdf_one("裁剪", lambda s, e, o: core.pdf_crop(s, out=o, margins_mm=float(e)),
                              ask=lambda: simpledialog.askstring(
                                  "裁剪 PDF", "四边各裁多少 mm？（只改显示框、原文件不动）",
                                  initialvalue="10"))),
        ("去空白页", pdf_one("去空白页",
                          lambda s, e, o: (lambda r: f"保留第{r['kept']}页、删第{r['removed']}页：{r['out']}"
                                           )(core.pdf_remove_blank_pages(s, out=o, threshold_chars=int(e))),
                          ask=lambda: simpledialog.askstring(
                              "去空白页",
                              "字数不超过多少算空白页？\n注意：扫描件没有文字层会被误判为空白"
                              "（整页图片页除外），原文件不动、另存新文件。",
                              initialvalue="5"))),
    ]

    def _merge():
        files = filedialog.askopenfilenames(title="选择要合并的 PDF（至少2个）", filetypes=[("PDF", "*.pdf")])
        if len(files) < 2:
            return
        out = save_as("合并保存到", ".pdf")
        if out:
            run_async("合并", lambda: core.pdf_merge(list(files), out))

    def _images_pdf():
        files = filedialog.askopenfilenames(title="选择图片", filetypes=[("图片", "*.png *.jpg *.jpeg *.bmp *.webp")])
        if not files:
            return
        out = save_as("保存 PDF", ".pdf")
        if out:
            run_async("图片转PDF", lambda: core.images_to_pdf(list(files), out))

    pdf_out = tk.Text(pdf_tab, height=10, font=("", 11))
    pdf_out.pack(fill="both", expand=True, pady=8)
    text_widgets.append(pdf_out)

    def _pdf_text():
        src = pick("选择 PDF", [("PDF", "*.pdf")])
        if src:
            run_async("提取文字", lambda: core.pdf_extract_text(src),
                      done=lambda t: (pdf_out.delete("1.0", "end"), pdf_out.insert("1.0", t)))

    def _pdf_info():
        src = pick("选择 PDF", [("PDF", "*.pdf")])
        if src:
            run_async("读取信息", lambda: core.pdf_info(src),
                      done=lambda d: (pdf_out.delete("1.0", "end"),
                                      pdf_out.insert("1.0", "\n".join(f"{k}：{v}" for k, v in d.items()))))

    def _annotate_note():
        src = pick("选择 PDF", [("PDF", "*.pdf")])
        if not src:
            return
        page = simpledialog.askinteger("便签", "加到第几页", initialvalue=1, minvalue=1)
        if not page:
            return
        text = simpledialog.askstring("便签", "便签内容（可写中文）")
        if not text:
            return
        out = save_as("保存到", ".pdf")
        if out:
            run_async("加便签", lambda: core.pdf_annotate(src, "note", page=page, text=text, out=out))

    def _markup_text():
        src = pick("选择 PDF", [("PDF", "*.pdf")])
        if not src:
            return
        kw = simpledialog.askstring("按词高亮", "要高亮的关键词（扫描件没有文字层会找不到）")
        if not kw:
            return
        out = save_as("保存到", ".pdf")
        if out:
            run_async("按词高亮", lambda: (lambda r: f"标记 {r['hits']} 处：{r['out']}")(
                core.pdf_markup_text(src, kw, out=out)))

    def _annotations_list():
        src = pick("选择 PDF", [("PDF", "*.pdf")])
        if src:
            run_async("读批注", lambda: core.pdf_export_annotations(src),
                      done=lambda t: (pdf_out.delete("1.0", "end"), pdf_out.insert("1.0", t)))

    def _remove_annotations():
        src = pick("选择 PDF", [("PDF", "*.pdf")])
        if not src:
            return
        if not messagebox.askyesno("删除批注", "删除这个 PDF 的全部批注？（原文件不动，另存新文件）"):
            return
        out = save_as("保存到", ".pdf")
        if out:
            run_async("删批注", lambda: (lambda r: f"删除 {r['removed']} 条：{r['out']}")(
                core.pdf_remove_annotations(src, out=out)))

    def _stamp_image():
        src = pick("选择 PDF", [("PDF", "*.pdf")])
        if not src:
            return
        img = filedialog.askopenfilename(title="选择签名/印章图片",
                                         filetypes=[("图片", "*.png *.jpg *.jpeg *.bmp *.webp")])
        if not img:
            return
        remove_white = messagebox.askyesno("去白底", "是白纸上拍的签名/印章吗？选「是」自动去白底变透明")
        out = save_as("保存到（盖最后一页右下）", ".pdf")
        if out:
            run_async("盖章", lambda: (lambda r: f"已盖到第{r['pages']}页：{r['out']}（签名图片，非证书数字签名）")(
                core.pdf_stamp_image(src, img, remove_white=remove_white, out=out)))

    def _handwrite_sign():
        src = pick("选择要签名的 PDF", [("PDF", "*.pdf")])
        if not src:
            return
        win = tk.Toplevel(root)
        win.title("手写签名（鼠标/触控笔书写）")
        canvas = tk.Canvas(win, width=640, height=220, bg="white", cursor="pencil")
        canvas.pack(padx=10, pady=10)
        strokes, current = [], []
        pen = {"color": "#1a3aa0", "width": 4}

        def down(e):
            current.clear(); current.append((e.x, e.y))
        def move(e):
            if current:
                canvas.create_line(current[-1][0], current[-1][1], e.x, e.y,
                                   fill=pen["color"], width=pen["width"], capstyle="round", smooth=True)
                current.append((e.x, e.y))
        def up(_e):
            if current:
                strokes.append(list(current)); current.clear()
        canvas.bind("<ButtonPress-1>", down)
        canvas.bind("<B1-Motion>", move)
        canvas.bind("<ButtonRelease-1>", up)
        bar2 = ttk.Frame(win); bar2.pack(fill="x", padx=10, pady=6)
        for label, col in [("蓝笔", "#1a3aa0"), ("黑笔", "#111111"), ("红笔", "#c02020")]:
            ttk.Button(bar2, text=label,
                       command=lambda c=col: pen.update(color=c)).pack(side="left", padx=3)
        def undo_stroke():
            if strokes:
                strokes.pop()
                canvas.delete("all")
                for st in strokes:
                    for a, b in zip(st, st[1:]):
                        canvas.create_line(a[0], a[1], b[0], b[1], fill=pen["color"],
                                           width=pen["width"], capstyle="round")
        ttk.Button(bar2, text="撤销一笔", command=undo_stroke).pack(side="left", padx=3)
        ttk.Button(bar2, text="清空", command=lambda: (strokes.clear(), canvas.delete("all"))).pack(side="left", padx=3)
        def confirm():
            if not strokes:
                messagebox.showinfo("手写签名", "先在白板上写签名")
                return
            out = save_as("签名后保存 PDF（盖最后一页右下）", ".pdf")
            if not out:
                return
            sig_dir = Path.home() / ".puppy-office"
            sig = sig_dir / "signature.png"
            try:
                core.strokes_to_png(strokes, sig, color=pen["color"], line_width=pen["width"])
            except Exception as e:
                messagebox.showerror("出错了", str(e)); return
            win.destroy()
            run_async("手写签名盖章", lambda: (lambda r: f"已签到第{r['pages']}页：{r['out']}（签名图片已存 {sig} 可复用）")(
                core.pdf_stamp_image(src, sig, out=out)))
        ttk.Button(bar2, text="盖到最后一页", style="Accent.TButton", command=confirm).pack(side="right", padx=3)

    def _form_fields():
        src = pick("选择 PDF 表单", [("PDF", "*.pdf")])
        if src:
            run_async("读表单", lambda: core.pdf_form_fields(src),
                      done=lambda fs: (pdf_out.delete("1.0", "end"), pdf_out.insert(
                          "1.0", "\n".join(f"{f['name']}（{f['type']}）= {f['value']}"
                                            + (f" 选项：{'/'.join(f['options'])}" if f["options"] else "")
                                            for f in fs) or "这个 PDF 没有可填写的表单字段")))

    def _form_fill():
        src = pick("选择 PDF 表单", [("PDF", "*.pdf")])
        if not src:
            return
        try:
            fields = core.pdf_form_fields(src)
        except Exception as e:
            messagebox.showerror("出错了", str(e)); return
        if not fields:
            messagebox.showinfo("填写表单", "这个 PDF 没有可填写的表单字段")
            return
        values = {}
        for f in fields:
            hint = f"（选项：{'/'.join(f['options'])}）" if f["options"] else ""
            if f["type"] == "button":
                values[f["name"]] = messagebox.askyesno("填写表单", f"勾选「{f['name']}」吗？")
            else:
                v = simpledialog.askstring("填写表单", f"{f['name']}{hint}",
                                           initialvalue=f["value"])
                if v is None:
                    return
                values[f["name"]] = v
        flatten = messagebox.askyesno("拍平", "拍平吗？拍平后对方不能再改（否=保留可填写）")
        out = save_as("保存填写后的 PDF", ".pdf")
        if out:
            run_async("填写表单", lambda: (lambda r: f"已填写：{r['out']}")(
                core.pdf_fill_form(src, values, out=out, flatten=flatten)))

    def _ocr_status():
        st = core.ocr_status()
        pdf_out.delete("1.0", "end")
        pdf_out.insert("1.0",
            f"Tesseract：{st['tesseract'] or '未安装'}\n版本：{st['version']}\n"
            f"语言包：{'、'.join(st['languages']) or '无'}\n"
            f"中文 chi_sim：{'有' if st['has_chinese'] else '没有（中文 OCR 会失败）'}\n"
            "安装：Windows 装 UB-Mannheim 版 tesseract 并勾选 Chinese (Simplified)；"
            "macOS: brew install tesseract tesseract-lang；"
            "Ubuntu: sudo apt install tesseract-ocr tesseract-ocr-chi-sim")
        status.set("OCR 体检完成")

    for i, (label, handler) in enumerate(pdf_buttons):
        ttk.Button(pdf_grid, text=label, command=handler).grid(
            row=i // 4, column=i % 4, sticky="ew", padx=4, pady=4)
    for c in range(4):
        pdf_grid.columnconfigure(c, weight=1)

    # ---------- 文档编辑
    doc_tab = ttk.Frame(nb); nb.add(doc_tab, text="文档")
    doc_bar = ttk.Frame(doc_tab); doc_bar.pack(fill="x", pady=4)
    doc_path = {"p": None}
    editor = tk.Text(doc_tab, font=("", 12), undo=True, wrap="word")
    editor.pack(fill="both", expand=True)
    text_widgets.append(editor)

    def doc_open():
        src = pick("打开文档", [("文档", "*.txt *.md *.docx *.odt"), ("全部", "*.*")])
        if not src:
            return
        try:
            text = (core.docx_to_text(src, markdown=True) if src.lower().endswith(".docx")
                    else core.odt_to_text(src, markdown=True) if src.lower().endswith(".odt")
                    else core.read_text_file(src))
        except Exception as e:
            messagebox.showerror("打不开", str(e)); return
        editor.delete("1.0", "end"); editor.insert("1.0", text)
        doc_path["p"] = src if not src.lower().endswith((".docx", ".odt")) else None
        status.set(f"已打开 {Path(src).name}，{core.text_stats(text)['chars']} 字")

    def doc_save():
        out = doc_path["p"] or save_as("保存文档", ".txt")
        if not out:
            return
        Path(out).write_text(editor.get("1.0", "end-1c"), encoding="utf-8")
        doc_path["p"] = out
        core.recent_add(out); refresh_recent()
        status.set(f"已保存 {out}")

    def doc_export(ext):
        out = save_as("导出", ext)
        if not out:
            return
        text = editor.get("1.0", "end-1c")
        if ext == ".html":
            fn = lambda: Path(out).write_text(core.md_to_html(text, Path(out).stem), encoding="utf-8") or out
        elif ext == ".docx":
            fn = lambda: core.text_to_docx(text, out)
        elif ext == ".odt":
            fn = lambda: core.md_to_odt(text, out, title=Path(out).stem)
        else:
            fn = lambda: core.text_to_pdf(text, out)
        run_async("导出", fn)

    def doc_find_replace():
        find = simpledialog.askstring("查找替换", "查找内容")
        if not find:
            return
        repl = simpledialog.askstring("查找替换", f"把「{find}」替换为")
        if repl is None:
            return
        text, n = core.find_replace(editor.get("1.0", "end-1c"), find, repl)
        editor.delete("1.0", "end"); editor.insert("1.0", text)
        status.set(f"替换了 {n} 处")

    def doc_template():
        names = [t["name"] for t in core.template_list()]
        name = simpledialog.askstring("模板", "模板：" + "、".join(names),
                                      initialvalue=names[0])
        if not name:
            return
        try:
            text = core.template_render(name.strip())
        except Exception as e:
            messagebox.showerror("出错了", str(e)); return
        if editor.get("1.0", "end-1c").strip() and not messagebox.askyesno(
                "模板", "编辑区已有内容，用模板替换吗？"):
            return
        editor.delete("1.0", "end"); editor.insert("1.0", text)
        doc_path["p"] = None
        status.set(f"已载入模板「{name}」，把 {{{{占位符}}}} 改成你的内容，导出 Word 即有排版")

    def doc_lint_gui():
        issues = core.doc_lint(editor.get("1.0", "end-1c"))
        messagebox.showinfo("文档体检", "\n".join(
            f"第{i['line']}行 [{i['kind']}] {i['detail']}" for i in issues)
            if issues else "体检通过，没有发现问题")

    def doc_insert(snippet):
        editor.insert("insert", snippet)
        editor.focus_set()

    for label, handler in [("打开", doc_open), ("保存", doc_save),
                           ("模板", doc_template),
                           ("文档体检", doc_lint_gui),
                           ("导出 HTML", lambda: doc_export(".html")),
                           ("导出 Word", lambda: doc_export(".docx")),
                           ("导出 ODT", lambda: doc_export(".odt")),
                           ("导出 PDF", lambda: doc_export(".pdf")),
                           ("查找替换", doc_find_replace),
                           ("字数统计", lambda: messagebox.showinfo(
                               "字数统计", "\n".join(f"{k}：{v}" for k, v in
                                                     core.text_stats(editor.get("1.0", "end-1c")).items())))]:
        ttk.Button(doc_bar, text=label, command=handler).pack(side="left", padx=3)
    fmt_bar = ttk.Frame(doc_tab); fmt_bar.pack(fill="x", pady=2)
    ttk.Label(fmt_bar, text="排版（插入标记，导出 Word/HTML 生效）：").pack(side="left")
    for label, snippet in [("标题", "\n# 标题\n"), ("小节", "\n## 小节\n"),
                           ("粗体", "**重点**"), ("斜体", "*强调*"),
                           ("列表", "\n- 要点\n"), ("任务", "\n- [ ] 待办\n"),
                           ("表格", "\n| 列一 | 列二 |\n| --- | --- |\n| 值 | 值 |\n"),
                           ("引用", "\n> 引用\n"), ("目录", "\n[TOC]\n")]:
        ttk.Button(fmt_bar, text=label,
                   command=lambda sn=snippet: doc_insert(sn)).pack(side="left", padx=2)
    # 审阅/比较/页面设置（v1.4，学 LibreOffice/WPS 审阅窗格与页面设置分组）
    review_bar = ttk.Frame(doc_tab); review_bar.pack(fill="x", pady=2)
    ttk.Label(review_bar, text="审阅：").pack(side="left")

    def _show_text(title, text):
        win = tk.Toplevel(root); win.title(title); win.geometry("720x520")
        box = tk.Text(win, font=("", 11), wrap="word")
        box.pack(fill="both", expand=True); box.insert("1.0", text)
        text_widgets.append(box); apply_theme()

    def doc_compare():
        old = pick("选择旧版文档", [("文档", "*.docx *.odt *.txt *.md *.pdf")])
        if not old:
            return
        new = pick("选择新版文档", [("文档", "*.docx *.odt *.txt *.md *.pdf")])
        if not new:
            return
        run_async("文档比较", lambda: core.format_compare(
            core.compare_documents(old, new)),
            done=lambda t: _show_text("文档比较（段落级增/删/改）", t))

    def doc_review():
        src = pick("选择要看修订/批注的文件",
                   [("文档", "*.docx *.odt *.ods *.xlsx *.pptx *.pdf")])
        if not src:
            return
        run_async("提取修订/批注", lambda: core.format_review(
            core.document_review(src)),
            done=lambda t: _show_text("修订/批注清单", t))

    def doc_page_setup():
        paper = simpledialog.askstring(
            "页面设置", "纸张 A3/A4/A5/B5/Letter/Legal", initialvalue="A4")
        if not paper:
            return
        orient = simpledialog.askstring(
            "页面设置", "方向 portrait 纵向 / landscape 横向", initialvalue="portrait")
        if not orient:
            return
        margin = simpledialog.askfloat("页面设置", "四边边距（mm）", initialvalue=20)
        if margin is None:
            return
        try:
            data = core.print_preview_data(
                text=editor.get("1.0", "end-1c"), paper=paper.strip(),
                orientation=orient.strip(), margins_mm=margin)
        except Exception as e:
            messagebox.showerror("页面设置不对", str(e)); return
        messagebox.showinfo(
            "打印预览数据（估算）",
            f"{data['paper']} {data['orientation']} "
            f"{data['width_mm']}x{data['height_mm']}mm，边距 {data['margins_mm']}\n"
            f"正文区 {data['content_width_mm']}x{data['content_height_mm']}mm，"
            f"约 {data['chars_per_line_est']} 字/行、{data['lines_per_page']} 行/页\n"
            f"全文约 {data['lines_est']} 行、估算 {data['pages_est']} 页\n"
            + ("\n".join(data["warnings"]) + "\n" if data["warnings"] else "")
            + data["note"])

    def doc_macro_scan():
        src = pick("选择文件检测宏（只检测不执行）", [("全部", "*.*")])
        if not src:
            return
        r = core.macro_scan(src)
        messagebox.showinfo("宏检测", f"{r['note']}\n{r['policy']}")

    for label, handler in [("文档比较", doc_compare), ("修订/批注清单", doc_review),
                           ("页面设置/打印预览", doc_page_setup),
                           ("宏检测（不执行）", doc_macro_scan)]:
        ttk.Button(review_bar, text=label, command=handler).pack(side="left", padx=3)
    root.bind("<Control-s>", lambda _e: doc_save())

    # ---------- 表格
    sheet_tab = ttk.Frame(nb); nb.add(sheet_tab, text="表格")
    sheet_bar = ttk.Frame(sheet_tab); sheet_bar.pack(fill="x", pady=4)
    sheet_text = tk.Text(sheet_tab, font=("Consolas", 11), wrap="none")
    sheet_text.pack(fill="both", expand=True)
    text_widgets.append(sheet_text)
    sheet_rows = {"rows": []}

    def _sheet_current_rows():
        return [line.split(",") for line in sheet_text.get("1.0", "end-1c").splitlines()
                if line.strip()]

    def _sheet_show(rows, note=""):
        sheet_rows["rows"] = rows
        shown = core.evaluate_table(rows)
        sheet_text.delete("1.0", "end")
        sheet_text.insert("1.0", "\n".join(",".join(r) for r in shown))
        report = core.table_formula_report(rows)
        stats = core.table_stats(shown)
        status.set(f"{note}{len(rows)} 行；" +
                   (f"{report['formulas']} 个公式已求值" +
                    (f"，出错 {report['errors']}" if report["errors"] else "") + "；"
                    if report["formulas"] else "") +
                   "；".join(f"{s['column']} 合计={s['sum']} 平均={s['average']}"
                             for s in stats if s["numbers"]))

    def sheet_open():
        src = pick("打开表格", [("表格", "*.csv *.xlsx *.ods")])
        if not src:
            return
        try:
            rows = core.read_table(src)
        except Exception as e:
            messagebox.showerror("打不开", str(e)); return
        _sheet_show(rows, note=f"{Path(src).name}：")

    def sheet_save():
        out = save_as("保存为 CSV", ".csv")
        if not out:
            return
        rows = [line.split(",") for line in sheet_text.get("1.0", "end-1c").splitlines()]
        core.write_csv_rows(rows, out)
        status.set(f"已保存 {out}")

    def sheet_save_xlsx():
        out = save_as("保存为 xlsx（=开头的格存为公式+缓存值）", ".xlsx")
        if out:
            run_async("保存xlsx", lambda: core.rows_to_xlsx(_sheet_current_rows(), out))

    def sheet_formula():
        expr = formula_var.get().strip()
        if not expr:
            messagebox.showinfo("公式", "先在公式框输入，如 =SUM(B2:B5) 或 =IF(B2>=60,\"及格\",\"不及格\")")
            return
        try:
            value = core.evaluate_formula(expr, _sheet_current_rows())
            status.set(f"{expr} = {core.format_cell_value(value)}")
        except Exception as e:
            messagebox.showerror("公式出错", str(e))

    def sheet_chart():
        rows = _sheet_current_rows()
        if len(rows) < 2:
            messagebox.showinfo("图表", "先打开或输入表格（第一行表头）")
            return
        kind = simpledialog.askstring("图表类型", "bar柱状 / hbar条形 / line折线 / pie饼图",
                                      initialvalue="bar")
        if not kind:
            return
        label = simpledialog.askstring("分类列", f"分类列（表头：{'、'.join(rows[0])}）",
                                       initialvalue=rows[0][0] if rows[0] else "1")
        if not label:
            return
        values = simpledialog.askstring("数值列", "数值列，逗号分隔（留空自动找）", initialvalue="")
        out = save_as("保存图表 PNG", ".png")
        if out:
            run_async("画图表", lambda: core.chart_to_png(
                rows, kind=kind, label_col=label, value_cols=values or None, out=out))

    def sheet_group():
        rows = _sheet_current_rows()
        if len(rows) < 2:
            messagebox.showinfo("分组汇总", "先打开或输入表格（第一行表头）")
            return
        by = simpledialog.askstring("分组汇总", f"按哪列分组（表头：{'、'.join(rows[0])}）",
                                    initialvalue=rows[0][0] if rows[0] else "")
        if not by:
            return
        value = simpledialog.askstring("分组汇总", "对哪列求和（留空只计数）", initialvalue="")
        try:
            result = core.group_summary(rows, by, value or None,
                                        "sum" if value else "count")
        except Exception as e:
            messagebox.showerror("出错了", str(e)); return
        _sheet_show(result, note="分组汇总：")

    def sheet_sort():
        rows = _sheet_current_rows()
        if len(rows) < 2:
            messagebox.showinfo("排序", "先打开或输入表格（第一行表头）")
            return
        by = simpledialog.askstring("排序", f"按哪列排序（表头：{'、'.join(rows[0])}）",
                                    initialvalue=rows[0][0] if rows[0] else "")
        if not by:
            return
        desc = messagebox.askyesno("排序", "从大到小排吗？（否=从小到大）")
        try:
            _sheet_show(core.sort_rows(rows, by, descending=desc), note="已排序：")
        except Exception as e:
            messagebox.showerror("出错了", str(e))

    def sheet_pivot():
        rows = _sheet_current_rows()
        if len(rows) < 2:
            messagebox.showinfo("交叉透视", "先打开或输入表格（第一行表头）")
            return
        row_col = simpledialog.askstring("交叉透视", f"行维度列（表头：{'、'.join(rows[0])}）",
                                         initialvalue=rows[0][0])
        if not row_col:
            return
        col_col = simpledialog.askstring("交叉透视", "列维度列", initialvalue=rows[0][1] if len(rows[0]) > 1 else "")
        if not col_col:
            return
        value = simpledialog.askstring("交叉透视", "数值列（留空计数）", initialvalue="")
        try:
            _sheet_show(core.pivot_table(rows, row_col, col_col, value or None,
                                         "sum" if value else "count"), note="交叉透视：")
        except Exception as e:
            messagebox.showerror("出错了", str(e))

    def sheet_dedupe():
        rows = _sheet_current_rows()
        result = core.dedupe_rows(rows)
        _sheet_show(result, note=f"去重删掉 {len(rows) - len(result)} 行：")

    def sheet_profile():
        rows = _sheet_current_rows()
        if len(rows) < 2:
            messagebox.showinfo("数据体检", "先打开或输入表格")
            return
        lines = [f"{p['column']}：{p['type']}，非空 {p['non_empty']}/{p['rows']}，"
                 f"唯一 {p['unique']}，重复 {p['duplicates']}"
                 + (f"，范围 {p['min']}~{p['max']} 平均 {p['average']}" if p["min"] is not None else "")
                 for p in core.table_profile(rows)]
        messagebox.showinfo("数据体检", "\n".join(lines))

    def sheet_styled():
        out = save_as("保存美化 xlsx（表头样式/冻结/筛选/色阶）", ".xlsx")
        if out:
            run_async("美化导出", lambda: core.rows_to_xlsx_styled(_sheet_current_rows(), out))

    ttk.Button(sheet_bar, text="打开 csv/xlsx/ods", command=sheet_open).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="保存为 CSV", command=sheet_save).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="保存为 xlsx", command=sheet_save_xlsx).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="导出图表 PNG", command=sheet_chart).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="分组汇总", command=sheet_group).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="按列排序", command=sheet_sort).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="交叉透视", command=sheet_pivot).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="去重", command=sheet_dedupe).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="数据体检", command=sheet_profile).pack(side="left", padx=3)
    ttk.Button(sheet_bar, text="美化 xlsx", command=sheet_styled).pack(side="left", padx=3)

    def sheet_save_ods():
        out = save_as("保存为 ods（=开头的格存为公式+缓存值）", ".ods")
        if out:
            run_async("保存ods", lambda: core.rows_to_ods(_sheet_current_rows(), out))
    ttk.Button(sheet_bar, text="保存为 ods", command=sheet_save_ods).pack(side="left", padx=3)
    formula_bar = ttk.Frame(sheet_tab); formula_bar.pack(fill="x", pady=2)
    ttk.Label(formula_bar, text="公式：").pack(side="left")
    formula_var = tk.StringVar(value="=SUM(B2:B5)")
    ttk.Entry(formula_bar, textvariable=formula_var, width=52).pack(side="left", padx=3)
    ttk.Button(formula_bar, text="求值", style="Accent.TButton",
               command=sheet_formula).pack(side="left", padx=3)
    ttk.Label(formula_bar, text="支持 SUM/AVERAGE/COUNTIF/IF/VLOOKUP 等，格里写 =公式 打开自动算").pack(side="left")

    # ---------- 演示
    ppt_tab = ttk.Frame(nb); nb.add(ppt_tab, text="演示")
    ppt_bar = ttk.Frame(ppt_tab); ppt_bar.pack(fill="x", pady=4)
    ppt_text = tk.Text(ppt_tab, font=("", 12), wrap="word")
    ppt_text.pack(fill="both", expand=True)
    text_widgets.append(ppt_text)

    def ppt_open():
        src = pick("打开演示", [("PPT", "*.pptx")])
        if not src:
            return
        run_async("读大纲", lambda: core.outline_to_md(core.pptx_outline(src)),
                  done=lambda t: (ppt_text.delete("1.0", "end"), ppt_text.insert("1.0", t)))

    def slideshow():
        files = filedialog.askopenfilenames(title="选择幻灯图片", filetypes=[("图片", "*.png *.gif *.jpg *.jpeg")])
        if not files:
            return
        win = tk.Toplevel(root)
        win.title("幻灯播放（点击/空格下一张）")
        label = tk.Label(win)
        label.pack(fill="both", expand=True)
        state = {"i": 0, "img": None}

        def show():
            p = files[state["i"] % len(files)]
            try:
                from PIL import Image, ImageTk
                im = Image.open(p)
                im.thumbnail((1100, 750))
                state["img"] = ImageTk.PhotoImage(im)
            except Exception:
                state["img"] = tk.PhotoImage(file=p)
            label.configure(image=state["img"])
            win.title(f"幻灯 {state['i'] % len(files) + 1}/{len(files)} {Path(p).name}")
        def nxt(_e=None):
            state["i"] += 1
            show()
        label.bind("<Button-1>", nxt)
        win.bind("<space>", nxt)
        show()

    ttk.Button(ppt_bar, text="打开 pptx 看大纲", command=ppt_open).pack(side="left", padx=3)
    ttk.Button(ppt_bar, text="图片幻灯播放", command=slideshow).pack(side="left", padx=3)

    def ppt_create():
        text = ppt_text.get("1.0", "end-1c").strip()
        if not text:
            ppt_text.insert("1.0", "# 汇报标题\n副标题\n\n## 第一部分\n- 要点一\n- 要点二\n> 演讲备注\n\n## 第二部分\n- 要点\n")
            status.set("已填示例大纲，改好后再点「大纲生成演示」")
            return
        theme = simpledialog.askstring("主题", "blue 蓝 / dark 深色 / green 绿 / orange 橙",
                                       initialvalue="blue")
        if not theme:
            return
        out = save_as("保存演示 pptx", ".pptx")
        if out:
            run_async("生成演示", lambda: core.outline_to_pptx(text, out, theme=theme.strip()))

    def ppt_replace():
        src = pick("打开演示", [("PPT", "*.pptx")])
        if not src:
            return
        find = simpledialog.askstring("全稿替换", "查找内容")
        if not find:
            return
        repl = simpledialog.askstring("全稿替换", f"把「{find}」替换为")
        if repl is None:
            return
        out = save_as("保存替换后的演示", ".pptx")
        if out:
            run_async("全稿替换", lambda: (lambda r: f"替换 {r['replaced']} 处：{r['out']}")(
                core.pptx_replace_text(src, find, repl, out=out)))

    ttk.Button(ppt_bar, text="大纲生成演示", style="Accent.TButton",
               command=ppt_create).pack(side="left", padx=3)
    ttk.Button(ppt_bar, text="全稿查找替换", command=ppt_replace).pack(side="left", padx=3)
    ttk.Label(ppt_tab, text="大纲格式：# 演示标题，## 每页标题，- 要点（缩进分级），> 演讲备注",
              ).pack(anchor="w", pady=4)

    # ---------- 批量转换
    batch_tab = ttk.Frame(nb); nb.add(batch_tab, text="批量转换")
    ttk.Label(batch_tab, text="选多个文件 → 选目标格式 → 选输出文件夹，单个失败不影响其他",
              font=("", 12, "bold")).pack(anchor="w", pady=6)
    batch_bar = ttk.Frame(batch_tab); batch_bar.pack(fill="x")
    target_var = tk.StringVar(value=".pdf")
    ttk.Label(batch_bar, text="转成：").pack(side="left")
    ttk.Combobox(batch_bar, textvariable=target_var, width=10,
                 values=[".pdf", ".txt", ".md", ".html", ".docx", ".odt", ".csv", ".xlsx", ".ods", ".pptx"]).pack(side="left", padx=4)
    batch_out = tk.Text(batch_tab, height=14, font=("", 11))
    batch_out.pack(fill="both", expand=True, pady=8)
    text_widgets.append(batch_out)

    def do_batch():
        files = filedialog.askopenfilenames(title="选择要转换的文件")
        if not files:
            return
        out_dir = filedialog.askdirectory(title="输出到文件夹")
        if not out_dir:
            return
        run_async("批量转换", lambda: core.batch_convert(list(files), target_var.get(), out_dir),
                  done=lambda rs: (batch_out.delete("1.0", "end"), batch_out.insert(
                      "1.0", "\n".join(("✅ " + r["out"]) if r["ok"] else f"❌ {r['src']}：{r['error']}"
                                       for r in rs))))
    ttk.Button(batch_bar, text="选择文件并转换", style="Accent.TButton", command=do_batch).pack(side="left", padx=6)

    def do_batch_dir():
        src_dir = filedialog.askdirectory(title="选择要批量转换的文件夹")
        if not src_dir:
            return
        out_dir = filedialog.askdirectory(title="输出到文件夹（不覆盖源文件）")
        if not out_dir:
            return
        recursive = messagebox.askyesno("批量转换", "包含子文件夹吗？（保留子路径）")
        report = str(Path(out_dir) / "批量转换报告.md")
        run_async("批量转换", lambda: core.batch_convert(
            [src_dir], target_var.get(), out_dir, recursive=recursive,
            report_path=report),
            done=lambda rs: (batch_out.delete("1.0", "end"), batch_out.insert(
                "1.0", core.batch_convert_report(rs) + f"\n报告已存：{report}")))
    ttk.Button(batch_bar, text="选择文件夹转换", command=do_batch_dir).pack(side="left", padx=6)
    ttk.Label(batch_tab, text="失败单个隔离、汇总报告、不覆盖源文件；odt/ods 与 docx/xlsx 可互转",
              ).pack(anchor="w", pady=4)

    apply_theme()
    root.mainloop()


if __name__ == "__main__":
    run_gui()
