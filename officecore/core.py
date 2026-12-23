"""小狗办公核心：PDF 工具箱 / 文档 / 表格 / 演示 / 批量转换。

设计：标准库优先。docx/xlsx/pptx 本质是 zip+xml，用标准库解析，
无第三方依赖也能读；PDF 页级操作需要 pypdf，缺失时给出人话提示。
无广告、无捆绑、无弹窗、无会员套路，文件只在本机处理。
"""
from __future__ import annotations

import csv
import difflib
import math
import html
import io
import json
import os
import re
import shutil
import statistics
import subprocess
import zipfile
from datetime import date
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

VERSION = "1.5.0"


class OfficeError(Exception):
    """给用户看的人话错误。"""


def _need(module: str, pip_name: str):
    try:
        import importlib
        return importlib.import_module(module)
    except ImportError:
        raise OfficeError(
            f"这个功能需要安装 {pip_name}：pip install {pip_name}（打包版已自带）"
        ) from None


def _import_pymupdf():
    """PyMuPDF 新版模块名 pymupdf，旧版 fitz；都没有返回 None（优雅降级）。"""
    for name in ("pymupdf", "fitz"):
        try:
            import importlib
            return importlib.import_module(name)
        except ImportError:
            continue
    return None


def _out_path(src: Path, out, suffix: str) -> Path:
    if out:
        return Path(out)
    return src.with_name(src.stem + suffix)


def _unique(p: Path) -> Path:
    if not p.exists():
        return p
    for i in range(1, 1000):
        q = p.with_name(f"{p.stem}({i}){p.suffix}")
        if not q.exists():
            return q
    raise OfficeError(f"同名文件太多：{p}")


# ---------------------------------------------------------------- 页码解析
def parse_pages(spec: str, total: int) -> list[int]:
    """'1,3,5-8' -> [0,2,4,5,6,7]（0 起）。空/'all' 表示全部。

    v1.5 学 Stirling-PDF 页码表达式：odd/even/奇数页/偶数页、2n-1（奇数页）、
    2n（偶数页），也可与普通页码混写如 'odd,2'、'1,even'。"""
    spec = (spec or "").strip().lower()
    if spec in ("", "all", "全部"):
        return list(range(total))
    pages: list[int] = []
    for part in re.split(r"[,，\s]+", spec):
        if not part:
            continue
        if part in ("odd", "奇数页", "奇数"):
            pages.extend(range(1, total + 1, 2))
            continue
        if part in ("even", "偶数页", "偶数"):
            pages.extend(range(2, total + 1, 2))
            continue
        m = re.fullmatch(r"(\d*)n([+-]\d+)?", part)
        if m:  # 页码表达式：n / 2n / 2n-1 / 2n+1 / 3n（n 从 1 起）
            coef = int(m.group(1)) if m.group(1) else 1
            offset = int(m.group(2)) if m.group(2) else 0
            if coef < 1:
                raise OfficeError(f"页码表达式不对：{part}（例：2n-1 奇数页、2n 偶数页）")
            n = 1
            while coef * n + offset <= total:
                if coef * n + offset >= 1:
                    pages.append(coef * n + offset)
                n += 1
            continue
        m = re.fullmatch(r"(\d+)-(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            pages.extend(range(a, b + 1))
        elif part.isdigit():
            pages.append(int(part))
        else:
            raise OfficeError(f"页码格式不对：{part}（例：1,3,5-8、odd 奇数页、even 偶数页、2n-1）")
    bad = [p for p in pages if p < 1 or p > total]
    if bad:
        raise OfficeError(f"页码超出范围：{bad}，这个 PDF 共 {total} 页")
    seen, out = set(), []
    for p in pages:
        if p not in seen:
            seen.add(p)
            out.append(p - 1)
    return out


# ---------------------------------------------------------------- PDF
def _reader(path, password=None):
    pypdf = _need("pypdf", "pypdf")
    try:
        r = pypdf.PdfReader(str(path))
    except Exception as e:
        raise OfficeError(f"打不开 PDF（文件可能损坏）：{Path(path).name}（{e}）") from None
    if r.is_encrypted:
        if not password:
            raise OfficeError("这个 PDF 有密码，请提供密码")
        if not r.decrypt(password):
            raise OfficeError("密码不对，解不开这个 PDF")
    return r


def _write_pdf(writer, out: Path) -> Path:
    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, "wb") as f:
        writer.write(f)
    return out


def pdf_info(path, password=None) -> dict:
    r = _reader(path, password)
    meta = r.metadata or {}
    sizes = []
    for pg in r.pages[:5]:
        box = pg.mediabox
        sizes.append([round(float(box.width)), round(float(box.height))])
    return {
        "file": str(path), "pages": len(r.pages), "encrypted": bool(r.is_encrypted),
        "title": getattr(meta, "title", None), "author": getattr(meta, "author", None),
        "page_sizes_pt": sizes, "size_bytes": Path(path).stat().st_size,
    }


def pdf_merge(inputs, out) -> Path:
    pypdf = _need("pypdf", "pypdf")
    if len(inputs) < 2:
        raise OfficeError("合并至少需要 2 个 PDF")
    w = pypdf.PdfWriter()
    for src in inputs:
        for pg in _reader(src).pages:
            w.add_page(pg)
    return _write_pdf(w, Path(out))


def pdf_extract(path, pages_spec, out, password=None) -> Path:
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    idx = parse_pages(pages_spec, len(r.pages))
    if not idx:
        raise OfficeError("没有选中任何页")
    w = pypdf.PdfWriter()
    for i in idx:
        w.add_page(r.pages[i])
    return _write_pdf(w, Path(out))


def pdf_split(path, out_dir, password=None) -> list[Path]:
    """每页拆成一个 PDF。"""
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = Path(path).stem
    results = []
    for i, pg in enumerate(r.pages, 1):
        w = pypdf.PdfWriter()
        w.add_page(pg)
        results.append(_write_pdf(w, out_dir / f"{stem}-第{i}页.pdf"))
    return results


def pdf_rotate(path, degrees, pages_spec="", out=None, password=None) -> Path:
    pypdf = _need("pypdf", "pypdf")
    if degrees % 90:
        raise OfficeError("旋转角度必须是 90 的倍数（90/180/270）")
    r = _reader(path, password)
    idx = set(parse_pages(pages_spec, len(r.pages)))
    w = pypdf.PdfWriter()
    for i, pg in enumerate(r.pages):
        if i in idx:
            pg.rotate(degrees)
        w.add_page(pg)
    return _write_pdf(w, _out_path(Path(path), out, "-旋转.pdf"))


def pdf_compress(path, out=None, password=None) -> dict:
    """压缩内容流并去重对象。诚实说明：对已压缩/图片型 PDF 效果有限。"""
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    w = pypdf.PdfWriter()
    for pg in r.pages:
        try:
            pg.compress_content_streams()
        except Exception:
            pass
        w.add_page(pg)
    try:
        w.compress_identical_objects(remove_identicals=True, remove_orphans=True)
    except Exception:
        pass
    dst = _write_pdf(w, _out_path(Path(path), out, "-压缩.pdf"))
    before, after = Path(path).stat().st_size, dst.stat().st_size
    return {"out": str(dst), "before": before, "after": after,
            "saved_percent": round(100 * (1 - after / before), 1) if before else 0}


def _text_overlay_pdf(text: str, width: float, height: float) -> bytes:
    """生成一页带斜向水印文字的 PDF（标准字体，中文水印建议用图片水印）。"""
    safe = text.replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")
    try:
        safe.encode("latin-1")
    except UnicodeEncodeError:
        raise OfficeError("文字水印暂只支持英文/数字；中文请用图片水印（--image）") from None
    content = (
        f"q 0.75 g BT /F1 42 Tf 0.7071 0.7071 -0.7071 0.7071 "
        f"{width * 0.18:.1f} {height * 0.30:.1f} Tm ({safe}) Tj ET Q"
    ).encode("latin-1")
    objs = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {width:.1f} {height:.1f}] "
        f"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>".encode(),
        b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>",
    ]
    return _assemble_pdf(objs)


def _assemble_pdf(objs: list[bytes]) -> bytes:
    out = io.BytesIO()
    out.write(b"%PDF-1.4\n")
    offsets = []
    for i, body in enumerate(objs, 1):
        offsets.append(out.tell())
        out.write(f"{i} 0 obj\n".encode() + body + b"\nendobj\n")
    xref = out.tell()
    out.write(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode())
    for off in offsets:
        out.write(f"{off:010d} 00000 n \n".encode())
    out.write(f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF".encode())
    return out.getvalue()


def pdf_watermark(path, text=None, image=None, out=None, password=None) -> Path:
    pypdf = _need("pypdf", "pypdf")
    if not text and not image:
        raise OfficeError("请给水印文字或水印图片")
    r = _reader(path, password)
    w = pypdf.PdfWriter()
    for pg in r.pages:
        width, height = float(pg.mediabox.width), float(pg.mediabox.height)
        if image:
            overlay_bytes = images_to_pdf_bytes([image], page=(width, height), fit=0.5)
        else:
            overlay_bytes = _text_overlay_pdf(text, width, height)
        overlay = pypdf.PdfReader(io.BytesIO(overlay_bytes)).pages[0]
        added = w.add_page(pg)
        added.merge_page(overlay)
    return _write_pdf(w, _out_path(Path(path), out, "-水印.pdf"))


def pdf_encrypt(path, password, out=None) -> Path:
    pypdf = _need("pypdf", "pypdf")
    if not password:
        raise OfficeError("加密密码不能为空")
    r = _reader(path)
    w = pypdf.PdfWriter()
    for pg in r.pages:
        w.add_page(pg)
    w.encrypt(password)
    return _write_pdf(w, _out_path(Path(path), out, "-加密.pdf"))


def pdf_decrypt(path, password, out=None) -> Path:
    """去掉自己文件的密码（必须知道原密码）。"""
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    w = pypdf.PdfWriter()
    for pg in r.pages:
        w.add_page(pg)
    return _write_pdf(w, _out_path(Path(path), out, "-解密.pdf"))


def pdf_extract_text(path, password=None) -> str:
    r = _reader(path, password)
    parts = []
    for i, pg in enumerate(r.pages, 1):
        parts.append(f"--- 第{i}页 ---\n" + (pg.extract_text() or ""))
    return "\n".join(parts)


def pdf_to_images(path, out_dir, password=None) -> list[Path]:
    """有 PyMuPDF 时整页渲染成图；没有时提取 PDF 内嵌图片（诚实降级）。"""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = Path(path).stem
    fitz = _import_pymupdf()
    if fitz is not None:
        doc = fitz.open(str(path))
        if doc.needs_pass and not doc.authenticate(password or ""):
            raise OfficeError("密码不对，解不开这个 PDF")
        results = []
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(dpi=150)
            dst = out_dir / f"{stem}-第{i}页.png"
            pix.save(str(dst))
            results.append(dst)
        return results
    r = _reader(path, password)
    results = []
    for i, pg in enumerate(r.pages, 1):
        for j, img in enumerate(pg.images, 1):
            dst = _unique(out_dir / f"{stem}-第{i}页-图{j}{Path(img.name).suffix or '.bin'}")
            dst.write_bytes(img.data)
            results.append(dst)
    if not results:
        raise OfficeError(
            "这个 PDF 里没有内嵌图片；整页转图片需要安装 PyMuPDF：pip install PyMuPDF（打包版已自带）")
    return results


def images_to_pdf_bytes(images, page=None, fit=1.0) -> bytes:
    PIL_Image = _need("PIL.Image", "Pillow")
    buf = io.BytesIO()
    imgs = []
    for src in images:
        im = PIL_Image.open(src).convert("RGB")
        if page:
            tw, th = int(page[0] * fit), int(page[1] * fit)
            im.thumbnail((tw, th))
            canvas = PIL_Image.new("RGB", (int(page[0]), int(page[1])), "white")
            canvas.paste(im, ((canvas.width - im.width) // 2, (canvas.height - im.height) // 2))
            im = canvas
        imgs.append(im)
    if not imgs:
        raise OfficeError("没有图片")
    imgs[0].save(buf, "PDF", save_all=True, append_images=imgs[1:], resolution=150.0)
    return buf.getvalue()


def images_to_pdf(images, out) -> Path:
    data = images_to_pdf_bytes(images)
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(data)
    return out


# ---------------------------------------------------------------- 文档
def read_text_file(path) -> str:
    data = Path(path).read_bytes()
    for enc in ("utf-8-sig", "gb18030", "utf-8"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def text_stats(text: str) -> dict:
    return {
        "chars": len(text), "chars_no_space": len(re.sub(r"\s", "", text)),
        "lines": text.count("\n") + (1 if text else 0),
        "words": len(re.findall(r"[A-Za-z0-9]+|[\u4e00-\u9fff]", text)),
        "paragraphs": len([p for p in re.split(r"\n\s*\n", text) if p.strip()]),
    }


def find_replace(text: str, find: str, replace: str) -> tuple[str, int]:
    if not find:
        raise OfficeError("查找内容不能为空")
    return text.replace(find, replace), text.count(find)


_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
       "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
       "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
       "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def _validate_zip_entries(zf: zipfile.ZipFile) -> None:
    """zip-slip / zip 炸弹防护：只校验条目名与解压规模，绝不 extractall。

    Office/ODF 都是 zip+xml；条目名出现 ../、绝对路径、盘符或反斜杠穿越，
    或条目数/解压总量异常时直接拒绝，避免后续任何解压/落盘被带偏。
    """
    infos = zf.infolist()
    if len(infos) > 10000:
        raise OfficeError("文件内条目过多（疑似异常压缩包），已拒绝打开")
    total = 0
    for info in infos:
        name = info.filename or ""
        parts = re.split(r"[/\\]", name)
        if name.startswith(("/", "\\")) or re.match(r"^[A-Za-z]:", name) or ".." in parts:
            raise OfficeError(f"文件内含不安全路径条目，已拒绝打开：{name}")
        total += max(0, info.file_size)
        if info.file_size > 128 * 1024 * 1024:
            raise OfficeError(f"文件内条目过大，已拒绝打开：{name}")
    if total > 512 * 1024 * 1024:
        raise OfficeError("文件解压后过大（疑似 zip 炸弹），已拒绝打开")


def _safe_xml_fromstring(data: bytes, name: str = "XML"):
    """安全解析不可信 XML：拒绝 DOCTYPE/ENTITY（XXE 与实体扩张/十亿笑声）。

    标准库 ElementTree 本身不解析外部实体，但内部实体扩张仍可耗内存；
    Office/ODF 的正常部件不需要 DTD，故一律拒绝并人话报错。
    """
    if len(data) > 64 * 1024 * 1024:
        raise OfficeError(f"文件部件过大，已拒绝解析：{name}")
    head = data[:4096].lower()
    if b"<!doctype" in head or b"<!entity" in data.lower():
        raise OfficeError(f"文件含 DTD/实体声明（XXE 风险），已拒绝解析：{name}")
    try:
        return ET.fromstring(data)
    except ET.ParseError:
        raise OfficeError(f"文件损坏：{name} 解析失败") from None


def _zip_xml(zf: zipfile.ZipFile, name: str):
    _validate_zip_entries(zf)
    try:
        data = zf.read(name)
    except KeyError:
        raise OfficeError(f"文件结构不完整，缺少 {name}（可能不是有效的 Office 文件）") from None
    return _safe_xml_fromstring(data, name)


def _open_office_zip(path, label: str) -> zipfile.ZipFile:
    try:
        zf = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError):
        raise OfficeError(f"不是有效的 {label} 文件：{Path(path).name}") from None
    try:
        _validate_zip_entries(zf)
    except Exception:
        zf.close()
        raise
    return zf


def _safe_join(base, *parts) -> Path:
    """把 parts 拼到 base 下并确认不穿越（防 ../ 与符号链接逃逸）。"""
    base_resolved = Path(base).resolve()
    target = base_resolved.joinpath(*parts).resolve()
    if target != base_resolved and base_resolved not in target.parents:
        raise OfficeError(f"输出路径不安全（会写到目标目录外）：{target}")
    return target


def docx_to_text(path, markdown=False) -> str:
    """标准库解析 docx：段落、标题样式、列表、粗斜体、表格（md 模式出 md 表格）。"""
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise OfficeError(f"不是有效的 docx 文件：{Path(path).name}") from None
    root = _zip_xml(zf, "word/document.xml")
    lines: list[str] = []
    body = root.find("w:body", _NS)
    if body is None:
        return ""
    def para_text(p, md):
        parts = []
        for run in p.iter(f"{{{_NS['w']}}}r"):
            text = "".join(t.text or "" for t in run.findall("w:t", _NS))
            if not text:
                continue
            if md:
                rpr = run.find("w:rPr", _NS)
                bold = rpr is not None and rpr.find("w:b", _NS) is not None
                italic = rpr is not None and rpr.find("w:i", _NS) is not None
                strike = rpr is not None and rpr.find("w:strike", _NS) is not None
                if bold and italic:
                    text = f"***{text}***"
                elif bold:
                    text = f"**{text}**"
                elif italic:
                    text = f"*{text}*"
                if strike:
                    text = f"~~{text}~~"
            parts.append(text)
        return "".join(parts)
    for child in body:
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            text = para_text(child, markdown)
            style_el = child.find(".//w:pStyle", _NS)
            style = style_el.get(f"{{{_NS['w']}}}val", "") if style_el is not None else ""
            m = re.search(r"Heading\s*([1-6])|标题\s*([1-6])", style, re.I)
            if markdown and re.search(r"Title|标题$", style, re.I) and text.strip() \
                    and not m:
                lines.append("# " + re.sub(r"\*\*(.+)\*\*", r"\1", text))
            elif markdown and m and text.strip():
                level = int(m.group(1) or m.group(2))
                lines.append("#" * level + " " + re.sub(r"\*\*(.+)\*\*", r"\1", text))
            elif markdown and child.find(".//w:numPr", _NS) is not None and text.strip():
                ilvl = child.find(".//w:ilvl", _NS)
                level = int(ilvl.get(f"{{{_NS['w']}}}val", "0")) if ilvl is not None else 0
                lines.append("  " * level + "- " + text)
            else:
                lines.append(text)
        elif tag == "tbl":
            rows = []
            for tr in child.findall("w:tr", _NS):
                cells = [" ".join(para_text(p, markdown)
                                  for p in tc.findall("w:p", _NS)).strip()
                         for tc in tr.findall("w:tc", _NS)]
                rows.append(cells)
            if markdown and rows:
                width = max(len(r) for r in rows)
                for ri, row in enumerate(rows):
                    row = row + [""] * (width - len(row))
                    lines.append("| " + " | ".join(
                        re.sub(r"\*\*(.+)\*\*", r"\1", c) if ri == 0 else c
                        for c in row) + " |")
                    if ri == 0:
                        lines.append("| " + " | ".join(["---"] * width) + " |")
            else:
                lines.extend(" | ".join(r) for r in rows)
    return "\n".join(lines).strip() + "\n"





def md_to_html(md: str, title="文档") -> str:
    """Markdown 子集转 HTML：标题(锚点)/粗斜删/代码/链接/有序无序任务列表/
    引用/表格/分隔线/[TOC] 目录。全部转义防 XSS。"""
    def inline(text):
        line = html.escape(text)
        line = re.sub(r"`([^`]+)`", r"<code>\1</code>", line)
        line = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", line)
        line = re.sub(r"~~(.+?)~~", r"<del>\1</del>", line)
        line = re.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", r"<em>\1</em>", line)
        line = re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)",
                      r'<a href="\2">\1</a>', line)
        return line
    out_lines, list_tag, in_code = [], None, False
    lines = md.splitlines()
    i = 0
    def close_list():
        nonlocal list_tag
        if list_tag:
            out_lines.append(f"</{list_tag}>")
            list_tag = None
    while i < len(lines):
        raw = lines[i]
        stripped = raw.strip()
        if stripped.startswith("```"):
            close_list()
            out_lines.append("</code></pre>" if in_code else "<pre><code>")
            in_code = not in_code
            i += 1
            continue
        if in_code:
            out_lines.append(html.escape(raw))
            i += 1
            continue
        if not stripped:
            close_list()
            i += 1
            continue
        if stripped in ("[TOC]", "[[目录]]", "[目录]"):
            close_list()
            out_lines.append('<nav class="toc"><strong>目录</strong><ul>')
            for entry in doc_toc(md):
                anchor = re.sub(r"\s+", "-", entry["text"])
                out_lines.append(
                    f'<li style="margin-left:{(entry["level"] - 1) * 18}px">'
                    f'<a href="#{html.escape(anchor)}">{html.escape(entry["text"])}</a></li>')
            out_lines.append("</ul></nav>")
            i += 1
            continue
        m = re.match(r"^(#{1,6})\s+(.*)", stripped)
        if m:
            close_list()
            level = len(m.group(1))
            anchor = re.sub(r"\s+", "-", re.sub(r"[*`~]", "", m.group(2)).strip())
            out_lines.append(f'<h{level} id="{html.escape(anchor)}">'
                             f"{inline(m.group(2))}</h{level}>")
            i += 1
            continue
        if re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", stripped):
            close_list()
            out_lines.append("<hr>")
            i += 1
            continue
        if "|" in raw and i + 1 < len(lines) and _is_table_sep(lines[i + 1]):
            close_list()
            header = _split_table_row(raw)
            aligns = ["center" if c.startswith(":") and c.endswith(":")
                      else "right" if c.endswith(":") else "left"
                      for c in _split_table_row(lines[i + 1])]
            i += 2
            rows = []
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows.append(_split_table_row(lines[i]))
                i += 1
            out_lines.append("<table><thead><tr>" + "".join(
                f'<th style="text-align:{aligns[ci] if ci < len(aligns) else "left"}">'
                f"{inline(c)}</th>" for ci, c in enumerate(header)) + "</tr></thead>")
            out_lines.append("<tbody>")
            for row in rows:
                out_lines.append("<tr>" + "".join(
                    f'<td style="text-align:{aligns[ci] if ci < len(aligns) else "left"}">'
                    f"{inline(c)}</td>" for ci, c in enumerate(row)) + "</tr>")
            out_lines.append("</tbody></table>")
            continue
        lm = re.match(r"^(\s*)([-*+]|\d+[.、)])\s+(.*)", raw)
        if lm:
            tag = "ol" if lm.group(2)[0].isdigit() else "ul"
            if list_tag != tag:
                close_list()
                out_lines.append(f"<{tag}>")
                list_tag = tag
            content = lm.group(3)
            task = re.match(r"^\[( |x|X)\]\s+(.*)", content)
            if task:
                checked = " checked" if task.group(1).lower() == "x" else ""
                out_lines.append(f'<li class="task"><input type="checkbox" disabled'
                                 f"{checked}> {inline(task.group(2))}</li>")
            else:
                out_lines.append(f"<li>{inline(content)}</li>")
            i += 1
            continue
        close_list()
        if stripped.startswith(">"):
            out_lines.append(f"<blockquote>{inline(stripped.lstrip('> ').strip())}"
                             "</blockquote>")
        else:
            out_lines.append(f"<p>{inline(stripped)}</p>")
        i += 1
    close_list()
    if in_code:
        out_lines.append("</code></pre>")
    body = "\n".join(out_lines)
    return (f"<!DOCTYPE html>\n<html lang=\"zh-CN\"><head><meta charset=\"utf-8\">"
            f"<title>{html.escape(title)}</title>"
            "<style>body{font-family:system-ui,'Microsoft YaHei',sans-serif;"
            "max-width:820px;margin:40px auto;padding:0 20px;line-height:1.7}"
            "code{background:#eee;padding:2px 5px;border-radius:4px}"
            "pre{background:#f6f6f6;padding:12px;overflow:auto}"
            "table{border-collapse:collapse;margin:12px 0}"
            "th,td{border:1px solid #bbb;padding:6px 12px}"
            "th{background:#d9e2f3}blockquote{border-left:4px solid #2e75b6;"
            "background:#f2f6fc;margin:12px 0;padding:8px 16px;color:#404040}"
            ".toc{background:#f7f9fc;padding:12px 20px;border-radius:8px}"
            "li.task{list-style:none;margin-left:-18px}</style></head>"
            f"<body>\n{body}\n</body></html>\n")


_FONT_CANDIDATES = [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf",
    "/System/Library/Fonts/PingFang.ttc",
]


def text_to_pdf(text: str, out, title="") -> Path:
    """文字渲染成图片页再拼 PDF（中文不乱码；代价是文字不可选，诚实说明）。"""
    PIL_Image = _need("PIL.Image", "Pillow")
    from PIL import ImageDraw, ImageFont
    font_path = next((p for p in _FONT_CANDIDATES if os.path.exists(p)), None)
    font = ImageFont.truetype(font_path, 30) if font_path else ImageFont.load_default()
    W, H, margin, line_h = 1240, 1754, 90, 46  # A4 @150dpi
    max_w = W - margin * 2
    probe = ImageDraw.Draw(PIL_Image.new("RGB", (10, 10)))
    wrapped: list[str] = []
    for para in text.splitlines() or [""]:
        if not para:
            wrapped.append("")
            continue
        cur = ""
        for ch in para:
            if probe.textlength(cur + ch, font=font) > max_w and cur:
                wrapped.append(cur)
                cur = ch
            else:
                cur += ch
        wrapped.append(cur)
    per_page = (H - margin * 2) // line_h
    pages = []
    for i in range(0, max(len(wrapped), 1), per_page):
        img = PIL_Image.new("RGB", (W, H), "white")
        d = ImageDraw.Draw(img)
        y = margin
        for line in wrapped[i:i + per_page]:
            d.text((margin, y), line, fill="black", font=font)
            y += line_h
        pages.append(img)
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    pages[0].save(out, "PDF", save_all=True, append_images=pages[1:], resolution=150.0, title=title or out.stem)
    return out


# ---------------------------------------------------------------- 表格
def read_csv_rows(path) -> list[list[str]]:
    text = read_text_file(path)
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
    except csv.Error:
        dialect = csv.excel
    return [row for row in csv.reader(io.StringIO(text), dialect)]


def write_csv_rows(rows, out) -> Path:
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, "w", newline="", encoding="utf-8-sig") as f:  # BOM 让 Excel 不乱码
        csv.writer(f).writerows(rows)
    return out


def _col_index(ref: str) -> int:
    letters = re.match(r"[A-Z]+", ref or "")
    n = 0
    for ch in (letters.group(0) if letters else ""):
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def xlsx_to_rows(path, sheet_index=0, formulas=False) -> list[list[str]]:
    """标准库解析 xlsx 第一个工作表（共享字符串/内联字符串/数字/布尔）。"""
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise OfficeError(f"不是有效的 xlsx 文件：{Path(path).name}") from None
    shared: list[str] = []
    if "xl/sharedStrings.xml" in zf.namelist():
        root = _zip_xml(zf, "xl/sharedStrings.xml")
        for si in root.findall("s:si", _NS):
            shared.append("".join(t.text or "" for t in si.iter(f"{{{_NS['s']}}}t")))
    sheets = sorted(n for n in zf.namelist()
                    if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
    if not sheets:
        raise OfficeError("这个 xlsx 里没有工作表")
    if sheet_index >= len(sheets):
        raise OfficeError(f"只有 {len(sheets)} 个工作表，没有第 {sheet_index + 1} 个")
    root = _zip_xml(zf, sheets[sheet_index])
    rows: list[list[str]] = []
    for tr in root.iter(f"{{{_NS['s']}}}row"):
        cells: dict[int, str] = {}
        for c in tr.findall("s:c", _NS):
            idx = _col_index(c.get("r", ""))
            if idx < 0:
                idx = len(cells)
            t = c.get("t", "")
            v = c.find("s:v", _NS)
            if t == "s" and v is not None and v.text is not None:
                val = shared[int(v.text)] if int(v.text) < len(shared) else ""
            elif t == "inlineStr":
                val = "".join(x.text or "" for x in c.iter(f"{{{_NS['s']}}}t"))
            elif t == "b":
                val = "TRUE" if (v is not None and v.text == "1") else "FALSE"
            else:
                val = v.text if v is not None and v.text is not None else ""
                f_el = c.find("s:f", _NS)
                if f_el is not None and f_el.text and (formulas or not val):
                    # formulas=True 时优先公式文本（供自研引擎重算）；默认用缓存值
                    val = "=" + f_el.text
            cells[idx] = val
        width = max(cells) + 1 if cells else 0
        rows.append([cells.get(i, "") for i in range(width)])
    return rows


def rows_to_xlsx(rows, out) -> Path:
    """生成最小 xlsx（数字存数值，其余存内联字符串）。

    以 = 开头的单元格存为真公式并带上本机算出的缓存值（学 XlsxWriter 的
    write_formula 缓存）：WPS/Excel 打开立刻有数、改了输入还能重算；
    只读缓存的工具也不会看到一片空白。"""
    def col_name(i):
        s = ""
        i += 1
        while i:
            i, r = divmod(i - 1, 26)
            s = chr(65 + r) + s
        return s
    computed = None
    if any(str(v).strip().startswith("=") for row in rows for v in row if v is not None):
        computed = evaluate_table_values(rows)
    trs = []
    for ri, row in enumerate(rows, 1):
        cells = []
        for ci, val in enumerate(row):
            ref = f"{col_name(ci)}{ri}"
            s = "" if val is None else str(val)
            if s.strip().startswith("=") and computed is not None:
                result = computed[ri - 1][ci] if ci < len(computed[ri - 1]) else ""
                formula = xml_escape(s.strip()[1:])
                if isinstance(result, bool):
                    cells.append(f'<c r="{ref}" t="b"><f>{formula}</f>'
                                 f"<v>{1 if result else 0}</v></c>")
                elif isinstance(result, (int, float)):
                    cells.append(f'<c r="{ref}"><f>{formula}</f><v>{result:g}</v></c>')
                elif isinstance(result, str) and result.startswith("#"):
                    cells.append(f'<c r="{ref}" t="e"><f>{formula}</f>'
                                 f"<v>{xml_escape(result)}</v></c>")
                elif result in (None, ""):
                    cells.append(f'<c r="{ref}" t="str"><f>{formula}</f><v></v></c>')
                else:
                    cells.append(f'<c r="{ref}" t="str"><f>{formula}</f>'
                                 f"<v>{xml_escape(str(result))}</v></c>")
                continue
            try:
                num = float(s)
                cells.append(f'<c r="{ref}"><v>{num:g}</v></c>')
            except ValueError:
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">'
                             f"{xml_escape(s)}</t></is></c>")
        trs.append(f'<row r="{ri}">{"".join(cells)}</row>')
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             f"<sheetData>{''.join(trs)}</sheetData></worksheet>")
    workbook = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
    wb_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               '<Relationship Id="rId1" '
               'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
               'Target="worksheets/sheet1.xml"/></Relationships>')
    content_types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                     '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                     '<Default Extension="xml" ContentType="application/xml"/>'
                     '<Override PartName="/xl/workbook.xml" '
                     'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                     '<Override PartName="/xl/worksheets/sheet1.xml" '
                     'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>')
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet)
    return out


def table_stats(rows) -> list[dict]:
    """每列：非空数、数字个数、求和、平均、最大、最小。"""
    if not rows:
        return []
    width = max(len(r) for r in rows)
    header = rows[0] if rows else []
    stats = []
    for ci in range(width):
        vals = [r[ci] if ci < len(r) else "" for r in rows[1:]]
        nums = []
        for v in vals:
            try:
                nums.append(float(str(v).replace(",", "").strip()))
            except ValueError:
                pass
        stats.append({
            "column": header[ci] if ci < len(header) and header[ci] else f"第{ci + 1}列",
            "non_empty": sum(1 for v in vals if str(v).strip()),
            "numbers": len(nums),
            "sum": round(sum(nums), 4) if nums else None,
            "average": round(statistics.fmean(nums), 4) if nums else None,
            "max": max(nums) if nums else None,
            "min": min(nums) if nums else None,
        })
    return stats


# ---------------------------------------------------------------- 演示
def pptx_outline(path) -> list[dict]:
    """标准库提取 pptx 每页文字大纲。"""
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise OfficeError(f"不是有效的 pptx 文件：{Path(path).name}") from None
    # 按放映顺序（presentation.xml 的 sldIdLst），不是 slide 文件名序号：
    # 重排/删页后文件名不变，只看文件名会读错顺序
    slides = []
    try:
        pres = _zip_xml(zf, "ppt/presentation.xml")
        rels = _zip_xml(zf, "ppt/_rels/presentation.xml.rels")
        rel_map = {el.get("Id"): el.get("Target", "") for el in rels}
        p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
        for sld in pres.iter(f"{{{p_ns}}}sldId"):
            rid = sld.get(f"{{{_NS['r']}}}id")
            target = rel_map.get(rid, "")
            if target:
                slides.append("ppt/" + target.lstrip("/") if not target.startswith("ppt/")
                              else target)
    except OfficeError:
        slides = []
    if not slides:
        slides = sorted(
            (n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
            key=lambda n: int(re.search(r"(\d+)", n).group(1)))
    if not slides:
        raise OfficeError("这个 pptx 里没有幻灯片")
    result = []
    for i, name in enumerate(slides, 1):
        root = _zip_xml(zf, name)
        texts = [t.text for t in root.iter(f"{{{_NS['a']}}}t") if t.text]
        result.append({"slide": i, "title": texts[0] if texts else "",
                       "texts": texts})
    return result


def outline_to_md(outline) -> str:
    lines = []
    for s in outline:
        lines.append(f"## 第{s['slide']}页 {s['title']}".rstrip())
        lines.extend(f"- {t}" for t in s["texts"][1:])
        lines.append("")
    return "\n".join(lines)


# ---------------------------------------------------------------- 最近文件 / 批量转换
def _recent_file() -> Path:
    base = os.environ.get("PUPPY_OFFICE_HOME") or str(Path.home() / ".puppy-office")
    return Path(base) / "recent.json"


def recent_list() -> list[str]:
    f = _recent_file()
    if not f.exists():
        return []
    try:
        return [p for p in json.loads(f.read_text(encoding="utf-8")) if isinstance(p, str)]
    except (json.JSONDecodeError, OSError):
        return []


def recent_add(path, keep=20) -> list[str]:
    items = [str(Path(path).resolve())]
    items += [p for p in recent_list() if p != items[0]]
    items = items[:keep]
    f = _recent_file()
    f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(json.dumps(items, ensure_ascii=False, indent=1), encoding="utf-8")
    return items


IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp"}
CONVERSIONS = {
    (".docx", ".txt"), (".docx", ".md"), (".txt", ".docx"), (".md", ".docx"),
    (".txt", ".html"), (".md", ".html"), (".txt", ".pdf"), (".md", ".pdf"),
    (".csv", ".xlsx"), (".xlsx", ".csv"), (".pptx", ".txt"), (".pptx", ".md"),
    (".pdf", ".txt"), (".md", ".pptx"), (".txt", ".pptx"), (".docx", ".html"),
}


def convert_file(src, out=None) -> Path:
    src = Path(src)
    if not src.exists():
        raise OfficeError(f"文件不存在：{src}")
    ext = src.suffix.lower()
    if ext in IMAGE_EXTS:
        dst = Path(out) if out else src.with_suffix(".pdf")
        return images_to_pdf([src], dst)
    if not out:
        raise OfficeError("请指定输出文件（决定转成什么格式）")
    dst = Path(out)
    pair = (ext, dst.suffix.lower())
    if pair not in CONVERSIONS:
        raise OfficeError(f"暂不支持 {ext} → {dst.suffix}；支持的转换见 README")
    if ext == ".docx" and dst.suffix == ".html":
        dst.write_text(md_to_html(docx_to_text(src, markdown=True), title=src.stem),
                       encoding="utf-8")
    elif ext == ".docx":
        dst.write_text(docx_to_text(src, markdown=dst.suffix == ".md"), encoding="utf-8")
    elif dst.suffix == ".pptx":
        outline_to_pptx(read_text_file(src), dst)
    elif dst.suffix == ".docx":
        text_to_docx(read_text_file(src), dst)
    elif dst.suffix == ".html":
        dst.write_text(md_to_html(read_text_file(src), title=src.stem), encoding="utf-8")
    elif dst.suffix == ".pdf":
        text_to_pdf(read_text_file(src), dst, title=src.stem)
    elif pair == (".csv", ".xlsx"):
        rows_to_xlsx(read_csv_rows(src), dst)
    elif pair == (".xlsx", ".csv"):
        write_csv_rows(xlsx_computed_rows(src), dst)  # 公式算成值再导出
    elif ext == ".pptx":
        outline = pptx_outline(src)
        dst.write_text(outline_to_md(outline) if dst.suffix == ".md"
                       else "\n".join(" ".join(s["texts"]) for s in outline),
                       encoding="utf-8")
    elif pair == (".pdf", ".txt"):
        dst.write_text(pdf_extract_text(src), encoding="utf-8")
    recent_add(src)
    return dst


def batch_convert(inputs, target_ext: str, out_dir) -> list[dict]:
    """批量转到同一目标格式，单个失败不影响其他，结果逐条报告。"""
    target_ext = target_ext.lower()
    if not target_ext.startswith("."):
        target_ext = "." + target_ext
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    results = []
    for src in inputs:
        src = Path(src)
        dst = _unique(out_dir / (src.stem + target_ext))
        try:
            convert_file(src, dst)
            results.append({"src": str(src), "out": str(dst), "ok": True, "error": ""})
        except Exception as e:
            results.append({"src": str(src), "out": "", "ok": False, "error": str(e)})
    return results


# ---- 学 Stirling-PDF / PDFsam 的招牌页操作（2026-12-22 宽搜索后补） ----
def pdf_reorder(path, order_spec, out=None, password=None) -> Path:
    """按给定顺序重排页面，如 '3,1,2'；没列到的页丢弃。"""
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    idx = parse_pages(order_spec, len(r.pages))
    if not idx:
        raise OfficeError("请给出新的页序，如 3,1,2")
    w = pypdf.PdfWriter()
    for i in idx:
        w.add_page(r.pages[i])
    return _write_pdf(w, _out_path(Path(path), out, "-重排.pdf"))


def pdf_delete_pages(path, pages_spec, out=None, password=None) -> Path:
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    drop = set(parse_pages(pages_spec, len(r.pages)))
    keep = [i for i in range(len(r.pages)) if i not in drop]
    if not keep:
        raise OfficeError("不能把所有页都删掉")
    w = pypdf.PdfWriter()
    for i in keep:
        w.add_page(r.pages[i])
    return _write_pdf(w, _out_path(Path(path), out, "-删页.pdf"))


def pdf_add_page_numbers(path, out=None, password=None, fmt="{n} / {total}") -> Path:
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    total = len(r.pages)
    w = pypdf.PdfWriter()
    for i, pg in enumerate(r.pages, 1):
        width, height = float(pg.mediabox.width), float(pg.mediabox.height)
        label = fmt.format(n=i, total=total)
        safe = label.replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")
        content = (f"BT /F1 11 Tf 1 0 0 1 {width / 2 - 20:.1f} 28 Tm ({safe}) Tj ET").encode("latin-1", "replace")
        objs = [
            b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {width:.1f} {height:.1f}] "
            f"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>".encode(),
            b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        ]
        overlay = pypdf.PdfReader(io.BytesIO(_assemble_pdf(objs))).pages[0]
        added = w.add_page(pg)
        added.merge_page(overlay)
    return _write_pdf(w, _out_path(Path(path), out, "-页码.pdf"))


def pdf_clean_metadata(path, out=None, password=None) -> Path:
    """清掉标题/作者等元数据（分享前隐私，学 Stirling sanitize）。"""
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    w = pypdf.PdfWriter()
    for pg in r.pages:
        w.add_page(pg)
    w.add_metadata({})
    return _write_pdf(w, _out_path(Path(path), out, "-清元数据.pdf"))


# ---- v1.5 学 Stirling-PDF：Crop PDF 裁剪 / Remove Blank pages 去空白页 ----
_MM_PT = 72.0 / 25.4


def _check_not_source(src: Path, out: Path, what="输出文件"):
    try:
        same = src.resolve() == out.resolve()
    except OSError:
        same = str(src) == str(out)
    if same:
        raise OfficeError(f"{what}不能和源文件是同一个（不覆盖源文件），请换个名字")


def pdf_crop(path, out=None, margins_mm=10, left=None, right=None, top=None,
             bottom=None, pages_spec="", password=None) -> Path:
    """裁剪 PDF 页面四边（学 Stirling-PDF Crop）：按 mm 缩小 cropbox。

    margins_mm 是四边统一边距，也可传 (左,右,上,下) 四元组或 dict；
    left/right/top/bottom（mm）单独给时覆盖对应边。pages_spec 可选
    '1,3,5-8'/'odd'/'even'（空=全部页）。只改 cropbox（显示裁剪，
    内容流不动、可用原文件恢复），默认另存新文件、绝不覆盖源文件。
    边距为负数、或裁到整页没了，都报错不生成文件。"""
    pypdf = _need("pypdf", "pypdf")
    if isinstance(margins_mm, dict):
        base = [margins_mm.get(k, 0) for k in ("left", "right", "top", "bottom")]
    elif isinstance(margins_mm, (list, tuple)):
        if len(margins_mm) != 4:
            raise OfficeError("margins_mm 四元组应是 (左,右,上,下) mm")
        base = list(margins_mm)
    else:
        base = [margins_mm] * 4
    margins = [left if left is not None else base[0],
               right if right is not None else base[1],
               top if top is not None else base[2],
               bottom if bottom is not None else base[3]]
    names = ("左", "右", "上", "下")
    for name, v in zip(names, margins):
        if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v):
            raise OfficeError(f"裁剪{name}边距要是数字（mm）：{v!r}")
        if v < 0:
            raise OfficeError(f"裁剪{name}边距不能是负数：{v}mm")
    src = Path(path)
    dst = _out_path(src, out, "-裁剪.pdf")
    _check_not_source(src, dst)
    r = _reader(path, password)
    idx = set(parse_pages(pages_spec, len(r.pages)))
    if not idx:
        raise OfficeError("没有选中任何页")
    left_pt, right_pt, top_pt, bottom_pt = (float(v) * _MM_PT for v in margins)
    w = pypdf.PdfWriter()
    for i, pg in enumerate(r.pages):
        added = w.add_page(pg)
        if i not in idx:
            continue
        box = added.cropbox
        x0, y0 = float(box.lower_left[0]), float(box.lower_left[1])
        x1, y1 = float(box.upper_right[0]), float(box.upper_right[1])
        nx0, ny0, nx1, ny1 = x0 + left_pt, y0 + bottom_pt, x1 - right_pt, y1 - top_pt
        if nx1 - nx0 <= 1 or ny1 - ny0 <= 1:
            raise OfficeError(
                f"裁剪边距太大了：第{i + 1}页宽 {(x1 - x0) / _MM_PT:.0f}mm、"
                f"高 {(y1 - y0) / _MM_PT:.0f}mm，左右共裁 {margins[0] + margins[1]}mm、"
                f"上下共裁 {margins[2] + margins[3]}mm 会把整页裁没，请调小边距")
        added.cropbox.lower_left = (nx0, ny0)
        added.cropbox.upper_right = (nx1, ny1)
    return _write_pdf(w, dst)


def _page_has_image(pg) -> bool:
    """页里有没有图片 XObject（有图就不是空白页，哪怕没文字）。"""
    try:
        resources = pg.get("/Resources")
        if resources is None:
            return False
        xobjects = resources.get_object().get("/XObject")
        if xobjects is None:
            return False
        for obj in xobjects.get_object().values():
            try:
                if obj.get_object().get("/Subtype") == "/Image":
                    return True
            except Exception:
                continue
    except Exception:
        return False
    return False


def pdf_remove_blank_pages(path, out=None, threshold_chars=5, removed_out=None,
                           password=None) -> dict:
    """去掉空白页（学 Stirling-PDF Remove Blank pages）。

    判定：提取文字的非空白字符数 <= threshold_chars 且没有图片 XObject
    且没有批注的页算空白；文字提取失败的页保守保留（不误删）。
    removed_out 给了就把被删的页另存一个 PDF 供核对（学 Stirling 单独导出）。
    全部页都空白时报错、绝不生成空 PDF；默认另存新文件不覆盖源文件。
    ⚠ 风险明说：扫描件没有文字层会被判空白（除非整页是图片 XObject 被
    识别到）；扫描 PDF 请先 OCR 加文字层，或用 removed_out 核对后再用。
    返回 dict：kept/removed 是 1 起的页码列表。"""
    pypdf = _need("pypdf", "pypdf")
    if isinstance(threshold_chars, bool) or not isinstance(threshold_chars, (int, float)) \
            or int(threshold_chars) != threshold_chars or threshold_chars < 0:
        raise OfficeError(f"空白阈值要是非负整数（字数）：{threshold_chars!r}")
    threshold_chars = int(threshold_chars)
    src = Path(path)
    dst = _out_path(src, out, "-去空白.pdf")
    _check_not_source(src, dst)
    removed_dst = Path(removed_out) if removed_out else None
    if removed_dst is not None:
        _check_not_source(src, removed_dst, "被删页导出文件")
        if removed_dst.resolve() == dst.resolve():
            raise OfficeError("被删页导出文件不能和输出文件是同一个，请换个名字")
    r = _reader(path, password)
    total = len(r.pages)
    kept, removed = [], []
    for i, pg in enumerate(r.pages):
        try:
            text = pg.extract_text() or ""
            chars = len(re.sub(r"\s+", "", text))
        except Exception:
            chars = threshold_chars + 1  # 提取失败：保守保留，不误删
        has_annots = False
        try:
            has_annots = bool(pg.get("/Annots"))
        except Exception:
            pass
        if chars <= threshold_chars and not _page_has_image(pg) and not has_annots:
            removed.append(i)
        else:
            kept.append(i)
    if not kept:
        raise OfficeError(
            f"这 {total} 页全被判为空白（阈值 {threshold_chars} 字），不生成空 PDF；"
            "扫描件没有文字层会被误判，请先 OCR 加文字层，或调低 --threshold 再试")
    w = pypdf.PdfWriter()
    for i in kept:
        w.add_page(r.pages[i])
    _write_pdf(w, dst)
    removed_path = None
    if removed_dst is not None and removed:
        rw = pypdf.PdfWriter()
        for i in removed:
            rw.add_page(r.pages[i])
        removed_path = str(_write_pdf(rw, removed_dst))
    return {"out": str(dst), "total": total,
            "kept": [i + 1 for i in kept], "removed": [i + 1 for i in removed],
            "removed_out": removed_path, "threshold_chars": threshold_chars}


# ---------------------------------------------------------------- v1.1 PDF 批注与签名图片
# 学 Acrobat Reader/福昕/PDFgear/Okular 的批注全家桶（高亮/下划线/删除线/波浪线/
# 便签/文本框/框/椭圆/直线）+ Stirling-PDF/PDF24 的签名图片盖章（透明 PNG 叠加、
# 原文仍可选中）+ 国内签名工具的去白底/多页同位置盖章。诚实边界：这是“签名图片”，
# 不是带证书的数字签名（pyHanko/Okular 那种 PKCS#12），不防篡改，README 明说。
_ANNOT_COLORS = {
    "yellow": (1.0, 0.92, 0.23), "green": (0.55, 0.95, 0.55),
    "pink": (1.0, 0.65, 0.85), "blue": (0.45, 0.70, 1.0),
    "red": (0.92, 0.20, 0.20), "orange": (1.0, 0.65, 0.25),
    "purple": (0.75, 0.60, 1.0), "black": (0.1, 0.1, 0.1),
    "黄": (1.0, 0.92, 0.23), "绿": (0.55, 0.95, 0.55), "粉": (1.0, 0.65, 0.85),
    "蓝": (0.45, 0.70, 1.0), "红": (0.92, 0.20, 0.20), "橙": (1.0, 0.65, 0.25),
}
ANNOTATION_KINDS = {
    "note": "/Text", "便签": "/Text",
    "highlight": "/Highlight", "高亮": "/Highlight",
    "underline": "/Underline", "下划线": "/Underline",
    "strikeout": "/StrikeOut", "删除线": "/StrikeOut",
    "squiggly": "/Squiggly", "波浪线": "/Squiggly",
    "box": "/Square", "矩形框": "/Square", "红框": "/Square",
    "ellipse": "/Circle", "椭圆": "/Circle",
    "line": "/Line", "直线": "/Line",
    "freetext": "/FreeText", "文本框": "/FreeText",
}


def _parse_color(color) -> tuple[float, float, float]:
    if isinstance(color, (tuple, list)) and len(color) == 3:
        return tuple(max(0.0, min(1.0, float(c))) for c in color)
    s = str(color or "yellow").strip().lower()
    if s in _ANNOT_COLORS:
        return _ANNOT_COLORS[s]
    m = re.fullmatch(r"#?([0-9a-f]{6})", s)
    if m:
        h = m.group(1)
        return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    raise OfficeError(f"颜色不认识：{color}（可用 yellow/green/pink/blue/red/orange 或 #RRGGBB）")


def parse_rect(spec, page_w: float, page_h: float) -> tuple[float, float, float, float]:
    """'x1,y1,x2,y2'（PDF 点，左下角为原点）或四元组；校验并排序。"""
    if spec is None:
        raise OfficeError("请给出批注位置 rect，如 72,700,300,720（左下角为原点，单位：点）")
    if isinstance(spec, str):
        parts = [p for p in re.split(r"[,，\s]+", spec.strip()) if p]
        if len(parts) != 4:
            raise OfficeError(f"位置格式不对：{spec}（例：72,700,300,720）")
        try:
            vals = [float(p) for p in parts]
        except ValueError:
            raise OfficeError(f"位置必须是数字：{spec}") from None
    else:
        vals = [float(v) for v in spec]
        if len(vals) != 4:
            raise OfficeError("位置需要 4 个数字 x1,y1,x2,y2")
    x1, y1, x2, y2 = vals
    if x1 > x2:
        x1, x2 = x2, x1
    if y1 > y2:
        y1, y2 = y2, y1
    if x2 - x1 < 2 or y2 - y1 < 2:
        raise OfficeError("批注区域太小（宽高至少 2 点）")
    if x1 < 0 or y1 < 0 or x2 > page_w + 1 or y2 > page_h + 1:
        raise OfficeError(
            f"批注位置超出页面（本页 {page_w:.0f}x{page_h:.0f} 点，左下角为原点）：{vals}")
    return (x1, y1, x2, y2)


def _default_rect(kind: str, w: float, h: float):
    if kind == "/Text":
        return (w - 64, h - 64, w - 40, h - 40)
    if kind == "/FreeText":
        return (72, h - 160, min(w - 72, 372), h - 110)
    return (72, h - 130, w - 72, h - 108)  # 页面上方一条带，方便先试效果再调 rect


def pdf_annotate(path, kind, page=1, rect=None, text="", color="yellow",
                 author="", out=None, password=None) -> Path:
    """给一页加一条标准 PDF 批注（Acrobat/福昕/WPS 都能打开、能改能删）。

    kind: note便签/highlight高亮/underline下划线/strikeout删除线/squiggly波浪线/
          box矩形框/ellipse椭圆/line直线/freetext文本框
    rect: 'x1,y1,x2,y2' PDF 点、左下角原点；不给则放页面上方默认位置。
    便签/批注内容支持中文；freetext 文本框暂只支持英文/数字（标准字体限制，
    中文请用便签）。"""
    pypdf = _need("pypdf", "pypdf")
    subtype = ANNOTATION_KINDS.get(str(kind).strip().lower()) or ANNOTATION_KINDS.get(str(kind).strip())
    if not subtype:
        raise OfficeError(f"批注类型不认识：{kind}（可用 {'/'.join(sorted(set(ANNOTATION_KINDS)))}）")
    r = _reader(path, password)
    if not (1 <= int(page) <= len(r.pages)):
        raise OfficeError(f"页码超出范围：第{page}页，这个 PDF 共 {len(r.pages)} 页")
    pg = r.pages[int(page) - 1]
    pw, ph = float(pg.mediabox.width), float(pg.mediabox.height)
    box = parse_rect(rect, pw, ph) if rect is not None else _default_rect(subtype, pw, ph)
    rgb = _parse_color(color)
    if subtype == "/FreeText" and text:
        try:
            text.encode("latin-1")
        except UnicodeEncodeError:
            raise OfficeError("文本框暂只支持英文/数字；中文批注请用便签（note），内容可写中文") from None
    if subtype == "/Text" and not text:
        raise OfficeError("便签需要写内容（text）")

    from pypdf.generic import (ArrayObject, BooleanObject, DictionaryObject,
                               FloatObject, NameObject, NumberObject,
                               TextStringObject)
    x1, y1, x2, y2 = box
    ann = DictionaryObject()
    ann.update({
        NameObject("/Type"): NameObject("/Annot"),
        NameObject("/Subtype"): NameObject(subtype),
        NameObject("/Rect"): ArrayObject([FloatObject(v) for v in box]),
        NameObject("/C"): ArrayObject([FloatObject(c) for c in rgb]),
        NameObject("/F"): NumberObject(4),  # 可打印
    })
    if subtype in ("/Highlight", "/Underline", "/StrikeOut", "/Squiggly"):
        # QuadPoints 顺序：左上、右上、左下、右下
        ann[NameObject("/QuadPoints")] = ArrayObject(
            [FloatObject(v) for v in (x1, y2, x2, y2, x1, y1, x2, y1)])
        if subtype == "/Highlight":
            ann[NameObject("/CA")] = FloatObject(0.55)  # 半透明，不遮字
    if subtype == "/Text":
        ann[NameObject("/Open")] = BooleanObject(True)
        ann[NameObject("/Name")] = NameObject("/Comment")
    if subtype in ("/Square", "/Circle"):
        ann[NameObject("/BS")] = DictionaryObject({
            NameObject("/Type"): NameObject("/Border"),
            NameObject("/W"): FloatObject(2),
        })
    if subtype == "/Line":
        ann[NameObject("/L")] = ArrayObject([FloatObject(v) for v in (x1, y1, x2, y2)])
        ann[NameObject("/BS")] = DictionaryObject({
            NameObject("/Type"): NameObject("/Border"),
            NameObject("/W"): FloatObject(2),
        })
    if subtype == "/FreeText":
        ann[NameObject("/Contents")] = TextStringObject(text or "Text")
        ann[NameObject("/DA")] = TextStringObject(
            f"0 0 0 rg /Helv 14 Tf")
        ann[NameObject("/BS")] = DictionaryObject({
            NameObject("/Type"): NameObject("/Border"),
            NameObject("/W"): FloatObject(1),
        })
    elif text:
        ann[NameObject("/Contents")] = TextStringObject(text)
    if author:
        ann[NameObject("/T")] = TextStringObject(author)
    w = pypdf.PdfWriter()
    for p in r.pages:
        w.add_page(p)
    w.add_annotation(int(page) - 1, ann)
    return _write_pdf(w, _out_path(Path(path), out, "-批注.pdf"))


def pdf_markup_text(path, keyword, kind="highlight", color="yellow",
                    pages_spec="", out=None, password=None) -> dict:
    """按关键词找文字并整词高亮/下划线/删除线（学 Acrobat/PDFgear 划词批注）。

    需要 PyMuPDF 定位文字（打包版自带）；扫描件没有文字层时找不到，会如实报 0 处。
    返回 {out, hits, pages}。"""
    if not keyword or not str(keyword).strip():
        raise OfficeError("请给出要标记的关键词")
    subtype = ANNOTATION_KINDS.get(str(kind).strip().lower())
    if subtype not in ("/Highlight", "/Underline", "/StrikeOut", "/Squiggly"):
        raise OfficeError("按词标记只支持 highlight/underline/strikeout/squiggly")
    fitz = _import_pymupdf()
    if fitz is None:
        raise OfficeError(
            "按词高亮需要安装 PyMuPDF：pip install PyMuPDF（打包版已自带）；"
            "或改用 pdf-annotate 按坐标高亮")
    rgb = _parse_color(color)
    doc = fitz.open(str(path))
    if doc.needs_pass and not doc.authenticate(password or ""):
        raise OfficeError("密码不对，解不开这个 PDF")
    idx = parse_pages(pages_spec, len(doc))
    hits, hit_pages = 0, []
    for i in idx:
        page = doc[i]
        rects = page.search_for(str(keyword))
        for rect in rects:
            if subtype == "/Highlight":
                annot = page.add_highlight_annot(rect)
            elif subtype == "/Underline":
                annot = page.add_underline_annot(rect)
            elif subtype == "/StrikeOut":
                annot = page.add_strikeout_annot(rect)
            else:
                annot = page.add_squiggly_annot(rect)
            try:
                annot.set_colors(stroke=rgb)
                if subtype == "/Highlight":
                    annot.set_opacity(0.55)
                annot.set_info(title="小狗办公", content=f"{keyword}")
                annot.update()
            except Exception:
                pass
            hits += 1
        if rects:
            hit_pages.append(i + 1)
    dst = _out_path(Path(path), out, "-标记.pdf")
    dst.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst))
    doc.close()
    return {"out": str(dst), "hits": hits, "pages": hit_pages, "keyword": str(keyword)}


def pdf_list_annotations(path, password=None) -> list[dict]:
    """列出全部批注（页码/类型/内容/作者/位置），学 Acrobat 批注列表面板。"""
    r = _reader(path, password)
    result = []
    for pi, pg in enumerate(r.pages, 1):
        annots = pg.get("/Annots") or []
        for ref in annots:
            try:
                o = ref.get_object()
            except Exception:
                continue
            rect = o.get("/Rect")
            result.append({
                "page": pi,
                "subtype": str(o.get("/Subtype") or ""),
                "contents": str(o.get("/Contents") or ""),
                "author": str(o.get("/T") or ""),
                "rect": [round(float(v), 1) for v in rect] if rect else [],
            })
    return result


def pdf_export_annotations(path, fmt="md", password=None) -> str:
    """把批注导出成清单（md/txt/json），方便审阅汇总——PDF24 在线版缺这个。"""
    items = pdf_list_annotations(path, password)
    fmt = str(fmt).lower()
    if fmt == "json":
        return json.dumps(items, ensure_ascii=False, indent=1)
    if fmt not in ("md", "txt"):
        raise OfficeError("导出格式只支持 md/txt/json")
    if not items:
        return "（这个 PDF 没有批注）\n"
    lines = [f"# 批注清单（共 {len(items)} 条）" if fmt == "md" else f"批注清单（共 {len(items)} 条）"]
    for it in items:
        who = f"（{it['author']}）" if it["author"] else ""
        lines.append(f"- 第{it['page']}页 {it['subtype']}{who}：{it['contents'] or '（无文字）'}"
                     if fmt == "md" else
                     f"第{it['page']}页 {it['subtype']}{who}：{it['contents'] or '（无文字）'}")
    return "\n".join(lines) + "\n"


def pdf_remove_annotations(path, pages_spec="", kinds=None, out=None, password=None) -> dict:
    """删除批注（全部/指定页/指定类型），学 Stirling-PDF 的 remove annotations。
    kinds 如 ['highlight','note'] 或 '/Highlight'；不给则删全部类型。"""
    pypdf = _need("pypdf", "pypdf")
    r = _reader(path, password)
    page_idx = set(parse_pages(pages_spec, len(r.pages))) if pages_spec else None
    want = None
    if kinds:
        want = set()
        for k in kinds:
            st = ANNOTATION_KINDS.get(str(k).strip().lower()) or ANNOTATION_KINDS.get(str(k).strip())
            if not st and str(k).startswith("/"):
                st = str(k)
            if not st:
                raise OfficeError(f"批注类型不认识：{k}")
            want.add(st)
    w = pypdf.PdfWriter()
    for p in r.pages:
        w.add_page(p)
    removed = 0
    from pypdf.generic import ArrayObject, NameObject
    for i, pg in enumerate(w.pages):
        if page_idx is not None and i not in page_idx:
            continue
        annots = pg.get("/Annots")
        if not annots:
            continue
        keep = []
        for ref in annots:
            try:
                st = str(ref.get_object().get("/Subtype") or "")
            except Exception:
                st = ""
            if want is None or st in want:
                removed += 1
            else:
                keep.append(ref)
        if keep:
            pg[NameObject("/Annots")] = ArrayObject(keep)
        elif "/Annots" in pg:
            del pg[NameObject("/Annots")]
    dst = _write_pdf(w, _out_path(Path(path), out, "-去批注.pdf"))
    return {"out": str(dst), "removed": removed}


def _signature_rgba(image, remove_white=False, opacity=1.0):
    """读签名/印章图为 RGBA；remove_white 把白纸底变透明并裁空白边（拍照签名常用）。"""
    PIL_Image = _need("PIL.Image", "Pillow")
    if not Path(image).exists():
        raise OfficeError(f"签名图片不存在：{image}")
    try:
        im = PIL_Image.open(image).convert("RGBA")
    except Exception as e:
        raise OfficeError(f"签名图片打不开：{Path(image).name}（{e}）") from None
    if remove_white:
        px = im.load()
        for yy in range(im.height):
            for xx in range(im.width):
                r_, g_, b_, a_ = px[xx, yy]
                # 接近白色 -> 透明；过渡区按亮度渐变，避免锯齿白边
                lum = min(r_, g_, b_)
                if lum > 242:
                    px[xx, yy] = (r_, g_, b_, 0)
                elif lum > 200:
                    px[xx, yy] = (r_, g_, b_, int(a_ * (242 - lum) / 42))
        bbox = im.split()[3].getbbox()
        if bbox:
            im = im.crop(bbox)
    if opacity is not None and float(opacity) < 1.0:
        if float(opacity) <= 0:
            raise OfficeError("不透明度要在 0~1 之间")
        alpha = im.split()[3].point(lambda a: int(a * float(opacity)))
        im.putalpha(alpha)
    if im.width == 0 or im.height == 0:
        raise OfficeError("签名图片是空的（去白底后没有内容？）")
    return im


def _image_overlay_pdf(im, page_w, page_h, x, y, width) -> bytes:
    """把 RGBA 图做成带透明通道（SMask）的叠加页，原文文字仍可选中。"""
    import zlib
    height = width * im.height / im.width
    rgb = zlib.compress(im.convert("RGB").tobytes())
    alpha = zlib.compress(im.split()[3].tobytes())
    content = f"q {width:.1f} 0 0 {height:.1f} {x:.1f} {y:.1f} cm /Im1 Do Q".encode()
    objs = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {page_w:.1f} {page_h:.1f}] "
        f"/Contents 4 0 R /Resources << /XObject << /Im1 5 0 R >> >> >>".encode(),
        b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream",
        f"<< /Type /XObject /Subtype /Image /Width {im.width} /Height {im.height} "
        f"/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode "
        f"/SMask 6 0 R /Length {len(rgb)} >>\nstream\n".encode() + rgb + b"\nendstream",
        f"<< /Type /XObject /Subtype /Image /Width {im.width} /Height {im.height} "
        f"/ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode "
        f"/Length {len(alpha)} >>\nstream\n".encode() + alpha + b"\nendstream",
    ]
    return _assemble_pdf(objs)


def pdf_stamp_image(path, image, pages_spec="last", width=180, x=None, y=None,
                    position="bottom-right", remove_white=False, opacity=1.0,
                    out=None, password=None) -> dict:
    """把手写签名/印章图片盖到 PDF 上（透明叠加，原文仍可选中）。

    pages_spec: 'last' 最后一页（默认，签合同常用）/ 'all' 每页同位置（骑缝式每页章）/
                '1,3,5-7' 指定页。position: bottom-right/bottom-left/top-right/
    top-left/center，或用 x,y 精确坐标（点，左下角原点）。width 为章宽（点，约 2.83 点=1mm）。
    诚实说明：这是签名图片，不是带证书的数字签名，不防篡改。"""
    pypdf = _need("pypdf", "pypdf")
    if float(width) <= 0:
        raise OfficeError("签名宽度必须大于 0")
    im = _signature_rgba(image, remove_white=remove_white, opacity=opacity)
    r = _reader(path, password)
    spec = str(pages_spec or "last").strip().lower()
    if spec == "last":
        idx = {len(r.pages) - 1}
    elif spec in ("all", "全部", ""):
        idx = set(range(len(r.pages)))
    else:
        idx = set(parse_pages(spec, len(r.pages)))
    height = float(width) * im.height / im.width
    w = pypdf.PdfWriter()
    stamped = []
    for i, pg in enumerate(r.pages):
        added = w.add_page(pg)
        if i not in idx:
            continue
        pw, ph = float(pg.mediabox.width), float(pg.mediabox.height)
        margin = 48
        pos = {
            "bottom-right": (pw - margin - float(width), margin),
            "bottom-left": (margin, margin),
            "top-right": (pw - margin - float(width), ph - margin - height),
            "top-left": (margin, ph - margin - height),
            "center": ((pw - float(width)) / 2, (ph - height) / 2),
            "右下": (pw - margin - float(width), margin),
            "左下": (margin, margin),
            "右上": (pw - margin - float(width), ph - margin - height),
            "左上": (margin, ph - margin - height),
            "居中": ((pw - float(width)) / 2, (ph - height) / 2),
        }
        if x is not None or y is not None:
            if x is None or y is None:
                raise OfficeError("精确坐标 x 和 y 要一起给")
            sx, sy = float(x), float(y)
        elif position in pos:
            sx, sy = pos[position]
        else:
            raise OfficeError(f"位置不认识：{position}（bottom-right/bottom-left/top-right/top-left/center）")
        if sx < 0 or sy < 0 or sx + float(width) > pw + 1 or sy + height > ph + 1:
            raise OfficeError(f"签名超出页面范围（本页 {pw:.0f}x{ph:.0f} 点），请调小宽度或换位置")
        overlay = pypdf.PdfReader(
            io.BytesIO(_image_overlay_pdf(im, pw, ph, sx, sy, float(width)))).pages[0]
        added.merge_page(overlay)
        stamped.append(i + 1)
    dst = _write_pdf(w, _out_path(Path(path), out, "-签名.pdf"))
    return {"out": str(dst), "pages": stamped, "width_pt": float(width),
            "height_pt": round(height, 1)}


def strokes_to_png(strokes, out, color="#1a3aa0", line_width=4, size=(640, 220)) -> Path:
    """手写板笔迹（多笔，每笔是 [(x,y),...] 画布坐标）存成透明签名 PNG，
    并自动裁到笔迹边缘。GUI 签名板和测试共用。"""
    PIL_Image = _need("PIL.Image", "Pillow")
    from PIL import ImageDraw
    pts = [p for s in strokes for p in s]
    if not pts:
        raise OfficeError("还没有写签名")
    im = PIL_Image.new("RGBA", size, (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    rgb = _parse_color(color) if not str(color).startswith("#") else tuple(
        int(str(color)[i:i + 2], 16) for i in (1, 3, 5))
    if max(rgb) <= 1.0:
        rgb = tuple(int(c * 255) for c in rgb)
    for s in strokes:
        if len(s) == 1:
            x, y = s[0]
            d.ellipse([x - line_width / 2, y - line_width / 2,
                       x + line_width / 2, y + line_width / 2], fill=rgb + (255,))
        elif len(s) > 1:
            d.line(s, fill=rgb + (255,), width=int(line_width), joint="curve")
    bbox = im.split()[3].getbbox()
    if bbox:
        pad = 6
        bbox = (max(0, bbox[0] - pad), max(0, bbox[1] - pad),
                min(im.width, bbox[2] + pad), min(im.height, bbox[3] + pad))
        im = im.crop(bbox)
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    im.save(out)
    return out


# ---------------------------------------------------------------- v1.2 表格公式引擎
# 学 WPS/Excel 高频函数（官方教程：SUM/AVERAGE/COUNTIF/IF/VLOOKUP 五个覆盖大半，
# 进阶 SUMIF(S)/COUNTIFS/XLOOKUP/INDEX+MATCH/IFERROR/TEXTJOIN）、LibreOffice Calc
# 500+ 函数与 ONLYOFFICE 的 xlsx 原生兼容；GitHub 生态里 openpyxl 只存公式不求值、
# formulas/xlcalculator 是纯 Python 求值引擎——这里自研标准库引擎（无新依赖），
# 覆盖日常二三十个函数，错误值与 Excel 一致（#DIV/0!/#VALUE!/#N/A/#REF!/#NAME?），
# 循环引用明确报 #CIRC! 并指出单元格。不支持：跨表引用、数组/动态数组、宏、日期序列值。
import math as _math
from datetime import date as _date

FORMULA_ERRORS = {"#DIV/0!", "#VALUE!", "#N/A", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#CIRC!"}
_CELL_RE = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_COL_RE = re.compile(r"(\$?)([A-Za-z]{1,3})$")


def _col_letters_to_index(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def col_index_to_letters(idx: int) -> str:
    s, i = "", idx + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def cell_ref(row: int, col: int) -> str:
    return f"{col_index_to_letters(col)}{row + 1}"


class _Range:
    """公式里的区域值（二维已求值）。"""
    __slots__ = ("values", "rows", "cols")

    def __init__(self, values):
        self.values = values
        self.rows = len(values)
        self.cols = max((len(r) for r in values), default=0)

    def flat(self):
        return [v for row in self.values for v in row]

    def get(self, r, c):
        if 0 <= r < self.rows and 0 <= c < len(self.values[r]):
            return self.values[r][c]
        return None


def _is_error(v) -> bool:
    return isinstance(v, str) and v in FORMULA_ERRORS


def _tokenize_formula(s: str):
    tokens, i, n = [], 0, len(s)
    while i < n:
        ch = s[i]
        if ch.isspace():
            i += 1
        elif ch == '"':
            j, buf = i + 1, []
            while j < n:
                if s[j] == '"':
                    if j + 1 < n and s[j + 1] == '"':
                        buf.append('"'); j += 2
                    else:
                        break
                else:
                    buf.append(s[j]); j += 1
            if j >= n:
                raise OfficeError("公式里引号没闭合")
            tokens.append(("STR", "".join(buf))); i = j + 1
        elif ch == "#":
            m = re.match(r"#[A-Z0-9/]+[!?]?", s[i:])
            if not m:
                raise OfficeError(f"公式里有不认识的符号：{s[i:i + 8]}")
            tokens.append(("ERR", m.group(0))); i += len(m.group(0))
        elif ch.isdigit() or (ch == "." and i + 1 < n and s[i + 1].isdigit()):
            m = re.match(r"\d+(?:\.\d*)?|\.\d+", s[i:])
            num = m.group(0); i += len(num)
            if i < n and s[i] in "eE" and re.match(r"[eE][+-]?\d+", s[i:]):
                m2 = re.match(r"[eE][+-]?\d+", s[i:])
                num += m2.group(0); i += len(m2.group(0))
            tokens.append(("NUM", float(num)))
        elif ch.isalpha() or ch in "_$":
            m = re.match(r"\$?[A-Za-z_][A-Za-z0-9_.$]*", s[i:])
            if not m:
                raise OfficeError(
                    f"公式里有不认识的名称：{s[i:i + 6]}（文本要用英文引号包起来，如 \"达标\"）")
            word = m.group(0); i += len(word)
            if i < n and s[i] == "!":
                raise OfficeError("暂不支持跨工作表引用（如 Sheet2!A1），请把数据放在同一张表")
            tokens.append(("IDENT", word))
        elif s.startswith(("<=", ">=", "<>"), i):
            tokens.append(("OP", s[i:i + 2])); i += 2
        elif ch in "+-*/^&%(),:=<>":
            tokens.append(("OP", ch)); i += 1
        else:
            raise OfficeError(f"公式里有不认识的符号：{ch}")
    tokens.append(("EOF", ""))
    return tokens


class _FormulaParser:
    def __init__(self, tokens, n_rows):
        self.toks, self.pos, self.n_rows = tokens, 0, n_rows

    def peek(self):
        return self.toks[self.pos]

    def next(self):
        t = self.toks[self.pos]; self.pos += 1; return t

    def expect(self, op):
        t = self.next()
        if t != ("OP", op):
            raise OfficeError(f"公式格式不对：这里应该是 {op}，却看到 {t[1] or '结尾'}")

    def parse(self):
        node = self.comparison()
        if self.peek()[0] != "EOF":
            raise OfficeError(f"公式后面有多余内容：{self.peek()[1]}")
        return node

    def comparison(self):
        node = self.concat()
        while self.peek()[0] == "OP" and self.peek()[1] in ("=", "<>", "<", "<=", ">", ">="):
            op = self.next()[1]
            node = ("bin", op, node, self.concat())
        return node

    def concat(self):
        node = self.add()
        while self.peek() == ("OP", "&"):
            self.next(); node = ("bin", "&", node, self.add())
        return node

    def add(self):
        node = self.mul()
        while self.peek()[0] == "OP" and self.peek()[1] in ("+", "-"):
            op = self.next()[1]
            node = ("bin", op, node, self.mul())
        return node

    def mul(self):
        node = self.power()
        while self.peek()[0] == "OP" and self.peek()[1] in ("*", "/"):
            op = self.next()[1]
            node = ("bin", op, node, self.power())
        return node

    def power(self):
        node = self.unary()
        while self.peek() == ("OP", "^"):
            self.next(); node = ("bin", "^", node, self.unary())
        return node

    def unary(self):
        if self.peek() in (("OP", "-"), ("OP", "+")):
            op = self.next()[1]
            return ("unary", op, self.unary())
        return self.postfix()

    def postfix(self):
        node = self.primary()
        while self.peek() == ("OP", "%"):
            self.next(); node = ("unary", "%", node)
        return node

    def _cell_node(self, word):
        m = _CELL_RE.match(word)
        if not m:
            return None
        col = _col_letters_to_index(m.group(2))
        row = int(m.group(4)) - 1
        if row < 0 or col > 16383:
            return ("err", "#REF!")
        return ("cell", row, col)

    def primary(self):
        kind, val = self.next()
        if kind == "NUM":
            return ("num", val)
        if kind == "STR":
            return ("str", val)
        if kind == "ERR":
            return ("err", val if val in FORMULA_ERRORS else "#NAME?")
        if (kind, val) == ("OP", "("):
            node = self.comparison()
            self.expect(")")
            return node
        if kind == "IDENT":
            upper = val.upper().lstrip("$")
            if self.peek() == ("OP", "("):
                self.next()
                args = []
                if self.peek() != ("OP", ")"):
                    while True:
                        if self.peek() in (("OP", ","), ("OP", ")")):
                            args.append(("empty",))
                        else:
                            args.append(self.comparison())
                        if self.peek() == ("OP", ","):
                            self.next(); continue
                        break
                self.expect(")")
                return ("call", upper, args)
            if upper in ("TRUE", "FALSE"):
                return ("bool", upper == "TRUE")
            cell = self._cell_node(val)
            col_only = _COL_RE.match(val)
            if self.peek() == ("OP", ":"):
                self.next()
                kind2, val2 = self.next()
                if kind2 != "IDENT":
                    raise OfficeError("区域格式不对，应如 A1:B5 或 A:A")
                cell2 = self._cell_node(val2)
                col2 = _COL_RE.match(val2)
                if cell and cell2:
                    r1, c1, r2, c2 = cell[1], cell[2], cell2[1], cell2[2]
                elif col_only and col2 and not cell and not cell2:
                    r1, r2 = 0, max(self.n_rows - 1, 0)
                    c1 = _col_letters_to_index(col_only.group(2))
                    c2 = _col_letters_to_index(col2.group(2))
                else:
                    raise OfficeError("区域格式不对，应如 A1:B5 或 A:A")
                if r1 > r2:
                    r1, r2 = r2, r1
                if c1 > c2:
                    c1, c2 = c2, c1
                if (r2 - r1 + 1) * (c2 - c1 + 1) > 200000:
                    raise OfficeError("区域太大了（超过 20 万个单元格）")
                return ("range", r1, c1, r2, c2)
            if cell:
                return cell
            raise OfficeError(f"不认识的名称：{val}（函数名拼错了？文本要用英文引号包起来）")
        raise OfficeError(f"公式格式不对：{val or '结尾'} 处")


def _parse_formula(formula: str, n_rows: int):
    s = str(formula).strip()
    if s.startswith("="):
        s = s[1:]
    if not s:
        raise OfficeError("公式是空的")
    return _FormulaParser(_tokenize_formula(s), n_rows).parse()


def _to_number(v):
    if _is_error(v):
        return v
    if isinstance(v, _Range):
        flat = v.flat()
        return _to_number(flat[0]) if len(flat) == 1 else "#VALUE!"
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if s.endswith("%"):
            try:
                return float(s[:-1]) / 100
            except ValueError:
                return "#VALUE!"
        try:
            return float(s)
        except ValueError:
            return "#VALUE!"
    return "#VALUE!"


def _to_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, _Range):
        flat = v.flat()
        return _to_text(flat[0]) if len(flat) == 1 else "#VALUE!"
    if isinstance(v, float):
        return format_cell_value(v)
    return str(v)


def _to_bool(v):
    if _is_error(v):
        return v
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    if isinstance(v, str) and v.strip().upper() in ("TRUE", "FALSE"):
        return v.strip().upper() == "TRUE"
    if v is None:
        return False
    return "#VALUE!"


def format_cell_value(v) -> str:
    """把求值结果格式化成显示文本（整数不带 .0）。"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if _math.isfinite(v) and v == int(v) and abs(v) < 1e15:
            return str(int(v))
        return f"{v:.10g}"
    return str(v)


class _Sheet:
    """一张表的求值上下文：原始行 + 缓存 + 循环引用检测。"""

    def __init__(self, rows):
        self.rows = rows or []
        self.cache: dict[tuple[int, int], object] = {}
        self.visiting: list[tuple[int, int]] = []

    def raw(self, r, c):
        if 0 <= r < len(self.rows) and 0 <= c < len(self.rows[r]):
            v = self.rows[r][c]
            return "" if v is None else str(v)
        return ""

    def cell(self, r, c):
        key = (r, c)
        if key in self.cache:
            return self.cache[key]
        if key in self.visiting:
            return "#CIRC!"
        raw = self.raw(r, c)
        s = raw.strip()
        if s.startswith("="):
            self.visiting.append(key)
            try:
                value = self.eval(_parse_formula(s, len(self.rows)))
            except OfficeError:
                value = "#NAME?"
            finally:
                self.visiting.pop()
            if value == "#CIRC!" and self.visiting:
                pass  # 让循环错误一路传回最外层单元格
        elif s == "":
            value = None
        elif s.upper() in ("TRUE", "FALSE"):
            value = s.upper() == "TRUE"
        elif s in FORMULA_ERRORS:
            value = s
        else:
            num = _to_number(s)
            value = num if not _is_error(num) else raw
        self.cache[key] = value
        return value

    def eval(self, node):
        kind = node[0]
        if kind in ("num", "str", "bool", "err"):
            return node[1]
        if kind == "empty":
            return None
        if kind == "cell":
            return self.cell(node[1], node[2])
        if kind == "range":
            _, r1, c1, r2, c2 = node
            return _Range([[self.cell(r, c) for c in range(c1, c2 + 1)]
                           for r in range(r1, r2 + 1)])
        if kind == "unary":
            v = _to_number(self.eval(node[2]))
            if _is_error(v):
                return v
            return -v if node[1] == "-" else (v / 100 if node[1] == "%" else v)
        if kind == "bin":
            return self._bin(node[1], node[2], node[3])
        if kind == "call":
            return _call_function(self, node[1], node[2])
        return "#VALUE!"

    def _bin(self, op, left, right):
        lv, rv = self.eval(left), self.eval(right)
        for v in (lv, rv):
            if _is_error(v):
                return v
        if op == "&":
            lt, rt = _to_text(lv), _to_text(rv)
            if _is_error(lt):
                return lt
            if _is_error(rt):
                return rt
            return lt + rt
        if op in ("=", "<>", "<", "<=", ">", ">="):
            return _compare(op, lv, rv)
        a, b = _to_number(lv), _to_number(rv)
        for v in (a, b):
            if _is_error(v):
                return v
        try:
            if op == "+":
                return a + b
            if op == "-":
                return a - b
            if op == "*":
                return a * b
            if op == "/":
                return "#DIV/0!" if b == 0 else a / b
            if op == "^":
                result = a ** b
                return result if isinstance(result, float) and _math.isfinite(result) else "#NUM!"
        except (OverflowError, ZeroDivisionError, ValueError):
            return "#NUM!"
        return "#VALUE!"


def _compare(op, lv, rv):
    if isinstance(lv, _Range):
        flat = lv.flat(); lv = flat[0] if len(flat) == 1 else None
        if len(flat) != 1:
            return "#VALUE!"
    if isinstance(rv, _Range):
        flat = rv.flat(); rv = flat[0] if len(flat) == 1 else None
        if len(flat) != 1:
            return "#VALUE!"
    # 空单元格与 0/"" 比较时按对方类型补齐（Excel 行为）
    if lv is None and rv is not None:
        lv = "" if isinstance(rv, str) else 0.0
    if rv is None and lv is not None:
        rv = "" if isinstance(lv, str) else 0.0
    if lv is None and rv is None:
        lv = rv = 0.0

    def key(v):
        if isinstance(v, bool):
            return (2, 1.0 if v else 0.0)
        if isinstance(v, (int, float)):
            return (0, float(v))
        num = _to_number(v)
        if not _is_error(num) and isinstance(v, str) and v.strip() != "":
            # 文本数字与数字比较时 Excel 认为文本更大；保持类型序
            return (1, v.casefold())
        return (1, str(v).casefold())

    lk, rk = key(lv), key(rv)
    if lk[0] != rk[0]:
        cmp = -1 if lk[0] < rk[0] else 1
    else:
        cmp = (lk[1] > rk[1]) - (lk[1] < rk[1])
    return {"=": cmp == 0, "<>": cmp != 0, "<": cmp < 0,
            "<=": cmp <= 0, ">": cmp > 0, ">=": cmp >= 0}[op]


def _flatten_args(sheet, arg_nodes):
    """返回 [(值, 是否来自区域)]，区域展开、标量单个。"""
    out = []
    for node in arg_nodes:
        v = sheet.eval(node)
        if isinstance(v, _Range):
            out.extend((x, True) for x in v.flat())
        else:
            out.append((v, False))
    return out


def _numbers(sheet, arg_nodes, scalar_text_error=True):
    """收集数字：区域里忽略文本/空/布尔；标量文本数字算数、非数字文本报错（Excel 行为）。"""
    nums = []
    for v, in_range in _flatten_args(sheet, arg_nodes):
        if _is_error(v):
            return v
        if isinstance(v, bool):
            if not in_range:
                nums.append(1.0 if v else 0.0)
            continue
        if isinstance(v, (int, float)):
            nums.append(float(v))
        elif v is None or (isinstance(v, str) and v.strip() == ""):
            if not in_range and isinstance(v, str) and scalar_text_error:
                return "#VALUE!"
            continue
        elif isinstance(v, str):
            num = _to_number(v)
            if _is_error(num):
                if not in_range and scalar_text_error:
                    return "#VALUE!"
                continue
            if not in_range:
                nums.append(num)
    return nums


def _criteria_match(value, criteria) -> bool:
    """COUNTIF/SUMIF 条件：数字、">=60"、"<>苹果"、通配符 * ?、空。"""
    if _is_error(value):
        return False
    if criteria is None:
        return value is None or value == ""
    if isinstance(criteria, bool):
        return value is criteria
    if isinstance(criteria, (int, float)):
        num = _to_number(value) if value is not None else "#VALUE!"
        return not _is_error(num) and num == float(criteria)
    s = str(criteria).strip()
    m = re.match(r"^(>=|<=|<>|>|<|=)(.*)$", s, re.S)
    if m:
        op, rest = m.group(1), m.group(2).strip()
        if rest == "":
            empty = value is None or value == ""
            return empty if op in ("=", "<=") else (not empty if op == "<>" else False)
        rest_num = _to_number(rest)
        val_num = _to_number(value) if value is not None else "#VALUE!"
        if not _is_error(rest_num) and not _is_error(val_num) and not isinstance(value, bool):
            return _compare(op, val_num, rest_num)
        return _compare(op, _to_text(value), rest)
    # 纯文本/数字文本：通配符匹配（不区分大小写）
    if "*" in s or "?" in s:
        pattern = ""
        i = 0
        while i < len(s):
            ch = s[i]
            if ch == "~" and i + 1 < len(s):
                pattern += re.escape(s[i + 1]); i += 2
            elif ch == "*":
                pattern += ".*"; i += 1
            elif ch == "?":
                pattern += "."; i += 1
            else:
                pattern += re.escape(ch); i += 1
        return re.fullmatch(pattern, _to_text(value), re.I | re.S) is not None
    crit_num, val_num = _to_number(s), _to_number(value) if value is not None else "#VALUE!"
    if not _is_error(crit_num) and not _is_error(val_num) and not isinstance(value, bool):
        return crit_num == val_num
    return _to_text(value).casefold() == s.casefold()


def _round_half_away(x, digits):
    factor = 10 ** digits
    return _math.floor(abs(x) * factor + 0.5) / factor * (1 if x >= 0 else -1)


def _call_function(sheet, name, args):
    # 惰性求值：IF / IFERROR / IFNA 只算需要的分支
    if name == "IF":
        if not (2 <= len(args) <= 3):
            return "#VALUE!"
        cond = _to_bool(sheet.eval(args[0]))
        if _is_error(cond):
            return cond
        if cond:
            return sheet.eval(args[1])
        return sheet.eval(args[2]) if len(args) == 3 else False
    if name in ("IFERROR", "IFNA"):
        if len(args) != 2:
            return "#VALUE!"
        try:
            v = sheet.eval(args[0])
        except OfficeError:
            v = "#NAME?"
        if _is_error(v) and (name == "IFERROR" or v == "#N/A"):
            return sheet.eval(args[1])
        return v
    if name == "TRUE":
        return True
    if name == "FALSE":
        return False
    if name == "PI":
        return _math.pi
    if name == "TODAY":
        return _date.today().isoformat()
    if name == "NOW":
        from datetime import datetime
        return datetime.now().strftime("%Y-%m-%d %H:%M")

    fn = _FUNCTIONS.get(name)
    if fn is None:
        return "#NAME?"
    try:
        return fn(sheet, args)
    except OfficeError:
        raise
    except Exception:
        return "#VALUE!"


def _need_args(args, lo, hi=None):
    if len(args) < lo or (hi is not None and len(args) > hi):
        return False
    return True


def _fn_sum(sheet, args):
    nums = _numbers(sheet, args)
    return nums if _is_error(nums) else sum(nums)


def _fn_average(sheet, args):
    nums = _numbers(sheet, args)
    if _is_error(nums):
        return nums
    return sum(nums) / len(nums) if nums else "#DIV/0!"


def _fn_count(sheet, args):
    nums = _numbers(sheet, args, scalar_text_error=False)
    return nums if _is_error(nums) else float(len(nums))


def _fn_counta(sheet, args):
    n = 0
    for v, _in_range in _flatten_args(sheet, args):
        if v is not None and v != "":
            n += 1
    return float(n)


def _fn_countblank(sheet, args):
    return float(sum(1 for v, _ in _flatten_args(sheet, args) if v is None or v == ""))


def _fn_max(sheet, args):
    nums = _numbers(sheet, args)
    return nums if _is_error(nums) else (max(nums) if nums else 0.0)


def _fn_min(sheet, args):
    nums = _numbers(sheet, args)
    return nums if _is_error(nums) else (min(nums) if nums else 0.0)


def _fn_median(sheet, args):
    nums = _numbers(sheet, args)
    if _is_error(nums):
        return nums
    return statistics.median(nums) if nums else "#NUM!"


def _fn_stdev(sheet, args, sample=True):
    nums = _numbers(sheet, args)
    if _is_error(nums):
        return nums
    if sample:
        return statistics.stdev(nums) if len(nums) >= 2 else "#DIV/0!"
    return statistics.pstdev(nums) if nums else "#DIV/0!"


def _scalar_numbers(sheet, args, count):
    if not _need_args(args, count, count):
        return "#VALUE!"
    vals = []
    for node in args:
        v = _to_number(sheet.eval(node))
        if _is_error(v):
            return v
        vals.append(v)
    return vals


def _fn_round(sheet, args, mode="round"):
    if not _need_args(args, 1, 2):
        return "#VALUE!"
    x = _to_number(sheet.eval(args[0]))
    digits = int(_to_number(sheet.eval(args[1]))) if len(args) == 2 else 0
    if _is_error(x) or _is_error(digits):
        return "#VALUE!"
    factor = 10 ** digits
    if mode == "round":
        return _round_half_away(x, digits)
    if mode == "up":
        return _math.ceil(abs(x) * factor) / factor * (1 if x >= 0 else -1)
    return _math.floor(abs(x) * factor) / factor * (1 if x >= 0 else -1)


def _fn_abs(sheet, args):
    vals = _scalar_numbers(sheet, args, 1)
    return vals if _is_error(vals) else abs(vals[0])


def _fn_int(sheet, args):
    vals = _scalar_numbers(sheet, args, 1)
    return vals if _is_error(vals) else float(_math.floor(vals[0]))


def _fn_sqrt(sheet, args):
    vals = _scalar_numbers(sheet, args, 1)
    if _is_error(vals):
        return vals
    return _math.sqrt(vals[0]) if vals[0] >= 0 else "#NUM!"


def _fn_power(sheet, args):
    vals = _scalar_numbers(sheet, args, 2)
    if _is_error(vals):
        return vals
    try:
        r = vals[0] ** vals[1]
        return r if isinstance(r, float) and _math.isfinite(r) else "#NUM!"
    except (OverflowError, ZeroDivisionError, ValueError):
        return "#NUM!"


def _fn_mod(sheet, args):
    vals = _scalar_numbers(sheet, args, 2)
    if _is_error(vals):
        return vals
    return "#DIV/0!" if vals[1] == 0 else vals[0] % vals[1]


def _fn_and_or(sheet, args, is_and):
    vals = []
    for v, _in_range in _flatten_args(sheet, args):
        if _is_error(v):
            return v
        if v is None or isinstance(v, str) and v.strip().upper() not in ("TRUE", "FALSE"):
            if isinstance(v, str) and v.strip() == "":
                continue
            if isinstance(v, str):
                num = _to_number(v)
                if _is_error(num):
                    continue
                vals.append(num != 0)
                continue
            continue
        b = _to_bool(v)
        if _is_error(b):
            return b
        vals.append(b)
    if not vals:
        return "#VALUE!"
    return all(vals) if is_and else any(vals)


def _fn_not(sheet, args):
    if not _need_args(args, 1, 1):
        return "#VALUE!"
    b = _to_bool(sheet.eval(args[0]))
    return b if _is_error(b) else not b


def _range_arg(sheet, node):
    v = sheet.eval(node)
    if isinstance(v, _Range):
        return v
    return _Range([[v]])


def _fn_sumif(sheet, args, mode="sum"):
    if not _need_args(args, 2, 3):
        return "#VALUE!"
    crit_range = _range_arg(sheet, args[0])
    criteria = sheet.eval(args[1])
    if _is_error(criteria):
        return criteria
    target = _range_arg(sheet, args[2]) if len(args) == 3 else crit_range
    total, count = 0.0, 0
    for r in range(crit_range.rows):
        for c in range(crit_range.cols):
            if _criteria_match(crit_range.get(r, c), criteria):
                count += 1
                num = _to_number(target.get(r, c))
                if not _is_error(num) and isinstance(target.get(r, c), (int, float)) \
                        and not isinstance(target.get(r, c), bool):
                    total += num
    if mode == "count":
        return float(count)
    if mode == "average":
        # AVERAGEIF 按实际参与平均的数字个数
        nums = []
        for r in range(crit_range.rows):
            for c in range(crit_range.cols):
                if _criteria_match(crit_range.get(r, c), criteria):
                    v = target.get(r, c)
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        nums.append(float(v))
        return sum(nums) / len(nums) if nums else "#DIV/0!"
    return total


def _fn_countif(sheet, args):
    if not _need_args(args, 2, 2):
        return "#VALUE!"
    return _fn_sumif(sheet, args, mode="count")


def _fn_averageif(sheet, args):
    return _fn_sumif(sheet, args, mode="average")


def _fn_ifs(sheet, args, mode):
    """SUMIFS(求和区,条件区1,条件1,...) / COUNTIFS(条件区1,条件1,...) / AVERAGEIFS"""
    if mode == "count":
        if len(args) < 2 or len(args) % 2:
            return "#VALUE!"
        target, pairs = None, list(zip(args[0::2], args[1::2]))
    else:
        if len(args) < 3 or len(args) % 2 == 0:
            return "#VALUE!"
        target = _range_arg(sheet, args[0])
        pairs = list(zip(args[1::2], args[2::2]))
    ranges = [(_range_arg(sheet, r), sheet.eval(c)) for r, c in pairs]
    for _rng, crit in ranges:
        if _is_error(crit):
            return crit
    base = ranges[0][0]
    total, count, nums = 0.0, 0, []
    for r in range(base.rows):
        for c in range(base.cols):
            if all(_criteria_match(rng.get(r, c), crit) for rng, crit in ranges):
                count += 1
                if target is not None:
                    v = target.get(r, c)
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        total += float(v)
                        nums.append(float(v))
    if mode == "count":
        return float(count)
    if mode == "average":
        return sum(nums) / len(nums) if nums else "#DIV/0!"
    return total


def _lookup_equal(a, b) -> bool:
    if _is_error(a) or _is_error(b):
        return False
    na, nb = _to_number(a), _to_number(b)
    if not _is_error(na) and not _is_error(nb) and not isinstance(a, bool) \
            and not isinstance(b, bool) and a is not None and b is not None \
            and not (isinstance(a, str) and isinstance(b, str)):
        return na == nb
    return _to_text(a).casefold() == _to_text(b).casefold()


def _fn_vlookup(sheet, args):
    if not _need_args(args, 3, 4):
        return "#VALUE!"
    lookup = sheet.eval(args[0])
    table = _range_arg(sheet, args[1])
    col = _to_number(sheet.eval(args[2]))
    if _is_error(lookup) or _is_error(col):
        return lookup if _is_error(lookup) else col
    col = int(col)
    if col < 1:
        return "#VALUE!"
    if col > table.cols:
        return "#REF!"
    exact = True
    if len(args) == 4:
        flag = sheet.eval(args[3])
        exact = not (_to_bool(flag) is True)
    found = None
    for r in range(table.rows):
        first = table.get(r, 0)
        if exact:
            if _lookup_equal(first, lookup):
                return table.get(r, col - 1) if table.get(r, col - 1) is not None else 0.0
        else:
            if _compare("<=", first, lookup) is True:
                found = r
            else:
                break
    if not exact and found is not None:
        v = table.get(found, col - 1)
        return v if v is not None else 0.0
    return "#N/A"


def _fn_xlookup(sheet, args):
    if not _need_args(args, 3, 4):
        return "#VALUE!"
    lookup = sheet.eval(args[0])
    look_range = _range_arg(sheet, args[1]).flat()
    ret_range = _range_arg(sheet, args[2]).flat()
    for i, v in enumerate(look_range):
        if _lookup_equal(v, lookup):
            result = ret_range[i] if i < len(ret_range) else "#REF!"
            return result if result is not None else 0.0
    if len(args) == 4:
        return sheet.eval(args[3])
    return "#N/A"


def _fn_index(sheet, args):
    if not _need_args(args, 2, 3):
        return "#VALUE!"
    table = _range_arg(sheet, args[0])
    row = _to_number(sheet.eval(args[1]))
    if _is_error(row):
        return row
    row = int(row)
    if len(args) == 3:
        col = _to_number(sheet.eval(args[2]))
        if _is_error(col):
            return col
        col = int(col)
    elif table.rows == 1:
        col, row = row, 1
    else:
        col = 1
    if not (1 <= row <= table.rows and 1 <= col <= table.cols):
        return "#REF!"
    v = table.get(row - 1, col - 1)
    return v if v is not None else 0.0


def _fn_match(sheet, args):
    if not _need_args(args, 2, 3):
        return "#VALUE!"
    lookup = sheet.eval(args[0])
    values = _range_arg(sheet, args[1]).flat()
    mtype = 1
    if len(args) == 3:
        mtype = _to_number(sheet.eval(args[2]))
        if _is_error(mtype):
            return mtype
        mtype = int(mtype)
    if mtype == 0:
        for i, v in enumerate(values, 1):
            if _lookup_equal(v, lookup):
                return float(i)
        return "#N/A"
    found = None
    for i, v in enumerate(values, 1):
        if mtype == 1 and _compare("<=", v, lookup) is True:
            found = i
        elif mtype == -1 and _compare(">=", v, lookup) is True:
            found = i
    return float(found) if found else "#N/A"


def _fn_concat(sheet, args):
    parts = []
    for v, _in_range in _flatten_args(sheet, args):
        if _is_error(v):
            return v
        parts.append(_to_text(v))
    return "".join(parts)


def _fn_textjoin(sheet, args):
    if len(args) < 3:
        return "#VALUE!"
    delim = _to_text(sheet.eval(args[0]))
    ignore = _to_bool(sheet.eval(args[1])) is True
    parts = []
    for v, _in_range in _flatten_args(sheet, args[2:]):
        if _is_error(v):
            return v
        t = _to_text(v)
        if ignore and t == "":
            continue
        parts.append(t)
    return delim.join(parts)


def _fn_left_right(sheet, args, left=True):
    if not _need_args(args, 1, 2):
        return "#VALUE!"
    text = _to_text(sheet.eval(args[0]))
    n = int(_to_number(sheet.eval(args[1]))) if len(args) == 2 else 1
    if n < 0:
        return "#VALUE!"
    return text[:n] if left else (text[-n:] if n else "")


def _fn_mid(sheet, args):
    if not _need_args(args, 3, 3):
        return "#VALUE!"
    text = _to_text(sheet.eval(args[0]))
    start = int(_to_number(sheet.eval(args[1])))
    n = int(_to_number(sheet.eval(args[2])))
    if start < 1 or n < 0:
        return "#VALUE!"
    return text[start - 1:start - 1 + n]


def _fn_len(sheet, args):
    if not _need_args(args, 1, 1):
        return "#VALUE!"
    return float(len(_to_text(sheet.eval(args[0]))))


def _fn_upper_lower_trim(sheet, args, mode):
    if not _need_args(args, 1, 1):
        return "#VALUE!"
    text = _to_text(sheet.eval(args[0]))
    if mode == "upper":
        return text.upper()
    if mode == "lower":
        return text.lower()
    return re.sub(r"\s+", " ", text).strip()


def _fn_value(sheet, args):
    if not _need_args(args, 1, 1):
        return "#VALUE!"
    return _to_number(sheet.eval(args[0]))


def _fn_text(sheet, args):
    """TEXT(值,格式)：支持 0/0.00/#,##0/0.0% 等常用数字格式。"""
    if not _need_args(args, 2, 2):
        return "#VALUE!"
    value = sheet.eval(args[0])
    fmt = _to_text(sheet.eval(args[1]))
    num = _to_number(value)
    if _is_error(num):
        return _to_text(value)
    percent = "%" in fmt
    if percent:
        num *= 100
    decimals = len(fmt.split(".")[1].rstrip("%")) if "." in fmt else 0
    decimals = len(re.sub(r"[^0#]", "", fmt.split(".")[1])) if "." in fmt else 0
    if "," in fmt:
        text = f"{num:,.{decimals}f}"
    else:
        text = f"{num:.{decimals}f}"
    return text + ("%" if percent else "")


def _fn_find(sheet, args, ci=False):
    if not _need_args(args, 2, 3):
        return "#VALUE!"
    needle = _to_text(sheet.eval(args[0]))
    hay = _to_text(sheet.eval(args[1]))
    start = int(_to_number(sheet.eval(args[2]))) if len(args) == 3 else 1
    idx = (hay.casefold().find(needle.casefold(), start - 1) if ci
           else hay.find(needle, start - 1))
    return float(idx + 1) if idx >= 0 else "#VALUE!"


def _fn_substitute(sheet, args):
    if not _need_args(args, 3, 3):
        return "#VALUE!"
    return _to_text(sheet.eval(args[0])).replace(
        _to_text(sheet.eval(args[1])), _to_text(sheet.eval(args[2])))


def _fn_rept(sheet, args):
    if not _need_args(args, 2, 2):
        return "#VALUE!"
    n = int(_to_number(sheet.eval(args[1])))
    if n < 0 or n > 10000:
        return "#VALUE!"
    return _to_text(sheet.eval(args[0])) * n


def _fn_is(sheet, args, mode):
    if not _need_args(args, 1, 1):
        return "#VALUE!"
    v = sheet.eval(args[0])
    if mode == "number":
        return isinstance(v, (int, float)) and not isinstance(v, bool)
    if mode == "text":
        return isinstance(v, str) and not _is_error(v)
    if mode == "error":
        return _is_error(v)
    if mode == "na":
        return v == "#N/A"
    return v is None or v == ""


def _fn_large_small(sheet, args, large=True):
    if not _need_args(args, 2, 2):
        return "#VALUE!"
    nums = _numbers(sheet, [args[0]])
    if _is_error(nums):
        return nums
    k = int(_to_number(sheet.eval(args[1])))
    nums.sort(reverse=large)
    return nums[k - 1] if 1 <= k <= len(nums) else "#NUM!"


def _fn_product(sheet, args):
    nums = _numbers(sheet, args)
    if _is_error(nums):
        return nums
    result = 1.0
    for n in nums:
        result *= n
    return result if nums else 0.0


def _fn_sumproduct(sheet, args):
    if not args:
        return "#VALUE!"
    ranges = [_range_arg(sheet, a) for a in args]
    rows, cols = ranges[0].rows, ranges[0].cols
    if any(r.rows != rows or r.cols != cols for r in ranges):
        return "#VALUE!"
    total = 0.0
    for r in range(rows):
        for c in range(cols):
            prod = 1.0
            for rng in ranges:
                num = _to_number(rng.get(r, c))
                prod *= 0.0 if _is_error(num) else num
            total += prod
    return total


# ---- v1.5 正则公式三件套（学 ONLYOFFICE 9.3 / Excel REGEX* 函数）----
# REGEXTEST(text,pattern[,flags]) / REGEXEXTRACT(text,pattern[,group]) /
# REGEXREPLACE(text,pattern,replacement[,occurrence])。自写标准库 re 实现。
# 安全：pattern 长度上限、text 长度上限，非法正则/未知 flag 返回 #VALUE!
# 不崩；flags 只支持 i（忽略大小写）/m（多行 ^$）/s（. 匹配换行），
# 也可在 pattern 里用内联 (?i) 等。注意 Python re 语法与 Excel/JS 正则
# 大体一致但细节有别（如 \d 含全角数字？Python 默认 Unicode，Excel 偏 ASCII）。
_REGEX_PATTERN_MAX = 500
_REGEX_TEXT_MAX = 100000


def _regex_arg_text(v):
    """公式参数转文本；错误值原样传播，多格区域 #VALUE!。返回 (text, error)。"""
    if _is_error(v):
        return None, v
    if isinstance(v, _Range) and len(v.flat()) != 1:
        return None, "#VALUE!"
    return _to_text(v), None


def _compile_regex(pattern, flags_text=""):
    """编译正则；失败返回 None（调用方给 #VALUE!）。flags 只认 i/m/s。"""
    if not pattern or len(pattern) > _REGEX_PATTERN_MAX:
        return None
    flags = 0
    for ch in str(flags_text or ""):
        low = ch.lower()
        if low == "i":
            flags |= re.IGNORECASE
        elif low == "m":
            flags |= re.MULTILINE
        elif low == "s":
            flags |= re.DOTALL
        elif ch.isspace():
            continue
        else:
            return None  # 未知 flag：报错值，不静默忽略
    try:
        return re.compile(pattern, flags)
    except re.error:
        return None


def _regex_inputs(sheet, args, lo, hi):
    """取 (text, compiled) 或错误值字符串。"""
    if not _need_args(args, lo, hi):
        return "#VALUE!"
    text, err = _regex_arg_text(sheet.eval(args[0]))
    if err:
        return err
    pattern, err = _regex_arg_text(sheet.eval(args[1]))
    if err:
        return err
    if len(text) > _REGEX_TEXT_MAX:
        return "#VALUE!"
    return text, pattern


def _fn_regex_test(sheet, args):
    got = _regex_inputs(sheet, args, 2, 3)
    if isinstance(got, str):
        return got
    text, pattern = got
    flags_text = ""
    if len(args) == 3:
        flags_text, err = _regex_arg_text(sheet.eval(args[2]))
        if err:
            return err
    rx = _compile_regex(pattern, flags_text)
    if rx is None:
        return "#VALUE!"
    return rx.search(text) is not None


def _fn_regex_extract(sheet, args):
    got = _regex_inputs(sheet, args, 2, 3)
    if isinstance(got, str):
        return got
    text, pattern = got
    group = 0
    if len(args) == 3:
        num = _to_number(sheet.eval(args[2]))
        if _is_error(num) or num != int(num) or num < 0:
            return "#VALUE!"
        group = int(num)
    rx = _compile_regex(pattern)
    if rx is None or group > rx.groups:
        return "#VALUE!"
    m = rx.search(text)
    if m is None or m.group(group) is None:
        return "#N/A"
    return m.group(group)


def _fn_regex_replace(sheet, args):
    got = _regex_inputs(sheet, args, 3, 4)
    if isinstance(got, str):
        return got
    text, pattern = got
    replacement, err = _regex_arg_text(sheet.eval(args[2]))
    if err:
        return err
    occurrence = 0
    if len(args) == 4:
        num = _to_number(sheet.eval(args[3]))
        if _is_error(num) or num != int(num) or num < 0:
            return "#VALUE!"
        occurrence = int(num)
    rx = _compile_regex(pattern)
    if rx is None:
        return "#VALUE!"

    def expand(m):
        # 替换串支持 Excel 式 $1/$&/$$，也兼容 Python 式 \1
        out, i = [], 0
        while i < len(replacement):
            ch = replacement[i]
            nxt = replacement[i + 1] if i + 1 < len(replacement) else ""
            if ch == "$" and nxt == "$":
                out.append("$"); i += 2
            elif ch == "$" and nxt == "&":
                out.append(m.group(0)); i += 2
            elif ch in "$\\" and nxt.isdigit():
                g = int(nxt)
                out.append(m.group(g) if g <= rx.groups and m.group(g) else "")
                i += 2
            else:
                out.append(ch); i += 1
        return "".join(out)

    if occurrence == 0:
        return rx.sub(expand, text)
    seen = {"n": 0}

    def nth(m):
        seen["n"] += 1
        return expand(m) if seen["n"] == occurrence else m.group(0)

    return rx.sub(nth, text)


_FUNCTIONS = {
    "SUM": _fn_sum, "AVERAGE": _fn_average, "COUNT": _fn_count, "COUNTA": _fn_counta,
    "COUNTBLANK": _fn_countblank, "MAX": _fn_max, "MIN": _fn_min, "MEDIAN": _fn_median,
    "STDEV": lambda s, a: _fn_stdev(s, a, True), "STDEV.S": lambda s, a: _fn_stdev(s, a, True),
    "STDEVP": lambda s, a: _fn_stdev(s, a, False), "STDEV.P": lambda s, a: _fn_stdev(s, a, False),
    "ROUND": lambda s, a: _fn_round(s, a, "round"),
    "ROUNDUP": lambda s, a: _fn_round(s, a, "up"),
    "ROUNDDOWN": lambda s, a: _fn_round(s, a, "down"),
    "ABS": _fn_abs, "INT": _fn_int, "SQRT": _fn_sqrt, "POWER": _fn_power, "MOD": _fn_mod,
    "AND": lambda s, a: _fn_and_or(s, a, True), "OR": lambda s, a: _fn_and_or(s, a, False),
    "NOT": _fn_not,
    "SUMIF": lambda s, a: _fn_sumif(s, a, "sum"), "COUNTIF": _fn_countif,
    "AVERAGEIF": _fn_averageif,
    "SUMIFS": lambda s, a: _fn_ifs(s, a, "sum"),
    "COUNTIFS": lambda s, a: _fn_ifs(s, a, "count"),
    "AVERAGEIFS": lambda s, a: _fn_ifs(s, a, "average"),
    "VLOOKUP": _fn_vlookup, "XLOOKUP": _fn_xlookup, "INDEX": _fn_index, "MATCH": _fn_match,
    "CONCAT": _fn_concat, "CONCATENATE": _fn_concat, "TEXTJOIN": _fn_textjoin,
    "LEFT": lambda s, a: _fn_left_right(s, a, True),
    "RIGHT": lambda s, a: _fn_left_right(s, a, False),
    "MID": _fn_mid, "LEN": _fn_len,
    "UPPER": lambda s, a: _fn_upper_lower_trim(s, a, "upper"),
    "LOWER": lambda s, a: _fn_upper_lower_trim(s, a, "lower"),
    "TRIM": lambda s, a: _fn_upper_lower_trim(s, a, "trim"),
    "VALUE": _fn_value, "TEXT": _fn_text,
    "FIND": lambda s, a: _fn_find(s, a, False), "SEARCH": lambda s, a: _fn_find(s, a, True),
    "SUBSTITUTE": _fn_substitute, "REPT": _fn_rept,
    "ISNUMBER": lambda s, a: _fn_is(s, a, "number"),
    "ISTEXT": lambda s, a: _fn_is(s, a, "text"),
    "ISERROR": lambda s, a: _fn_is(s, a, "error"),
    "ISNA": lambda s, a: _fn_is(s, a, "na"),
    "ISBLANK": lambda s, a: _fn_is(s, a, "blank"),
    "LARGE": lambda s, a: _fn_large_small(s, a, True),
    "SMALL": lambda s, a: _fn_large_small(s, a, False),
    "PRODUCT": _fn_product, "SUMPRODUCT": _fn_sumproduct,
    "REGEXTEST": _fn_regex_test, "REGEXEXTRACT": _fn_regex_extract,
    "REGEXREPLACE": _fn_regex_replace,
}
SUPPORTED_FUNCTIONS = sorted(list(_FUNCTIONS) + ["IF", "IFERROR", "IFNA", "TRUE", "FALSE",
                                                  "PI", "TODAY", "NOW"])


def evaluate_formula(formula, rows=None):
    """对一张表（rows，二维字符串）求一个公式，如 =SUM(B2:B5)。

    返回数字/文本/布尔/None，或 Excel 错误值字符串（#DIV/0! 等）。
    公式语法错抛 OfficeError（人话）。"""
    sheet = _Sheet(rows or [])
    return sheet.eval(_parse_formula(formula, len(sheet.rows)))


def evaluate_table_values(rows) -> list[list]:
    """整表求值：公式格算出值，其余格保持原样（数字转 float）。"""
    sheet = _Sheet(rows)
    width = max((len(r) for r in rows), default=0)
    return [[sheet.cell(r, c) if c < len(rows[r]) else None
             for c in range(len(rows[r]))] for r in range(len(rows))]


def evaluate_table(rows) -> list[list[str]]:
    """整表求值成显示文本（公式格变结果，错误格显示 #DIV/0! 等）。"""
    values = evaluate_table_values(rows)
    return [[format_cell_value(v) if not isinstance(v, str) or _is_error(v) else v
             for v in row] for row in values]


def table_formula_report(rows) -> dict:
    """公式体检：几个公式、哪些格出错、循环引用在哪。"""
    sheet = _Sheet(rows)
    formulas, errors = 0, {}
    for r, row in enumerate(rows):
        for c, raw in enumerate(row):
            if str(raw or "").strip().startswith("="):
                formulas += 1
                value = sheet.cell(r, c)
                if _is_error(value):
                    errors[cell_ref(r, c)] = value
    return {"formulas": formulas, "errors": errors}


# ---------------------------------------------------------------- v1.2 图表与数据整理
# 学 WPS/Calc 图表选型（比大小柱状、看趋势折线、看占比饼图且分类别超 6 类、
# 条形图放长分类名）+ openpyxl 原生图表对象（不是贴图，WPS/Excel 里可编辑，
# 坐标轴 delete=False 才显示）+ Grist summary table 分组汇总（透视表轻量版）。
CHART_KINDS = {"bar": "柱状图", "column": "柱状图", "柱状图": "柱状图",
               "hbar": "条形图", "条形图": "条形图",
               "line": "折线图", "折线图": "折线图",
               "pie": "饼图", "饼图": "饼图"}
_CHART_COLORS = ["#2f7cf6", "#f28e2b", "#59a14f", "#e15759",
                 "#b07aa1", "#76b7b2", "#edc948", "#ff9da7"]


def read_table(path) -> list[list[str]]:
    """统一读 csv/xlsx（xlsx 优先公式文本，供引擎重算）。"""
    ext = Path(path).suffix.lower()
    if ext == ".xlsx":
        return xlsx_to_rows(path, formulas=True)
    if ext == ".ods":
        return ods_to_rows(path, formulas=True)
    if ext in (".csv", ".tsv", ".txt"):
        return read_csv_rows(path)
    raise OfficeError(f"表格只支持 csv/xlsx/ods：{Path(path).name}")


def xlsx_computed_rows(path) -> list[list[str]]:
    """xlsx 读成显示值：公式用本机引擎重算；引擎算不出的（不支持的函数）
    回退到文件里 Excel/WPS 存的缓存值，不装懂。"""
    formula_rows = xlsx_to_rows(path, formulas=True)
    cached_rows = xlsx_to_rows(path, formulas=False)
    computed = evaluate_table(formula_rows)
    for r, row in enumerate(formula_rows):
        for c, raw in enumerate(row):
            if str(raw or "").strip().startswith("=") and _is_error(computed[r][c]):
                cached = cached_rows[r][c] if r < len(cached_rows) and c < len(cached_rows[r]) else ""
                if cached and not str(cached).startswith("="):
                    computed[r][c] = cached
    return computed


def resolve_column(rows, spec, what="列") -> int:
    """列规格：表头名 / 列字母(B) / 第几列(2) 都认。"""
    if isinstance(spec, int):
        idx = spec - 1
    else:
        s = str(spec).strip()
        if not s:
            raise OfficeError(f"请指定{what}")
        header = rows[0] if rows else []
        if s in header:
            return header.index(s)
        if s.isdigit():
            idx = int(s) - 1
        elif re.fullmatch(r"[A-Za-z]{1,3}", s):
            idx = _col_letters_to_index(s)
        else:
            raise OfficeError(
                f"找不到{what}「{s}」；表头有：{'、'.join(str(h) for h in header) or '（空）'}")
    width = max((len(r) for r in rows), default=0)
    if not (0 <= idx < width):
        raise OfficeError(f"{what}超出范围：第{idx + 1}列，表共 {width} 列")
    return idx


def _chart_data(rows, label_col, value_cols):
    if len(rows) < 2:
        raise OfficeError("表格至少要有表头和一行数据才能画图")
    computed = evaluate_table_values(rows)
    li = resolve_column(rows, label_col, "分类列")
    if value_cols:
        if isinstance(value_cols, str):
            value_cols = [v for v in re.split(r"[,，]", value_cols) if v.strip()]
        vis = [resolve_column(rows, v, "数值列") for v in value_cols]
    else:
        vis = []
        for ci in range(max(len(r) for r in rows)):
            if ci == li:
                continue
            if any(isinstance(computed[r][ci], (int, float))
                   and not isinstance(computed[r][ci], bool)
                   for r in range(1, len(rows)) if ci < len(computed[r])):
                vis.append(ci)
        if not vis:
            raise OfficeError("没有找到数值列，请用 --values 指定")
    labels, series = [], [[] for _ in vis]
    for r in range(1, len(rows)):
        label = _to_text(computed[r][li]) if li < len(computed[r]) else ""
        vals = []
        for ci in vis:
            v = computed[r][ci] if ci < len(computed[r]) else None
            if v is None or v == "":
                vals.append(0.0)
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                vals.append(float(v))
            elif _is_error(v):
                raise OfficeError(f"{cell_ref(r, ci)} 是错误值 {v}，先修好公式再画图")
            else:
                raise OfficeError(f"{cell_ref(r, ci)} 不是数字（{v}），画不了图")
        if label == "" and all(v == 0 for v in vals):
            continue
        labels.append(label or f"第{r + 1}行")
        for i, v in enumerate(vals):
            series[i].append(v)
    if not labels:
        raise OfficeError("没有可画的数据行")
    names = [str(rows[0][ci]) if ci < len(rows[0]) and rows[0][ci]
             else f"{col_index_to_letters(ci)}列" for ci in vis]
    return labels, names, series


def _load_font(size):
    from PIL import ImageFont
    font_path = next((p for p in _FONT_CANDIDATES if os.path.exists(p)), None)
    return ImageFont.truetype(font_path, size) if font_path else ImageFont.load_default()


def _nice_ticks(vmin, vmax, count=5):
    if vmin == vmax:
        vmax = vmin + 1
    span = vmax - vmin
    step = 10 ** _math.floor(_math.log10(span / count))
    for mult in (1, 2, 2.5, 5, 10):
        if span / (step * mult) <= count:
            step *= mult
            break
    lo = _math.floor(vmin / step) * step
    hi = _math.ceil(vmax / step) * step
    ticks, v = [], lo
    while v <= hi + step / 2:
        ticks.append(round(v, 10))
        v += step
    return lo, hi, ticks


def chart_to_png(rows, kind="bar", label_col=1, value_cols=None, title="", out=None) -> Path:
    """把表格画成图表 PNG（柱状/条形/折线/饼图），公式先求值。

    选型学 WPS 教程：比大小用柱状、趋势用折线、占比用饼图（分类多用条形）。
    中文字体自动找系统字体；数值标签、图例、网格线齐全。"""
    PIL_Image = _need("PIL.Image", "Pillow")
    from PIL import ImageDraw
    kind_cn = CHART_KINDS.get(str(kind).strip().lower()) or CHART_KINDS.get(str(kind).strip())
    if not kind_cn:
        raise OfficeError(f"图表类型不认识：{kind}（bar柱状/hbar条形/line折线/pie饼图）")
    labels, names, series = _chart_data(rows, label_col, value_cols)
    if kind_cn == "饼图":
        if len(series) > 1:
            series, names = series[:1], names[:1]
        if any(v < 0 for v in series[0]):
            raise OfficeError("饼图不能有负数，占比请用柱状图")
        if sum(series[0]) <= 0:
            raise OfficeError("饼图数值总和为 0，画不出来")
    W, H = 1200, 750
    img = PIL_Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    title_font, font, small = _load_font(34), _load_font(22), _load_font(19)
    chart_title = title or (names[0] + kind_cn if len(names) == 1 else kind_cn)
    d.text((W // 2, 42), chart_title, fill="#1c1e21", font=title_font, anchor="mm")

    def legend(x, y, items):
        for i, (name, color) in enumerate(items):
            yy = y + i * 32
            d.rectangle([x, yy, x + 22, yy + 22], fill=color)
            d.text((x + 30, yy + 11), name, fill="#1c1e21", font=font, anchor="lm")

    if kind_cn == "饼图":
        total = sum(series[0])
        box = [170, 120, 730, 680]
        start = -90.0
        legend_items = []
        for i, (label, v) in enumerate(zip(labels, series[0])):
            sweep = 360 * v / total
            color = _CHART_COLORS[i % len(_CHART_COLORS)]
            if sweep > 0:
                d.pieslice(box, start, start + sweep, fill=color, outline="white", width=3)
            legend_items.append((f"{label}  {format_cell_value(v)}（{v / total:.1%}）", color))
            start += sweep
        legend(790, 150, legend_items)
    elif kind_cn == "条形图":
        left, right, top, bottom = 230, 1080, 110, 660
        all_vals = [v for s in series for v in s]
        lo, hi, ticks = _nice_ticks(min(0, min(all_vals)), max(0, max(all_vals)))
        def x_of(v):
            return left + (v - lo) / (hi - lo) * (right - left)
        for t in ticks:
            x = x_of(t)
            d.line([x, top, x, bottom], fill="#e5e7eb", width=1)
            d.text((x, bottom + 14), format_cell_value(t), fill="#6b7280", font=small, anchor="ma")
        d.line([x_of(0), top, x_of(0), bottom], fill="#9aa3af", width=2)
        slot = (bottom - top) / len(labels)
        bar_h = min(34, slot * 0.72 / len(series))
        for i, label in enumerate(labels):
            cy = top + slot * (i + 0.5)
            d.text((left - 14, cy), label[:12], fill="#1c1e21", font=font, anchor="rm")
            for j, s in enumerate(series):
                v = s[i]
                y0 = cy - bar_h * len(series) / 2 + j * bar_h
                d.rectangle([min(x_of(0), x_of(v)), y0 + 2, max(x_of(0), x_of(v)), y0 + bar_h - 2],
                            fill=_CHART_COLORS[j % len(_CHART_COLORS)])
                d.text((x_of(v) + (8 if v >= 0 else -8), y0 + bar_h / 2),
                       format_cell_value(v), fill="#374151", font=small,
                       anchor="lm" if v >= 0 else "rm")
        if len(series) > 1:
            legend(left, bottom + 44, [(n, _CHART_COLORS[i % len(_CHART_COLORS)])
                                       for i, n in enumerate(names)])
    else:  # 柱状 / 折线
        left, right, top, bottom = 130, 1120, 110, 590
        all_vals = [v for s in series for v in s]
        lo, hi, ticks = _nice_ticks(min(0, min(all_vals)), max(0, max(all_vals)))
        def y_of(v):
            return bottom - (v - lo) / (hi - lo) * (bottom - top)
        for t in ticks:
            y = y_of(t)
            d.line([left, y, right, y], fill="#e5e7eb", width=1)
            d.text((left - 12, y), format_cell_value(t), fill="#6b7280", font=small, anchor="rm")
        d.line([left, y_of(0), right, y_of(0)], fill="#9aa3af", width=2)
        slot = (right - left) / len(labels)
        for i, label in enumerate(labels):
            cx = left + slot * (i + 0.5)
            # 分类名太长就竖排，避免挤成一团
            if d.textlength(label, font=font) > slot - 6 and len(labels) > 4:
                txt = PIL_Image.new("RGBA", (200, 40), (0, 0, 0, 0))
                ImageDraw.Draw(txt).text((100, 20), label[:10], fill="#1c1e21",
                                         font=font, anchor="mm")
                img.paste(txt.rotate(38, expand=True, resample=PIL_Image.BICUBIC),
                          (int(cx - 70), bottom + 6), txt.rotate(38, expand=True,
                                                                 resample=PIL_Image.BICUBIC))
            else:
                d.text((cx, bottom + 12), label[:12], fill="#1c1e21", font=font, anchor="ma")
            if kind_cn == "柱状图":
                bar_w = min(64, slot * 0.72 / len(series))
                for j, s in enumerate(series):
                    v = s[i]
                    x0 = cx - bar_w * len(series) / 2 + j * bar_w
                    d.rectangle([x0 + 2, min(y_of(0), y_of(v)), x0 + bar_w - 2,
                                 max(y_of(0), y_of(v))],
                                fill=_CHART_COLORS[j % len(_CHART_COLORS)])
                    d.text((x0 + bar_w / 2, y_of(v) - 8 if v >= 0 else y_of(v) + 8),
                           format_cell_value(v), fill="#374151", font=small,
                           anchor="mb" if v >= 0 else "ma")
        if kind_cn == "折线图":
            for j, s in enumerate(series):
                color = _CHART_COLORS[j % len(_CHART_COLORS)]
                pts = [(left + slot * (i + 0.5), y_of(v)) for i, v in enumerate(s)]
                if len(pts) > 1:
                    d.line(pts, fill=color, width=4, joint="curve")
                for (x, y), v in zip(pts, s):
                    d.ellipse([x - 6, y - 6, x + 6, y + 6], fill=color, outline="white", width=2)
                    d.text((x, y - 14), format_cell_value(v), fill="#374151",
                           font=small, anchor="mb")
        if len(series) > 1:
            lx = left
            for i, name in enumerate(names):
                d.rectangle([lx, 78, lx + 22, 100], fill=_CHART_COLORS[i % len(_CHART_COLORS)])
                d.text((lx + 30, 89), name, fill="#1c1e21", font=font, anchor="lm")
                lx += 50 + int(d.textlength(name, font=font)) + 30
    out = Path(out) if out else Path("chart.png")
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out)
    return out


def rows_to_xlsx_with_chart(rows, out, kind="bar", label_col=1, value_cols=None,
                            title="") -> Path:
    """生成带原生图表的 xlsx（WPS/Excel 里图表可编辑、随数据变，不是贴图）。

    数据区写求值后的数值（保证打开立刻有图）；公式版请先用 calc 导出。
    需要 openpyxl（打包版自带），缺失时人话提示改用 chart 导出 PNG。"""
    kind_cn = CHART_KINDS.get(str(kind).strip().lower()) or CHART_KINDS.get(str(kind).strip())
    if not kind_cn:
        raise OfficeError(f"图表类型不认识：{kind}（bar柱状/hbar条形/line折线/pie饼图）")
    try:
        import openpyxl
        from openpyxl.chart import BarChart, LineChart, PieChart, Reference
        from openpyxl.chart.label import DataLabelList
    except ImportError:
        raise OfficeError(
            "原生图表 xlsx 需要安装 openpyxl：pip install openpyxl（打包版已自带）；"
            "或改用 chart 命令导出 PNG 图片") from None
    labels, names, series = _chart_data(rows, label_col, value_cols)
    if kind_cn == "饼图" and (any(v < 0 for v in series[0]) or sum(series[0]) <= 0):
        raise OfficeError("饼图不能有负数且总和要大于 0")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"
    computed = evaluate_table(rows)
    for r, row in enumerate(computed, 1):
        for c, val in enumerate(row, 1):
            num = _to_number(val)
            ws.cell(row=r, column=c,
                    value=num if val != "" and not _is_error(num)
                    and re.fullmatch(r"-?\d+(\.\d+)?([eE][+-]?\d+)?", str(val).strip())
                    else (val or None))
    li = resolve_column(rows, label_col, "分类列")
    if value_cols:
        if isinstance(value_cols, str):
            value_cols = [v for v in re.split(r"[,，]", value_cols) if v.strip()]
        vis = [resolve_column(rows, v, "数值列") for v in value_cols]
    else:
        vis = [resolve_column(rows, n, "数值列") for n in names]
    n = len(labels)
    if kind_cn == "饼图":
        chart = PieChart()
        vis = vis[:1]
    elif kind_cn == "折线图":
        chart = LineChart()
    else:
        chart = BarChart()
        if kind_cn == "条形图":
            chart.type = "bar"
    chart.title = title or (names[0] + kind_cn if len(names) == 1 else kind_cn)
    chart.style = 10
    chart.height, chart.width = 9, 18
    for ci in vis:
        data = Reference(ws, min_col=ci + 1, min_row=1, max_row=n + 1)
        chart.add_data(data, titles_from_data=True)
    cats = Reference(ws, min_col=li + 1, min_row=2, max_row=n + 1)
    chart.set_categories(cats)
    if kind_cn != "饼图":
        chart.x_axis.delete = False  # openpyxl 不写这个 Excel 会藏坐标轴
        chart.y_axis.delete = False
        chart.y_axis.title = "、".join(names)
    else:
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showPercent = True
        chart.dataLabels.showCatName = True
    anchor_col = col_index_to_letters(max(len(r) for r in rows) + 1)
    ws.add_chart(chart, f"{anchor_col}2")
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def group_summary(rows, group_col, value_col=None, agg="sum") -> list[list[str]]:
    """分组汇总（透视表轻量版，学 Grist summary table）：按一列分组，
    对数值列求和/平均/计数/最大/最小，附总计行。"""
    if len(rows) < 2:
        raise OfficeError("表格至少要有表头和一行数据")
    agg = str(agg).lower()
    agg_cn = {"sum": "合计", "average": "平均", "avg": "平均", "count": "计数",
              "max": "最大", "min": "最小"}.get(agg)
    if not agg_cn:
        raise OfficeError(f"汇总方式不认识：{agg}（sum/average/count/max/min）")
    gi = resolve_column(rows, group_col, "分组列")
    vi = resolve_column(rows, value_col, "数值列") if value_col else None
    if agg != "count" and vi is None:
        raise OfficeError("求和/平均/最大/最小需要指定数值列（--value）")
    computed = evaluate_table_values(rows)
    groups: dict[str, list[float]] = {}
    counts: dict[str, int] = {}
    for r in range(1, len(rows)):
        key = _to_text(computed[r][gi]) if gi < len(computed[r]) else ""
        key = key or "（空）"
        counts[key] = counts.get(key, 0) + 1
        if vi is not None and vi < len(computed[r]):
            v = computed[r][vi]
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                groups.setdefault(key, []).append(float(v))
            else:
                groups.setdefault(key, [])
        else:
            groups.setdefault(key, [])
    def agg_of(vals, count):
        if agg == "count":
            return float(count)
        if not vals:
            return None
        if agg == "sum":
            return sum(vals)
        if agg in ("average", "avg"):
            return sum(vals) / len(vals)
        if agg == "max":
            return max(vals)
        return min(vals)
    group_name = str(rows[0][gi]) if gi < len(rows[0]) and rows[0][gi] else "分组"
    value_name = (str(rows[0][vi]) if vi is not None and vi < len(rows[0]) and rows[0][vi]
                  else "数值")
    out_rows = [[group_name, f"{value_name}{agg_cn}" if agg != "count" else "计数", "行数"]]
    all_vals = [v for vals in groups.values() for v in vals]
    for key in sorted(groups, key=lambda k: (_to_number(k) if not _is_error(_to_number(k))
                                             else float("inf"), k)):
        out_rows.append([key, format_cell_value(agg_of(groups[key], counts[key])),
                         str(counts[key])])
    total = agg_of(all_vals, sum(counts.values()))
    out_rows.append(["总计", format_cell_value(total), str(sum(counts.values()))])
    return out_rows


def sort_rows(rows, col, descending=False) -> list[list[str]]:
    """按列排序（保留表头；全是数字按数值排，否则按文本排）。"""
    if len(rows) < 2:
        return [list(r) for r in rows]
    ci = resolve_column(rows, col, "排序列")
    computed = evaluate_table_values(rows)
    def key(item):
        r = item[0]
        v = computed[r][ci] if ci < len(computed[r]) else None
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return (0, float(v), "")
        if v is None or v == "":
            return (2, 0.0, "")
        return (1, 0.0, _to_text(v).casefold())
    body = sorted(enumerate(rows[1:], 1), key=key, reverse=bool(descending))
    return [list(rows[0])] + [list(rows[r]) for r, _row in body]


def filter_rows(rows, col, op, value) -> list[list[str]]:
    """按条件筛选（保留表头）：op 为 =/!=/>/>=/</<=/contains（包含）。"""
    if len(rows) < 1:
        return []
    ci = resolve_column(rows, col, "筛选列")
    op = str(op).strip()
    if op not in ("=", "!=", "<>", ">", ">=", "<", "<=", "contains", "包含"):
        raise OfficeError(f"筛选条件不认识：{op}（=/!=/>/>=/</<=/contains）")
    computed = evaluate_table_values(rows)
    out_rows = [list(rows[0])]
    for r in range(1, len(rows)):
        v = computed[r][ci] if ci < len(computed[r]) else None
        if op in ("contains", "包含"):
            ok = str(value).casefold() in _to_text(v).casefold()
        else:
            crit = _to_number(value)
            cell_num = _to_number(v) if v is not None else "#VALUE!"
            if not _is_error(crit) and not _is_error(cell_num) \
                    and isinstance(v, (int, float)) and not isinstance(v, bool):
                ok = cell_num != crit if op in ("!=", "<>") else _compare(op, cell_num, crit)
            else:
                text_v, text_c = _to_text(v).casefold(), str(value).casefold()
                ok = {"=": text_v == text_c, "!=": text_v != text_c,
                      "<>": text_v != text_c, ">": text_v > text_c,
                      ">=": text_v >= text_c, "<": text_v < text_c,
                      "<=": text_v <= text_c}[op]
        if ok:
            out_rows.append(list(rows[r]))
    return out_rows


# ---------------------------------------------------------------- v1.3 文档富文本
# 学 WPS/LibreOffice/ONLYOFFICE 的样式化排版：Markdown 结构 -> 真 docx 样式
# （标题样式/列表编号/表格边框底纹/引用/代码块/超链接/页脚页码），标准库生成，
# 不依赖 python-docx。诚实边界：这是结构化排版，不是所见即所得编辑器。

_INLINE_RE = re.compile(
    r"(`[^`]+`)"                                   # 代码
    r"|(\[[^\]]+\]\((?:https?://|mailto:)[^)\s]+\))"  # 链接
    r"|(\*\*.+?\*\*)"                              # 粗体
    r"|(~~.+?~~)"                                  # 删除线
    r"|(<u>.+?</u>)"                               # 下划线
    r"|(\*[^*]+?\*)"                               # 斜体
)


def _docx_run(text: str, bold=False, italic=False, strike=False, underline=False,
              code=False, color=None, size=None) -> str:
    if not text:
        return ""
    rpr = []
    font = "Consolas" if code else "Microsoft YaHei"
    rpr.append(f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}"/>')
    if bold:
        rpr.append("<w:b/>")
    if italic:
        rpr.append("<w:i/>")
    if strike:
        rpr.append("<w:strike/>")
    if underline:
        rpr.append('<w:u w:val="single"/>')
    if color:
        rpr.append(f'<w:color w:val="{color}"/>')
    if size:
        rpr.append(f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>')
    if code:
        rpr.append('<w:shd w:val="clear" w:fill="F0F0F0"/>')
    return (f"<w:r><w:rPr>{''.join(rpr)}</w:rPr>"
            f'<w:t xml:space="preserve">{xml_escape(text)}</w:t></w:r>')


def _docx_inline(text: str, links: list, **fmt) -> str:
    """Markdown 行内格式 -> docx runs；链接收集到 links 生成关系。"""
    out, pos = [], 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            out.append(_docx_run(text[pos:m.start()], **fmt))
        tok = m.group(0)
        if tok.startswith("`"):
            out.append(_docx_run(tok[1:-1], code=True, **{k: v for k, v in fmt.items()
                                                          if k in ("bold", "italic")}))
        elif tok.startswith("["):
            lm = re.match(r"\[([^\]]+)\]\(([^)]+)\)", tok)
            rid = f"rIdLink{len(links) + 1}"
            links.append((rid, lm.group(2)))
            inner = _docx_inline(lm.group(1), links, underline=True, color="0563C1",
                                 **{k: v for k, v in fmt.items() if k in ("bold", "italic")})
            out.append(f'<w:hyperlink r:id="{rid}">{inner}</w:hyperlink>')
        elif tok.startswith("**"):
            out.append(_docx_inline(tok[2:-2], links, **{**fmt, "bold": True}))
        elif tok.startswith("~~"):
            out.append(_docx_inline(tok[2:-2], links, **{**fmt, "strike": True}))
        elif tok.startswith("<u>"):
            out.append(_docx_inline(tok[3:-4], links, **{**fmt, "underline": True}))
        else:
            out.append(_docx_inline(tok[1:-1], links, **{**fmt, "italic": True}))
        pos = m.end()
    if pos < len(text):
        out.append(_docx_run(text[pos:], **fmt))
    return "".join(out)


def _docx_para(text: str, links: list, style=None, align=None, indent=None,
               shading=None, num_id=None, level=0, size=None, bold=False) -> str:
    ppr = []
    if style:
        ppr.append(f'<w:pStyle w:val="{style}"/>')
    if num_id is not None:
        ppr.append(f"<w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{num_id}\"/></w:numPr>")
    if shading:
        ppr.append(f'<w:shd w:val="clear" w:fill="{shading}"/>')
    if indent is not None:
        ppr.append(f'<w:ind w:left="{indent}"/>')
    if align:
        ppr.append(f'<w:jc w:val="{align}"/>')
    ppr_xml = f"<w:pPr>{''.join(ppr)}</w:pPr>" if ppr else ""
    fmt = {}
    if size:
        fmt["size"] = size
    if bold:
        fmt["bold"] = True
    return f"<w:p>{ppr_xml}{_docx_inline(text, links, **fmt)}</w:p>"


def _split_table_row(line: str) -> list[str]:
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def _is_table_sep(line: str) -> bool:
    cells = _split_table_row(line)
    return bool(cells) and all(re.fullmatch(r":?-{2,}:?", c) for c in cells)


def doc_toc(md: str) -> list[dict]:
    """提取标题目录（学 WPS 自动目录；静态目录无页码，诚实说明）。"""
    toc = []
    in_code = False
    for line in md.splitlines():
        if line.strip().startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            continue
        m = re.match(r"^(#{1,6})\s+(.+?)\s*#*\s*$", line)
        if m:
            toc.append({"level": len(m.group(1)),
                        "text": re.sub(r"[*`~]", "", m.group(2)).strip()})
    return toc


def md_to_docx(text: str, out, title="", author="") -> Path:
    """Markdown/纯文本 -> 富文本 docx：标题样式、粗斜删下划线、链接、列表编号、
    任务清单、表格（边框+表头底纹+对齐）、引用、代码块、分隔线、[TOC] 目录、
    页脚页码。标准库生成，WPS/Word/LibreOffice 打开即有排版。"""
    links: list = []
    body: list[str] = []
    lines = text.splitlines()
    i = 0
    first_heading = ""
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if stripped.startswith("```"):
            i += 1
            code_lines = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            i += 1  # 跳过结束围栏（不存在也不报错）
            for cl in code_lines or [""]:
                body.append(_docx_para(cl if cl else " ", links, style="CodeBlock",
                                       shading="F6F6F6", indent=240))
            continue
        if not stripped:
            i += 1
            continue
        if stripped in ("[TOC]", "[[目录]]", "[目录]"):
            body.append(_docx_para("目录", links, style="Heading1"))
            for entry in doc_toc(text):
                body.append(_docx_para(entry["text"], links,
                                       indent=240 * entry["level"]))
            body.append(_docx_para("（静态目录：改标题后重新导出即可更新，无页码）",
                                   links, size=18))
            i += 1
            continue
        m = re.match(r"^(#{1,6})\s+(.*)", stripped)
        if m:
            level = len(m.group(1))
            if not first_heading:
                first_heading = re.sub(r"[*`~]", "", m.group(2)).strip()
            # 第一个一级标题作大标题 Title 样式（学 WPS 报告排版）
            style = "Title" if level == 1 and len(body) == 0 else f"Heading{level}"
            body.append(_docx_para(m.group(2).strip(), links, style=style,
                                   align="center" if style == "Title" else None))
            i += 1
            continue
        if re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", stripped):
            body.append('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" '
                        'w:space="4" w:color="B0B0B0"/></w:pBdr></w:pPr></w:p>')
            i += 1
            continue
        # 表格：当前行含 | 且下一行是分隔行
        if "|" in line and i + 1 < len(lines) and _is_table_sep(lines[i + 1]):
            header = _split_table_row(line)
            aligns = []
            for c in _split_table_row(lines[i + 1]):
                aligns.append("center" if c.startswith(":") and c.endswith(":")
                              else "right" if c.endswith(":") else "left")
            rows = [header]
            i += 2
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows.append(_split_table_row(lines[i]))
                i += 1
            width = max(len(r) for r in rows)
            trs = []
            for ri, row in enumerate(rows):
                cells = []
                for ci in range(width):
                    val = row[ci] if ci < len(row) else ""
                    align = aligns[ci] if ci < len(aligns) else "left"
                    cells.append(
                        "<w:tc><w:tcPr>"
                        + ('<w:shd w:val="clear" w:fill="D9E2F3"/>' if ri == 0 else "")
                        + "</w:tcPr>"
                        + _docx_para(val, links, align=align, bold=(ri == 0))
                        + "</w:tc>")
                trs.append(f"<w:tr>{''.join(cells)}</w:tr>")
            borders = "".join(
                f'<w:{edge} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>'
                for edge in ("top", "left", "bottom", "right", "insideH", "insideV"))
            body.append(
                f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>'
                f"<w:tblBorders>{borders}</w:tblBorders></w:tblPr>{''.join(trs)}</w:tbl>")
            body.append(_docx_para("", links))
            continue
        if stripped.startswith(">"):
            quote = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                quote.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            body.append(_docx_para(" ".join(q.strip() for q in quote if q.strip()),
                                   links, style="Quote", shading="F2F6FC", indent=420))
            continue
        lm = re.match(r"^(\s*)([-*+]|\d+[.、)])\s+(.*)", line)
        if lm:
            level = min(len(lm.group(1)) // 2, 2)
            ordered = lm.group(2)[0].isdigit()
            content = lm.group(3)
            task = re.match(r"^\[( |x|X)\]\s+(.*)", content)
            if task:
                mark = "☑ " if task.group(1).lower() == "x" else "☐ "
                body.append(_docx_para(mark + task.group(2), links,
                                       indent=420 + level * 360))
            else:
                body.append(_docx_para(content, links,
                                       num_id=2 if ordered else 1, level=level))
            i += 1
            continue
        # 普通段落：连续行合并（中文不加空格，英文边界加空格）
        para = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i]
            if (not nxt.strip() or re.match(r"^(#{1,6})\s", nxt.strip())
                    or nxt.strip().startswith(("```", ">"))
                    or re.match(r"^\s*([-*+]|\d+[.、)])\s+", nxt)
                    or ("|" in nxt and i + 1 < len(lines) and _is_table_sep(lines[i + 1]))):
                break
            para.append(nxt.strip())
            i += 1
        joined = para[0]
        for part in para[1:]:
            joined += ("" if re.search(r"[\u4e00-\u9fff]$", joined)
                       or re.match(r"^[\u4e00-\u9fff]", part) else " ") + part
        body.append(_docx_para(joined, links))
    if not body:
        body.append(_docx_para("", links))
    sect = ('<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/>'
            '<w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1440" w:bottom="1440" w:left="1701" w:right="1701"/>'
            "</w:sectPr>")
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<w:body>{''.join(body)}{sect}</w:body></w:document>")
    heading_styles = ""
    for lv, (sz, color) in enumerate(
            [(32, "1F4E79"), (28, "2E75B6"), (24, "2E75B6"),
             (22, "404040"), (22, "404040"), (22, "404040")], 1):
        heading_styles += (
            f'<w:style w:type="paragraph" w:styleId="Heading{lv}">'
            f'<w:name w:val="heading {lv}"/><w:basedOn w:val="Normal"/>'
            f'<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/>'
            f'<w:outlineLvl w:val="{lv - 1}"/></w:pPr>'
            f'<w:rPr><w:b/><w:color w:val="{color}"/><w:sz w:val="{sz}"/>'
            f'<w:szCs w:val="{sz}"/></w:rPr></w:style>')
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Microsoft YaHei" w:hAnsi="Microsoft YaHei" '
        'w:eastAsia="Microsoft YaHei"/><w:sz w:val="22"/><w:szCs w:val="22"/>'
        "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>"
        '<w:spacing w:line="360" w:lineRule="auto" w:after="120"/>'
        "</w:pPr></w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/>'
        '<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="360" w:after="360"/></w:pPr>'
        '<w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="44"/><w:szCs w:val="44"/>'
        "</w:rPr></w:style>"
        + heading_styles
        + '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/>'
          '<w:basedOn w:val="Normal"/><w:rPr><w:i/><w:color w:val="404040"/></w:rPr></w:style>'
          '<w:style w:type="paragraph" w:styleId="CodeBlock"><w:name w:val="Code Block"/>'
          '<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="300" '
          'w:lineRule="auto"/></w:pPr><w:rPr>'
          '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Consolas"/>'
          '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
          "</w:styles>")
    numbering = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:abstractNum w:abstractNumId="0">'
        + "".join(
            f'<w:lvl w:ilvl="{lv}"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
            f'<w:lvlText w:val="{"•◦▪"[lv]}"/><w:pPr><w:ind w:left="{720 + lv * 360}" '
            f'w:hanging="360"/></w:pPr></w:lvl>' for lv in range(3))
        + '</w:abstractNum><w:abstractNum w:abstractNumId="1">'
        + "".join(
            f'<w:lvl w:ilvl="{lv}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
            f'<w:lvlText w:val="%{lv + 1}."/><w:pPr><w:ind w:left="{720 + lv * 360}" '
            f'w:hanging="360"/></w:pPr></w:lvl>' for lv in range(3))
        + '</w:abstractNum>'
          '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
          '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>')
    footer = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
        '<w:r><w:t>第 </w:t></w:r>'
        '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
        '<w:r><w:t> 页</w:t></w:r></w:p></w:ftr>')
    doc_title = title or first_heading or Path(out).stem
    core_props = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        f"<dc:title>{xml_escape(doc_title)}</dc:title>"
        f"<dc:creator>{xml_escape(author or '小狗办公')}</dc:creator></cp:coreProperties>")
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdStyles" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        '<Relationship Id="rIdNumbering" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" '
        'Target="numbering.xml"/>'
        '<Relationship Id="rIdFooter" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" '
        'Target="footer1.xml"/>'
        + "".join(
            f'<Relationship Id="{rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            f'Target="{xml_escape(url)}" TargetMode="External"/>' for rid, url in links)
        + "</Relationships>")
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/numbering.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
        '<Override PartName="/word/footer1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        '<Override PartName="/docProps/core.xml" '
        'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>')
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
        'Target="docProps/core.xml"/></Relationships>')
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", document)
        zf.writestr("word/styles.xml", styles)
        zf.writestr("word/numbering.xml", numbering)
        zf.writestr("word/footer1.xml", footer)
        zf.writestr("word/_rels/document.xml.rels", doc_rels)
        zf.writestr("docProps/core.xml", core_props)
    return out


def text_to_docx(text: str, out) -> Path:
    """文本/Markdown -> 富文本 docx（v1.3 起带完整样式排版，见 md_to_docx）。"""
    return md_to_docx(text, out)


def doc_lint(text: str) -> list[dict]:
    """文档体检（学 WPS 审阅/校对的轻量版）：标题跳级、待填占位、重复行、
    超长段落、行尾空格。只报告不自动改。"""
    issues = []
    lines = text.splitlines()
    prev_level = 0
    for n, line in enumerate(lines, 1):
        m = re.match(r"^(#{1,6})\s+", line)
        if m:
            level = len(m.group(1))
            if prev_level and level > prev_level + 1:
                issues.append({"line": n, "kind": "标题跳级",
                               "detail": f"从 {prev_level} 级直接跳到 {level} 级"})
            prev_level = level
        if re.search(r"TODO|待填|XXX|\{\{[^}]+\}\}", line):
            issues.append({"line": n, "kind": "待填占位", "detail": line.strip()[:60]})
        if line != line.rstrip() and line.strip():
            issues.append({"line": n, "kind": "行尾空格", "detail": ""})
        if n > 1 and line.strip() and line.strip() == lines[n - 2].strip():
            issues.append({"line": n, "kind": "连续重复行", "detail": line.strip()[:60]})
    for para in re.split(r"\n\s*\n", text):
        if len(para) > 600 and not para.strip().startswith(("#", "|", "```")):
            issues.append({"line": 0, "kind": "段落过长",
                           "detail": f"{len(para)} 字，建议拆段：{para.strip()[:40]}…"})
    if text.strip() and not re.search(r"^#{1,6}\s", text, re.M):
        issues.append({"line": 1, "kind": "没有标题", "detail": "建议加 # 一级标题"})
    return issues


# ---- 模板库（学 WPS 模板中心，本地内置、无会员；数量远少于 WPS 如实说明） ----
TEMPLATES = {
    "周报": ("工作周报", """# {{姓名}} 周报（{{日期}}）

## 本周完成
- {{事项一}}
- {{事项二}}

## 数据/成果
| 指标 | 本周 | 上周 |
| --- | ---: | ---: |
| {{指标}} | {{本周值}} | {{上周值}} |

## 下周计划
- [ ] {{计划一}}
- [ ] {{计划二}}

## 需要协调
{{协调事项，没有就写"无"}}
"""),
    "会议纪要": ("会议纪要", """# 会议纪要：{{会议主题}}

- 时间：{{日期}}
- 地点：{{地点}}
- 参会：{{参会人}}
- 主持：{{主持人}}

## 讨论要点
1. {{要点一}}
2. {{要点二}}

## 决议
- {{决议}}

## 行动项
| 事项 | 负责人 | 截止 |
| --- | --- | --- |
| {{事项}} | {{负责人}} | {{截止日期}} |
"""),
    "工作报告": ("工作/项目报告", """# {{报告标题}}

[TOC]

## 背景
{{背景}}

## 完成情况
{{完成情况}}

## 数据
| 项目 | 数值 | 说明 |
| --- | ---: | --- |
| {{项目}} | {{数值}} | {{说明}} |

## 问题与风险
- {{问题}}

## 下一步
1. {{下一步}}
"""),
    "简历": ("个人简历", """# {{姓名}}

- 求职意向：{{职位}}
- 电话：{{电话}}　邮箱：{{邮箱}}　城市：{{城市}}

## 个人优势
- {{优势一}}
- {{优势二}}

## 工作经历
### {{公司}} · {{岗位}}（{{起止时间}}）
- {{成果一，尽量带数字}}
- {{成果二}}

## 教育背景
- {{学校}} · {{专业}} · {{学历}}（{{毕业年份}}）

## 技能
{{技能清单}}
"""),
    "通知": ("通知/公告", """# 关于{{事项}}的通知

各位同事：

{{通知正文}}

请于 **{{截止日期}}** 前完成，如有疑问联系 {{联系人}}（{{联系方式}}）。

{{发文单位}}
{{日期}}
"""),
    "项目计划": ("项目计划", """# {{项目名称}} 项目计划

## 目标
{{目标}}

## 里程碑
| 阶段 | 交付物 | 负责人 | 日期 |
| --- | --- | --- | --- |
| {{阶段}} | {{交付物}} | {{负责人}} | {{日期}} |

## 风险
| 风险 | 影响 | 应对 |
| --- | --- | --- |
| {{风险}} | {{影响}} | {{应对}} |

## 验收标准
- [ ] {{标准一}}
- [ ] {{标准二}}
"""),
    "请假申请": ("请假申请", """# 请假申请

本人 {{姓名}}（{{部门}}），因 {{事由}}，申请于 {{开始日期}} 至 {{结束日期}} 请假 {{天数}} 天。

请假期间工作已交接给 {{交接人}}，紧急联系方式：{{电话}}。

申请人：{{姓名}}
日期：{{日期}}
"""),
    "合同提纲": ("合同提纲（仅格式参考，不是法律建议，正式签署请咨询专业人士）", """# {{合同名称}}

甲方：{{甲方}}
乙方：{{乙方}}

## 第一条 标的
{{标的内容}}

## 第二条 金额与支付
总金额人民币 {{金额}} 元，支付方式：{{支付方式}}。

## 第三条 期限
{{起止期限}}

## 第四条 双方义务
- 甲方：{{甲方义务}}
- 乙方：{{乙方义务}}

## 第五条 违约责任
{{违约责任}}

## 第六条 其他
本合同一式两份，双方各执一份，自签字之日起生效。

甲方（签字）：____________　日期：{{日期}}
乙方（签字）：____________　日期：{{日期}}
"""),
}


def template_list() -> list[dict]:
    return [{"name": name, "desc": desc,
             "placeholders": template_placeholders(body)}
            for name, (desc, body) in TEMPLATES.items()]


def template_placeholders(text: str) -> list[str]:
    seen = []
    for name in re.findall(r"\{\{([^}]+)\}\}", text):
        name = name.strip()
        if name not in seen:
            seen.append(name)
    return seen


def template_render(name_or_text: str, values: dict | None = None) -> str:
    """按模板名（或直接传模板文本）填 {{占位符}}；没给的值保留占位符，
    {{日期}} 没给时自动填今天。"""
    if name_or_text in TEMPLATES:
        text = TEMPLATES[name_or_text][1]
    elif "{{" in name_or_text or "\n" in name_or_text:
        text = name_or_text
    else:
        raise OfficeError(
            f"没有这个模板：{name_or_text}（现有：{'、'.join(TEMPLATES)}）")
    values = dict(values or {})
    values.setdefault("日期", date.today().isoformat())
    def repl(m):
        key = m.group(1).strip()
        return str(values[key]) if key in values else m.group(0)
    return re.sub(r"\{\{([^}]+)\}\}", repl, text)


def mail_merge(template_text: str, rows: list[dict], out_dir, fmt="docx",
               name_field="") -> list[dict]:
    """邮件合并轻量版（学 WPS/Word 邮件合并）：模板 {{字段}} + 数据行
    -> 每行一份文档（docx/html/md/txt）。文件名取 name_field 字段或序号，
    重名自动加序号，单个失败不影响其他并逐条报告。"""
    fmt = fmt.lower().lstrip(".")
    if fmt not in ("docx", "html", "md", "txt", "odt"):
        raise OfficeError(f"邮件合并输出格式不认识：{fmt}（docx/html/md/txt/odt）")
    if not rows:
        raise OfficeError("邮件合并没有数据行")
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    results = []
    for i, row in enumerate(rows, 1):
        label = str(row.get(name_field, "")).strip() if name_field else ""
        safe = re.sub(r'[\\/:*?"<>|]', "_", label) or f"第{i}份"
        dst = _unique(out_dir / f"{safe}.{fmt}")
        try:
            text = template_render(template_text, {k: str(v) for k, v in row.items()})
            missing = template_placeholders(text)
            if fmt == "docx":
                md_to_docx(text, dst)
            elif fmt == "odt":
                md_to_odt(text, dst, title=safe)
            elif fmt == "html":
                dst.write_text(md_to_html(text, title=safe), encoding="utf-8")
            else:
                dst.write_text(text, encoding="utf-8")
            results.append({"out": str(dst), "ok": True,
                            "missing": missing, "error": ""})
        except Exception as e:
            results.append({"out": "", "ok": False, "missing": [], "error": str(e)})
    return results


def mail_merge_files(template_path, csv_path, out_dir, fmt="docx",
                     name_field="") -> list[dict]:
    template_text = read_text_file(template_path)
    rows = read_csv_rows(csv_path)
    if len(rows) < 2:
        raise OfficeError("数据 CSV 至少要有表头和一行数据")
    header = [h.strip() for h in rows[0]]
    dicts = [dict(zip(header, r + [""] * (len(header) - len(r)))) for r in rows[1:]
             if any(c.strip() for c in r)]
    return mail_merge(template_text, dicts, out_dir, fmt=fmt,
                      name_field=name_field or header[0])


# ---------------------------------------------------------------- v1.3 PDF 表单/涂黑/OCR
# 学 Acrobat/ONLYOFFICE 表单（文本/复选/下拉）、Stirling-PDF 拍平与自动涂黑、
# OCRmyPDF/Tesseract 本地 OCR（可选引擎，缺失时明说怎么装，不假装能识别）。

_FORM_TYPES = {"/Tx": "text", "/Btn": "button", "/Ch": "choice", "/Sig": "signature"}


def pdf_form_fields(path, password=None) -> list[dict]:
    """列出 PDF 表单字段：名称/类型/当前值/选项/必填。没有表单返回空列表。"""
    r = _reader(path, password)
    try:
        fields = r.get_fields() or {}
    except Exception as e:
        raise OfficeError(f"读不了表单字段：{e}") from None
    out = []
    for name, f in fields.items():
        ftype = _FORM_TYPES.get(str(f.get("/FT", "")), str(f.get("/FT", "unknown")))
        value = f.get("/V")
        options = f.get("/Opt") or []
        out.append({
            "name": name, "type": ftype,
            "value": "" if value is None else str(value),
            "options": [str(o) for o in options],
            "required": bool(int(f.get("/Ff", 0) or 0) & 2),
        })
    return out


def pdf_create_form(out, fields: list[dict], title="表单") -> Path:
    """生成可填写 PDF 表单（学 ONLYOFFICE/Acrobat 表单制作的轻量版）。

    fields: [{"name":"姓名","label":"姓名","type":"text"},
             {"name":"同意","type":"checkbox"},
             {"name":"城市","type":"combobox","options":["北京","上海"]}]
    自动排版、多页分页；需要 PyMuPDF（打包版自带）。字段名建议用英文/拼音，
    填写时按字段名对号入座；标签可中文。"""
    fitz = _import_pymupdf()
    if fitz is None:
        raise OfficeError("制作 PDF 表单需要 PyMuPDF：pip install PyMuPDF（打包版已自带）")
    if not fields:
        raise OfficeError("至少要有一个表单字段")
    names = [str(f.get("name", "")).strip() for f in fields]
    if any(not n for n in names):
        raise OfficeError("每个字段都要有 name（字段名）")
    if len(set(names)) != len(names):
        raise OfficeError("字段名不能重复")
    doc = fitz.open()
    page_w, page_h, margin = 595, 842, 56
    page = doc.new_page(width=page_w, height=page_h)
    y = margin
    # 中文字体：PyMuPDF 内置 china-s 字体
    try:
        page.insert_text((margin, y + 8), title, fontsize=18, fontname="china-s")
    except Exception:
        page.insert_text((margin, y + 8), title.encode("ascii", "replace").decode(),
                         fontsize=18)
    y += 48
    type_map = {"text": fitz.PDF_WIDGET_TYPE_TEXT,
                "checkbox": fitz.PDF_WIDGET_TYPE_CHECKBOX,
                "combobox": fitz.PDF_WIDGET_TYPE_COMBOBOX,
                "listbox": fitz.PDF_WIDGET_TYPE_LISTBOX}
    for f in fields:
        ftype = str(f.get("type", "text")).lower()
        if ftype not in type_map:
            raise OfficeError(f"字段类型不认识：{ftype}（text/checkbox/combobox/listbox）")
        height = 64 if ftype == "listbox" else 26
        if y + height + 34 > page_h - margin:
            page = doc.new_page(width=page_w, height=page_h)
            y = margin
        label = str(f.get("label") or f["name"])
        try:
            page.insert_text((margin, y + 16), label, fontsize=12, fontname="china-s")
        except Exception:
            page.insert_text((margin, y + 16),
                             label.encode("ascii", "replace").decode(), fontsize=12)
        widget = fitz.Widget()
        widget.field_name = str(f["name"])
        widget.field_label = label
        widget.field_type = type_map[ftype]
        x0 = margin + 150
        if ftype == "checkbox":
            widget.rect = fitz.Rect(x0, y, x0 + 20, y + 20)
            widget.field_value = bool(f.get("value", False))
        else:
            widget.rect = fitz.Rect(x0, y, page_w - margin, y + height)
            if ftype in ("combobox", "listbox"):
                options = [str(o) for o in f.get("options") or []]
                if not options:
                    raise OfficeError(f"下拉/列表字段「{f['name']}」需要 options 选项")
                widget.choice_values = options
                widget.field_value = str(f.get("value") or options[0])
            else:
                widget.field_value = str(f.get("value") or "")
                widget.text_fontsize = 12
                try:
                    widget.text_font = "china-s"
                except Exception:
                    pass
        widget.border_color = (0.4, 0.4, 0.4)
        widget.border_width = 1
        page.add_widget(widget)
        y += height + 22
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.set_metadata({"title": title, "creator": "小狗办公"})
    doc.save(str(out), garbage=4, deflate=True)
    doc.close()
    return out


def pdf_fill_form(path, values: dict, out=None, flatten=False, password=None) -> dict:
    """填写 PDF 表单。values 按字段名给值（先用 pdf_form_fields 看字段名）；
    flatten=True 拍平：值变成页面文字、字段删除、对方不能再改（学 Acrobat/
    Stirling flatten）。未知字段直接报错并列出现有字段，不静默失败。"""
    pypdf = _need("pypdf", "pypdf")
    existing = {f["name"]: f for f in pdf_form_fields(path, password)}
    if not existing:
        raise OfficeError("这个 PDF 没有可填写的表单字段（扫描件/普通 PDF 请用批注或盖章）")
    unknown = [k for k in values if k not in existing]
    if unknown:
        raise OfficeError(
            f"没有这些字段：{unknown}；现有字段：{list(existing)}")
    out_path = _out_path(Path(path), out, "_已填写.pdf")
    fitz = _import_pymupdf()
    if fitz is not None:
        # PyMuPDF 路径：中文值外观不乱码，bake() 真拍平（pypdf 拍平中文会变 ??）
        try:
            doc = fitz.open(str(path))
        except Exception as e:
            raise OfficeError(f"打不开 PDF：{Path(path).name}（{e}）") from None
        if doc.needs_pass and (not password or not doc.authenticate(password)):
            raise OfficeError("这个 PDF 有密码或密码不对")
        for page in doc:
            for widget in page.widgets():
                if widget.field_name in values:
                    v = values[widget.field_name]
                    if existing[widget.field_name]["type"] == "button":
                        widget.field_value = v if isinstance(v, bool) \
                            else str(v) not in ("", "/Off", "Off", "false", "False")
                    else:
                        widget.field_value = str(v)
                    try:
                        widget.text_font = "china-s"
                    except Exception:
                        pass
                    widget.update()
        if flatten:
            doc.bake()
        out_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(out_path), garbage=4, deflate=True)
        doc.close()
        return {"out": str(out_path), "filled": sorted(values),
                "flatten": flatten,
                "fields_left": len(pdf_form_fields(out_path))}
    if flatten and any(any(ord(ch) > 127 for ch in str(v)) for v in values.values()):
        raise OfficeError("拍平含中文的表单需要 PyMuPDF（否则中文会乱码）："
                          "pip install PyMuPDF（打包版已自带）")
    # 复选框布尔值转 PDF 的 on/off 状态名
    normalized = {}
    for k, v in values.items():
        if existing[k]["type"] == "button" and isinstance(v, bool):
            normalized[k] = "/Yes" if v else "/Off"
        else:
            normalized[k] = str(v)
    r = _reader(path, password)
    w = pypdf.PdfWriter()
    w.append(r)
    for page in w.pages:
        w.update_page_form_field_values(page, normalized,
                                        auto_regenerate=False, flatten=flatten)
    if flatten:
        try:
            w.remove_annotations(subtypes="/Widget")
        except Exception:
            pass
        # 去掉 AcroForm 结构，拍平后不再是表单
        root = w._root_object
        if "/AcroForm" in root:
            del root["/AcroForm"]
    elif any(any(ord(ch) > 127 for ch in v) for v in normalized.values()):
        w.set_need_appearances_writer(True)  # 中文外观让阅读器重绘，避免乱码
    _write_pdf(w, out_path)
    return {"out": str(out_path), "filled": sorted(values), "flatten": flatten,
            "fields_left": len(pdf_form_fields(out_path))}


def pdf_flatten_form(path, out=None, password=None) -> dict:
    """把已填写表单拍平（值保留、字段删除、不可再改）。"""
    fields = pdf_form_fields(path, password)
    if not fields:
        raise OfficeError("这个 PDF 没有表单字段，无需拍平")
    values = {}
    for f in fields:
        v = f["value"]
        if f["type"] == "button":
            values[f["name"]] = v not in ("", "/Off", "Off")
        else:
            values[f["name"]] = v
    return pdf_fill_form(path, values, out=out or _out_path(Path(path), None, "_拍平.pdf"),
                         flatten=True, password=password)


def pdf_redact_text(path, keywords, out=None, password=None) -> dict:
    """真涂黑（学 Acrobat/Stirling redact）：按关键词找到文字并从内容流删除，
    不是画黑框遮住——删完提取文字验证关键词已消失。需要 PyMuPDF。
    诚实边界：只删文字层命中的词；扫描图片里的字删不掉（需先 OCR 或整页处理），
    元数据/批注里的词请再用清元数据/删批注。"""
    fitz = _import_pymupdf()
    if fitz is None:
        raise OfficeError("真涂黑需要 PyMuPDF：pip install PyMuPDF（打包版已自带）")
    if isinstance(keywords, str):
        keywords = [k.strip() for k in re.split(r"[,，]", keywords) if k.strip()]
    keywords = [k for k in keywords if k]
    if not keywords:
        raise OfficeError("请给出要涂黑的关键词")
    try:
        doc = fitz.open(str(path))
    except Exception as e:
        raise OfficeError(f"打不开 PDF：{Path(path).name}（{e}）") from None
    if doc.needs_pass:
        if not password or not doc.authenticate(password):
            raise OfficeError("这个 PDF 有密码或密码不对")
    hits, pages_hit = 0, []
    for pno, page in enumerate(doc, 1):
        page_hits = 0
        for kw in keywords:
            for rect in page.search_for(kw):
                page.add_redact_annot(rect, fill=(0, 0, 0))
                page_hits += 1
        if page_hits:
            page.apply_redactions()
            hits += page_hits
            pages_hit.append(pno)
    out_path = _out_path(Path(path), out, "_涂黑.pdf")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.set_metadata({})
    doc.save(str(out_path), garbage=4, deflate=True, clean=True)
    doc.close()
    # 验证：涂黑后文字层不应再含关键词
    remaining = []
    try:
        text_after = pdf_extract_text(out_path)
        remaining = [kw for kw in keywords if kw in text_after]
    except OfficeError:
        pass
    return {"out": str(out_path), "hits": hits, "pages": pages_hit,
            "keywords": keywords, "remaining": remaining}


def ocr_status() -> dict:
    """OCR 引擎体检：Tesseract 是否安装、支持哪些语言、ocrmypdf 是否可用。
    OCR 是可选引擎（学 OCRmyPDF/Stirling：本地识别不上传）；没装就明说。"""
    tess = shutil.which("tesseract")
    langs, version = [], ""
    if tess:
        try:
            version = subprocess.run([tess, "--version"], capture_output=True,
                                     text=True, timeout=15).stdout.splitlines()[0]
            out = subprocess.run([tess, "--list-langs"], capture_output=True,
                                 text=True, timeout=15).stdout
            langs = [ln.strip() for ln in out.splitlines()[1:] if ln.strip()]
        except Exception:
            pass
    return {"tesseract": tess or "", "version": version, "languages": langs,
            "has_chinese": "chi_sim" in langs,
            "ocrmypdf": shutil.which("ocrmypdf") or "",
            "pymupdf": _import_pymupdf() is not None}


def _ocr_require(lang: str) -> str:
    status = ocr_status()
    if not status["tesseract"]:
        raise OfficeError(
            "OCR 需要先安装 Tesseract（免费开源、本地识别不上传）："
            "Windows 装 UB-Mannheim 版 tesseract 并勾选 Chinese (Simplified)；"
            "macOS: brew install tesseract tesseract-lang；"
            "Ubuntu/Debian: sudo apt install tesseract-ocr tesseract-ocr-chi-sim。"
            "装好后重开小狗办公再试")
    missing = [part for part in lang.split("+")
               if status["languages"] and part not in status["languages"]]
    if missing:
        raise OfficeError(
            f"Tesseract 缺语言包：{missing}（已装：{status['languages']}）；"
            "中文需 chi_sim 语言包，见 ocr-status 说明")
    return status["tesseract"]


def image_ocr(path, lang="chi_sim+eng") -> str:
    """图片 OCR 提取文字（Tesseract 本地识别；识别率取决于清晰度，需人工核对）。"""
    tess = _ocr_require(lang)
    if not Path(path).exists():
        raise OfficeError(f"文件不存在：{path}")
    proc = subprocess.run([tess, str(path), "stdout", "-l", lang],
                          capture_output=True, text=True, timeout=300)
    if proc.returncode != 0:
        raise OfficeError(f"OCR 失败：{proc.stderr.strip()[:300]}")
    return proc.stdout


def pdf_ocr(path, out=None, lang="chi_sim+eng", dpi=200, skip_text=True,
            password=None) -> dict:
    """扫描 PDF -> 可搜索 PDF：逐页渲染后 Tesseract 识别并加文字层
    （学 OCRmyPDF：原图保留、文字可搜索复制）。已有文字层的页默认跳过保留原样。
    需要 Tesseract + PyMuPDF；识别结果务必人工核对（数字/形近字易错）。"""
    tess = _ocr_require(lang)
    fitz = _import_pymupdf()
    if fitz is None:
        raise OfficeError("PDF OCR 需要 PyMuPDF 渲染页面：pip install PyMuPDF（打包版已自带）")
    pypdf = _need("pypdf", "pypdf")
    try:
        doc = fitz.open(str(path))
    except Exception as e:
        raise OfficeError(f"打不开 PDF：{Path(path).name}（{e}）") from None
    if doc.needs_pass:
        if not password or not doc.authenticate(password):
            raise OfficeError("这个 PDF 有密码或密码不对")
    import tempfile
    writer = pypdf.PdfWriter()
    ocr_pages, skipped, total_chars = [], [], 0
    with tempfile.TemporaryDirectory() as td:
        for pno, page in enumerate(doc, 1):
            if skip_text and page.get_text().strip():
                skipped.append(pno)
                single = fitz.open()
                single.insert_pdf(doc, from_page=pno - 1, to_page=pno - 1)
                buf = io.BytesIO(single.tobytes())
                single.close()
                writer.append(pypdf.PdfReader(buf))
                continue
            pix = page.get_pixmap(dpi=dpi)
            img = Path(td) / f"page{pno}.png"
            pix.save(str(img))
            base = Path(td) / f"page{pno}"
            proc = subprocess.run([tess, str(img), str(base), "-l", lang, "pdf", "txt"],
                                  capture_output=True, text=True, timeout=600)
            page_pdf = Path(str(base) + ".pdf")
            if proc.returncode != 0 or not page_pdf.exists():
                raise OfficeError(
                    f"第 {pno} 页 OCR 失败：{proc.stderr.strip()[:300]}")
            txt_file = Path(str(base) + ".txt")
            if txt_file.exists():
                total_chars += len(txt_file.read_text(encoding="utf-8",
                                                      errors="replace").strip())
            writer.append(pypdf.PdfReader(str(page_pdf)))
            ocr_pages.append(pno)
    out_path = _out_path(Path(path), out, "_可搜索.pdf")
    _write_pdf(writer, out_path)
    doc.close()
    return {"out": str(out_path), "ocr_pages": ocr_pages, "skipped_pages": skipped,
            "chars": total_chars, "lang": lang, "engine": "tesseract"}


# ---------------------------------------------------------------- v1.3 表格增强
def _agg_values(vals: list[float], count: int, agg: str):
    if agg == "count":
        return float(count)
    if not vals:
        return None
    if agg == "sum":
        return sum(vals)
    if agg in ("average", "avg"):
        return sum(vals) / len(vals)
    if agg == "max":
        return max(vals)
    if agg == "min":
        return min(vals)
    raise OfficeError(f"汇总方式不认识：{agg}（sum/average/count/max/min）")


def pivot_table(rows, row_col, col_col, value_col=None, agg="sum") -> list[list[str]]:
    """二维交叉透视（学 WPS/Calc 透视表轻量版）：行维度 × 列维度交叉汇总，
    带行总计、列总计、总计（平均的总计按全部原始值算，不是平均的平均）。
    诚实边界：单值字段、无拖拽/切片器/计算字段。"""
    if len(rows) < 2:
        raise OfficeError("表格至少要有表头和一行数据")
    agg = str(agg).lower()
    if agg not in ("sum", "average", "avg", "count", "max", "min"):
        raise OfficeError(f"汇总方式不认识：{agg}（sum/average/count/max/min）")
    ri = resolve_column(rows, row_col, "行维度列")
    ci = resolve_column(rows, col_col, "列维度列")
    vi = resolve_column(rows, value_col, "数值列") if value_col else None
    if agg != "count" and vi is None:
        raise OfficeError("求和/平均/最大/最小需要指定数值列（--value）")
    computed = evaluate_table_values(rows)
    cells: dict[tuple[str, str], list[float]] = {}
    counts: dict[tuple[str, str], int] = {}
    row_keys, col_keys = [], []
    for r in range(1, len(rows)):
        rk = _to_text(computed[r][ri]) if ri < len(computed[r]) else ""
        ck = _to_text(computed[r][ci]) if ci < len(computed[r]) else ""
        rk, ck = rk or "（空）", ck or "（空）"
        if rk not in row_keys:
            row_keys.append(rk)
        if ck not in col_keys:
            col_keys.append(ck)
        counts[(rk, ck)] = counts.get((rk, ck), 0) + 1
        vals = cells.setdefault((rk, ck), [])
        if vi is not None and vi < len(computed[r]):
            v = computed[r][vi]
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                vals.append(float(v))
    def sort_key(k):
        num = _to_number(k)
        return (0, float(num), "") if not _is_error(num) else (1, 0.0, k)
    row_keys.sort(key=sort_key)
    col_keys.sort(key=sort_key)
    row_name = str(rows[0][ri]) if ri < len(rows[0]) and rows[0][ri] else "行"
    col_name = str(rows[0][ci]) if ci < len(rows[0]) and rows[0][ci] else "列"
    out = [[f"{row_name} \\ {col_name}"] + col_keys + ["总计"]]
    for rk in row_keys:
        line = [rk]
        all_vals, all_count = [], 0
        for ck in col_keys:
            vals = cells.get((rk, ck), [])
            cnt = counts.get((rk, ck), 0)
            all_vals += vals
            all_count += cnt
            line.append(format_cell_value(_agg_values(vals, cnt, agg))
                        if cnt else "")
        line.append(format_cell_value(_agg_values(all_vals, all_count, agg)))
        out.append(line)
    total_line = ["总计"]
    grand_vals, grand_count = [], 0
    for ck in col_keys:
        vals = [v for rk in row_keys for v in cells.get((rk, ck), [])]
        cnt = sum(counts.get((rk, ck), 0) for rk in row_keys)
        grand_vals += vals
        grand_count += cnt
        total_line.append(format_cell_value(_agg_values(vals, cnt, agg)))
    total_line.append(format_cell_value(_agg_values(grand_vals, grand_count, agg)))
    out.append(total_line)
    return out


def dedupe_rows(rows, cols=None) -> list[list[str]]:
    """去重（学 LibreOffice Calc 处理重复记录）：整行或按指定列去重，保留第一条。"""
    if len(rows) < 2:
        return [list(r) for r in rows]
    idxs = None
    if cols:
        if isinstance(cols, str):
            cols = [c for c in re.split(r"[,，]", cols) if c.strip()]
        idxs = [resolve_column(rows, c, "去重列") for c in cols]
    seen, out = set(), [list(rows[0])]
    for row in rows[1:]:
        key = tuple(row[i] if i < len(row) else "" for i in idxs) if idxs \
            else tuple(row)
        if key not in seen:
            seen.add(key)
            out.append(list(row))
    return out


def table_clean(rows) -> list[list[str]]:
    """数据清洗：去首尾空格、删全空行、删全空列（表头保留）。"""
    cleaned = [[str(c).strip() if c is not None else "" for c in row] for row in rows]
    if not cleaned:
        return []
    header, body = cleaned[0], [r for r in cleaned[1:] if any(r)]
    width = max([len(header)] + [len(r) for r in body])
    keep = [i for i in range(width)
            if (i < len(header) and header[i])
            or any(i < len(r) and r[i] for r in body)]
    return [[r[i] if i < len(r) else "" for i in keep] for r in [header] + body]


def table_profile(rows) -> list[dict]:
    """数据体检（学 WPS/Calc 数据画像）：每列类型、空值、唯一值、重复、
    数值范围/平均、高频值。"""
    if len(rows) < 1:
        return []
    computed = evaluate_table_values(rows)
    width = max(len(r) for r in rows)
    profile = []
    for ci in range(width):
        vals = [computed[r][ci] if ci < len(computed[r]) else None
                for r in range(1, len(rows))]
        texts = [_to_text(v) for v in vals]
        non_empty = [t for t in texts if t.strip()]
        nums = [float(v) for v in vals
                if isinstance(v, (int, float)) and not isinstance(v, bool)]
        if not non_empty:
            col_type = "空列"
        elif len(nums) == len(non_empty):
            col_type = "整数" if all(n == int(n) for n in nums) else "小数"
        elif all(re.fullmatch(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}", t.strip())
                 for t in non_empty):
            col_type = "日期"
        elif nums:
            col_type = "混合（数字+文本）"
        else:
            col_type = "文本"
        freq: dict[str, int] = {}
        for t in non_empty:
            freq[t] = freq.get(t, 0) + 1
        top = sorted(freq.items(), key=lambda kv: -kv[1])[:3]
        profile.append({
            "column": str(rows[0][ci]) if ci < len(rows[0]) and rows[0][ci]
                      else f"第{ci + 1}列",
            "type": col_type, "rows": len(vals),
            "non_empty": len(non_empty), "missing": len(vals) - len(non_empty),
            "unique": len(freq),
            "duplicates": len(non_empty) - len(freq),
            "min": min(nums) if nums else None, "max": max(nums) if nums else None,
            "average": round(statistics.fmean(nums), 4) if nums else None,
            "top": [{"value": k, "count": v} for k, v in top],
        })
    return profile


def rows_to_xlsx_styled(rows, out, title="数据") -> Path:
    """美化 xlsx 导出（学 WPS/Calc 套用表格样式）：表头底纹加粗、斑马纹、
    冻结首行、自动筛选、列宽自适应、数值列色阶条件格式。
    写求值后的值（公式不保留，要公式版用 rows_to_xlsx）。需 openpyxl。"""
    try:
        import openpyxl
        from openpyxl.formatting.rule import ColorScaleRule
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise OfficeError("美化 xlsx 需要 openpyxl：pip install openpyxl（打包版已自带）") from None
    if not rows:
        raise OfficeError("表格是空的")
    computed = evaluate_table_values(rows)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title[:31] or "数据"
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=11)
    band_fill = PatternFill("solid", fgColor="D9E2F3")
    width = max(len(r) for r in rows)
    for ri, row in enumerate(computed, 1):
        for ci in range(width):
            val = row[ci] if ci < len(row) else None
            cell = ws.cell(row=ri, column=ci + 1,
                           value=val if val not in (None, "") else None)
            cell.font = Font(name="Microsoft YaHei", size=11)
            if ri == 1:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                if ri % 2 == 0:
                    cell.fill = band_fill
                if isinstance(val, float) and val != int(val):
                    cell.number_format = "0.00"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(width)}{len(rows)}"
    for ci in range(width):
        longest = max((len(_to_text(computed[r][ci])) if ci < len(computed[r]) else 0)
                      for r in range(len(rows)))
        # 中文按双宽估算
        est = max((sum(2 if ord(ch) > 127 else 1
                       for ch in (_to_text(computed[r][ci])
                                  if ci < len(computed[r]) else ""))
                   for r in range(len(rows))), default=8)
        ws.column_dimensions[get_column_letter(ci + 1)].width = min(max(est + 2, 10), 42)
        nums = [computed[r][ci] for r in range(1, len(rows))
                if ci < len(computed[r])
                and isinstance(computed[r][ci], (int, float))
                and not isinstance(computed[r][ci], bool)]
        if len(nums) >= 3 and len(rows) > 2:
            letter = get_column_letter(ci + 1)
            ws.conditional_formatting.add(
                f"{letter}2:{letter}{len(rows)}",
                ColorScaleRule(start_type="min", start_color="F8696B",
                               mid_type="percentile", mid_value=50,
                               mid_color="FFEB84",
                               end_type="max", end_color="63BE7B"))
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


# ---------------------------------------------------------------- v1.3 演示生成/编辑
# 学 WPS 演示/ONLYOFFICE：大纲一键成稿（16:9、主题色、备注、页码）、
# 全稿查找替换、删页/重排/改备注。诚实边界：无动画/母版编辑/智能排版。

PPT_THEMES = {
    "blue": {"bg": "FFFFFF", "title_bg": "1F4E79", "accent": "2E75B6",
             "text": "262626", "muted": "808080"},
    "dark": {"bg": "1E2126", "title_bg": "111418", "accent": "5B9BFF",
             "text": "E8EAED", "muted": "9AA3AF"},
    "green": {"bg": "FFFFFF", "title_bg": "1F6B4A", "accent": "2E9E6B",
              "text": "262626", "muted": "808080"},
    "orange": {"bg": "FFFFFF", "title_bg": "9C4A12", "accent": "E07B2A",
               "text": "262626", "muted": "808080"},
}


def parse_outline_md(text: str) -> dict:
    """解析演示大纲：# 演示标题、## 每页标题、- 要点（缩进分级）、> 演讲备注。"""
    title, subtitle, slides, current = "", "", [], None
    for raw in text.splitlines():
        line = raw.rstrip()
        stripped = line.strip()
        if not stripped:
            continue
        m = re.match(r"^(#{1,3})\s+(.*)", stripped)
        if m and len(m.group(1)) == 1 and not title and current is None:
            title = re.sub(r"[*`~]", "", m.group(2)).strip()
            continue
        if m and len(m.group(1)) <= 2:
            current = {"title": re.sub(r"[*`~]", "", m.group(2)).strip(),
                       "bullets": [], "notes": ""}
            slides.append(current)
            continue
        if stripped.startswith(">"):
            note = stripped.lstrip("> ").strip()
            if current is not None:
                current["notes"] = (current["notes"] + "\n" + note).strip()
            continue
        lm = re.match(r"^(\s*)([-*+]|\d+[.、)])\s+(.*)", line)
        content = lm.group(3) if lm else stripped
        level = min(len(lm.group(1)) // 2, 2) if lm else 0
        content = re.sub(r"\*\*(.+?)\*\*", r"\1", content)
        if current is None:
            if not subtitle:
                subtitle = content
            continue
        current["bullets"].append({"text": content, "level": level})
    if not title and slides:
        title = slides[0]["title"]
    return {"title": title or "未命名演示", "subtitle": subtitle, "slides": slides}


def outline_to_pptx(text: str, out, theme="blue", subtitle="") -> Path:
    """大纲 -> 16:9 pptx：标题页、内容页（标题栏+要点分级）、页码、演讲备注。
    需要 python-pptx（打包版自带）。"""
    pptx = _need("pptx", "python-pptx")
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt
    theme_name = str(theme).lower()
    if theme_name not in PPT_THEMES:
        raise OfficeError(f"主题不认识：{theme}（{'/'.join(PPT_THEMES)}）")
    colors = PPT_THEMES[theme_name]
    deck = parse_outline_md(text)
    if not deck["slides"]:
        raise OfficeError("大纲里没有幻灯片：用 ## 页标题 分页，- 要点 写内容")
    def rgb(hex_color):
        return RGBColor.from_string(hex_color)
    prs = pptx.Presentation()
    prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)
    blank = prs.slide_layouts[6]
    def bg_fill(slide, hex_color):
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = rgb(hex_color)
    def textbox(slide, x, y, w, h, text, size, color, bold=False,
                align=PP_ALIGN.LEFT):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        para = tf.paragraphs[0]
        para.text = text
        para.alignment = align
        para.font.size = Pt(size)
        para.font.bold = bold
        para.font.color.rgb = rgb(color)
        para.font.name = "Microsoft YaHei"
        return box
    # 标题页
    slide = prs.slides.add_slide(blank)
    bg_fill(slide, colors["title_bg"])
    textbox(slide, 0.9, 2.4, 11.5, 1.6, deck["title"], 44, "FFFFFF",
            bold=True, align=PP_ALIGN.CENTER)
    sub = subtitle or deck["subtitle"]
    if sub:
        textbox(slide, 0.9, 4.2, 11.5, 0.8, sub, 20, "FFFFFF",
                align=PP_ALIGN.CENTER)
    textbox(slide, 0.9, 6.6, 11.5, 0.5, "小狗办公生成 · 无广告无会员", 12,
            "FFFFFF", align=PP_ALIGN.CENTER)
    for idx, item in enumerate(deck["slides"], 2):
        slide = prs.slides.add_slide(blank)
        bg_fill(slide, colors["bg"])
        # 标题栏色块
        from pptx.enum.shapes import MSO_SHAPE
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
                                     prs.slide_width, Inches(1.05))
        bar.fill.solid()
        bar.fill.fore_color.rgb = rgb(colors["accent"])
        bar.line.fill.background()
        textbox(slide, 0.7, 0.18, 11.9, 0.75, item["title"], 30, "FFFFFF",
                bold=True)
        if item["bullets"]:
            box = slide.shapes.add_textbox(Inches(0.9), Inches(1.5),
                                           Inches(11.5), Inches(5.3))
            tf = box.text_frame
            tf.word_wrap = True
            for bi, bullet in enumerate(item["bullets"]):
                para = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
                para.text = bullet["text"]
                para.level = bullet["level"]
                para.font.size = Pt(24 - bullet["level"] * 4)
                para.font.color.rgb = rgb(colors["text"])
                para.font.name = "Microsoft YaHei"
                para.space_after = Pt(14)
                # 文本框默认无项目符号，手动加 buChar（大纲提取不带符号）
                from pptx.oxml.ns import qn
                p_pr = para._pPr if para._pPr is not None else para._p.get_or_add_pPr()
                bu = p_pr.makeelement(qn("a:buChar"), {"char": "•" if bullet["level"] == 0 else "–"})
                p_pr.append(bu)
        textbox(slide, 12.3, 6.95, 0.7, 0.4, str(idx), 12, colors["muted"],
                align=PP_ALIGN.RIGHT)
        if item["notes"]:
            slide.notes_slide.placeholders[1].text = item["notes"]
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out


def _load_pptx(path):
    pptx = _need("pptx", "python-pptx")
    try:
        return pptx.Presentation(str(path))
    except Exception as e:
        raise OfficeError(f"打不开 pptx：{Path(path).name}（{e}）") from None


def pptx_replace_text(path, find: str, replace: str, out=None) -> dict:
    """全稿查找替换（标题/正文/备注），保留 run 格式；跨 run 的词整段替换。"""
    if not find:
        raise OfficeError("查找内容不能为空")
    prs = _load_pptx(path)
    count = 0
    def fix_frame(tf):
        nonlocal count
        for para in tf.paragraphs:
            for run in para.runs:
                if find in run.text:
                    count += run.text.count(find)
                    run.text = run.text.replace(find, replace)
            # 词被拆在多个 run 里时整段兜底
            joined = "".join(r.text for r in para.runs)
            if find in joined and para.runs:
                count += joined.count(find)
                para.runs[0].text = joined.replace(find, replace)
                for run in para.runs[1:]:
                    run.text = ""
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                fix_frame(shape.text_frame)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        fix_frame(cell.text_frame)
        if slide.has_notes_slide:
            for shape in slide.notes_slide.shapes:
                if shape.has_text_frame:
                    fix_frame(shape.text_frame)
    out_path = _out_path(Path(path), out, "_替换后.pptx")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return {"out": str(out_path), "replaced": count}


def pptx_delete_slide(path, pages_spec: str, out=None) -> dict:
    """删除指定页（如 2,4-5）；不能删光。"""
    prs = _load_pptx(path)
    total = len(prs.slides._sldIdLst)
    idx = parse_pages(pages_spec, total)
    if len(idx) >= total:
        raise OfficeError("不能把幻灯片删光")
    for i in sorted(idx, reverse=True):
        del prs.slides._sldIdLst[i]
    out_path = _out_path(Path(path), out, "_删页后.pptx")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return {"out": str(out_path), "deleted": [i + 1 for i in idx],
            "pages_left": total - len(idx)}


def pptx_reorder(path, order_spec: str, out=None) -> dict:
    """重排幻灯片顺序，如 3,1,2；没列到的页丢弃（与 PDF 重排一致）。"""
    prs = _load_pptx(path)
    total = len(prs.slides._sldIdLst)
    idx = parse_pages(order_spec, total)
    if not idx:
        raise OfficeError("请给出新的页序，如 3,1,2")
    lst = prs.slides._sldIdLst
    items = list(lst)
    for item in items:
        lst.remove(item)
    for i in idx:
        lst.append(items[i])
    out_path = _out_path(Path(path), out, "_重排后.pptx")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return {"out": str(out_path), "order": [i + 1 for i in idx]}


def pptx_set_notes(path, page: int, notes: str, out=None) -> dict:
    """给指定页写演讲备注（演讲者模式可见）。"""
    prs = _load_pptx(path)
    total = len(prs.slides._sldIdLst)
    if page < 1 or page > total:
        raise OfficeError(f"页码超出范围：第 {page} 页，共 {total} 页")
    slide = list(prs.slides)[page - 1]
    slide.notes_slide.placeholders[1].text = notes
    out_path = _out_path(Path(path), out, "_备注后.pptx")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return {"out": str(out_path), "page": page}


# ---------------------------------------------------------------- v1.4 ODF / 比较 / 审阅 / 页面设置
# 学 LibreOffice/Collabora（ODF 原生、修订批注、文档比较、页面设置/打印预览、
# headless 批量转换）、ONLYOFFICE（比较/修订/批注面板）、WPS/Word（审阅窗格、
# 页面设置分组）、Pandoc（结构转换、--track-changes 显式保留审阅层）、
# odfpy（ODF 包结构与重复行列/公式缓存的坑）。全部标准库自写，不抄代码；
# 宏不执行（见 macro_scan 与 README），只检测不运行不可信代码。

_ODF_NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "dc": "http://purl.org/dc/elements/1.1/",
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
}
_ODF_MIME = {".odt": "application/vnd.oasis.opendocument.text",
             ".ods": "application/vnd.oasis.opendocument.spreadsheet"}


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag.rsplit(":", 1)[-1]


def _attr(el, ns: str, name: str, default=""):
    if el is None:
        return default
    return el.get(f"{{{_ODF_NS[ns]}}}{name}", el.get(name, default))


def _odf_inline_text(el) -> str:
    """ODF 段落内文字：span/a 递归，text:s/tab/line-break 还原，批注不混入正文。"""
    parts: list[str] = []

    def walk(node):
        if node.text:
            parts.append(node.text)
        for child in node:
            tag = _local(child.tag)
            if tag == "annotation":
                pass  # 批注是审阅层，单独由 document_review 提取
            elif tag == "s":
                try:
                    parts.append(" " * max(1, int(_attr(child, "text", "c", "1") or 1)))
                except ValueError:
                    parts.append(" ")
            elif tag == "tab":
                parts.append("\t")
            elif tag == "line-break":
                parts.append("\n")
            elif tag in ("tracked-changes", "changed-region"):
                pass
            else:
                walk(child)
            if child.tail:
                parts.append(child.tail)

    walk(el)
    return "".join(parts)


def _odf_block_lines(body, markdown: bool) -> list[str]:
    lines: list[str] = []

    def walk(node, list_depth=0):
        for child in node:
            tag = _local(child.tag)
            if tag == "h":
                text = _odf_inline_text(child).strip()
                if not text:
                    continue
                try:
                    level = min(6, max(1, int(_attr(child, "text", "outline-level", "1") or 1)))
                except ValueError:
                    level = 1
                lines.append(("#" * level + " " + text) if markdown else text)
            elif tag == "p":
                text = _odf_inline_text(child).strip()
                lines.append(text)
            elif tag == "list":
                for item in child:
                    if _local(item.tag) != "list-item":
                        continue
                    for sub in item:
                        stag = _local(sub.tag)
                        if stag in ("p", "h"):
                            text = _odf_inline_text(sub).strip()
                            if text:
                                lines.append(("  " * list_depth + "- " + text)
                                             if markdown else text)
                        elif stag == "list":
                            walk_list(sub, list_depth + 1)
                        else:
                            walk(sub, list_depth)
            elif tag == "table":
                rows = []
                for tr in child.iter():
                    if _local(tr.tag) != "table-row":
                        continue
                    # 只取直接属于本表的行（嵌套表行由其父表处理时跳过重复）
                    cells = []
                    for tc in tr:
                        if _local(tc.tag) in ("table-cell", "covered-table-cell"):
                            cells.append(" ".join(
                                _odf_inline_text(p).strip() for p in tc
                                if _local(p.tag) in ("p", "h")).strip())
                    if any(cells):
                        rows.append(cells)
                if markdown and rows:
                    width = max(len(r) for r in rows)
                    for ri, row in enumerate(rows):
                        row = row + [""] * (width - len(row))
                        lines.append("| " + " | ".join(c.replace("|", "\\|") for c in row) + " |")
                        if ri == 0:
                            lines.append("| " + " | ".join(["---"] * width) + " |")
                else:
                    lines.extend(" | ".join(r) for r in rows)
            elif tag in ("section", "text", "body"):
                walk(child, list_depth)
            elif tag in ("tracked-changes", "forms", "scripts"):
                continue
            else:
                # 未知容器（如 draw:frame 里的 text-box）尽量找段落，不丢字
                if any(_local(d.tag) in ("p", "h") for d in child.iter()):
                    walk(child, list_depth)

    def walk_list(list_el, depth):
        # 复用 walk 的 list 分支：包一层临时逻辑直接遍历
        for item in list_el:
            if _local(item.tag) != "list-item":
                continue
            for sub in item:
                stag = _local(sub.tag)
                if stag in ("p", "h"):
                    text = _odf_inline_text(sub).strip()
                    if text:
                        lines.append(("  " * depth + "- " + text) if markdown else text)
                elif stag == "list":
                    walk_list(sub, depth + 1)

    walk(body)
    return lines


def odt_to_text(path, markdown=False) -> str:
    """标准库解析 odt（zip+xml）：标题/段落/列表/表格，批注不混入正文。"""
    zf = _open_office_zip(path, "odt")
    with zf:
        root = _zip_xml(zf, "content.xml")
    body = root.find(".//office:text", _ODF_NS)
    if body is None:
        raise OfficeError(f"不是有效的 odt（缺 office:text）：{Path(path).name}")
    lines = _odf_block_lines(body, markdown)
    return "\n".join(lines).strip() + "\n"


def _odf_formula_to_excel(formula: str) -> str:
    """OpenFormula -> 本机公式引擎语法：of:=SUM([.B2:.B5]) -> =SUM(B2:B5)。"""
    s = (formula or "").strip()
    s = re.sub(r"^(of|oooc|com\.sun\.star\.sheet\.addin\.[^:]+):", "", s)
    if not s.startswith("="):
        s = "=" + s

    def ref(m):
        inner = m.group(1).replace("$", "")
        if inner.startswith("."):
            # [.B2:.B5] -> B2:B5（区域后半段的点也要去掉）
            return inner[1:].replace(":", ":").replace(":" + ".", ":")
        if "." in inner:  # Sheet.A1 -> Sheet!A1（跨表本机引擎会明说不支持）
            sheet, cell = inner.rsplit(".", 1)
            return f"{sheet}!{cell}"
        return inner

    s = re.sub(r"\[([^\]]+)\]", ref, s)
    # 参数分隔 ; -> ,（字符串内的 ; 不动）
    out, in_str = [], False
    for ch in s:
        if ch == '"':
            in_str = not in_str
        out.append("," if ch == ";" and not in_str else ch)
    return "".join(out)


def _excel_formula_to_odf(formula: str) -> str:
    """本机公式 -> OpenFormula：=SUM(B2:B5) -> of:=SUM([.B2:.B5])，参数用 ;。"""
    s = formula.strip()
    if s.startswith("="):
        s = s[1:]
    out, in_str, buf = [], False, []
    for ch in s:
        if ch == '"':
            in_str = not in_str
            buf.append(ch)
        elif ch == "," and not in_str:
            buf.append(";")
        else:
            buf.append(ch)
    s = "".join(buf)
    # 单元格/区域引用包 [. ]；避开函数名（字母后跟括号）与字符串
    parts = re.split(r'("[^"]*")', s)
    for i, part in enumerate(parts):
        if part.startswith('"'):
            continue
        parts[i] = re.sub(
            r"(?<![A-Za-z0-9_.])(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)(?!\()",
            lambda m: "[." + m.group(1).replace("$", "").upper().replace(":", ":.") + "]",
            part)
    return "of:=" + "".join(parts)


def _ods_cell_value(cell, formulas: bool) -> str:
    formula = _attr(cell, "table", "formula", "")
    if formulas and formula:
        return _odf_formula_to_excel(formula)
    vtype = _attr(cell, "office", "value-type", "")
    if vtype in ("float", "percentage", "currency"):
        v = _attr(cell, "office", "value", "")
        if v:
            try:
                return format_cell_value(float(v))
            except ValueError:
                return v
    if vtype == "boolean":
        return "TRUE" if _attr(cell, "office", "boolean-value", "") == "true" else "FALSE"
    if vtype == "date":
        return _attr(cell, "office", "date-value", "") or _odf_inline_text(cell).strip()
    if vtype == "time":
        return _attr(cell, "office", "time-value", "") or _odf_inline_text(cell).strip()
    texts = [_odf_inline_text(p).strip() for p in cell if _local(p.tag) in ("p", "h")]
    return "\n".join(t for t in texts if t)


def ods_to_rows(path, sheet_index=0, formulas=False) -> list[list[str]]:
    """标准库解析 ods 第一个（或指定）工作表。

    处理 ODF 的重复行/列压缩（number-*-repeated，LibreOffice 用它写大片空区，
    忽略会错位、盲目展开会爆内存）：尾部空重复截断，中部如实展开并设上限。
    formulas=True 返回公式文本（转成本机语法供引擎重算），否则返回缓存值。
    """
    zf = _open_office_zip(path, "ods")
    with zf:
        root = _zip_xml(zf, "content.xml")
    sheet = root.find(".//office:spreadsheet", _ODF_NS)
    if sheet is None:
        raise OfficeError(f"不是有效的 ods（缺 office:spreadsheet）：{Path(path).name}")
    tables = [c for c in sheet if _local(c.tag) == "table"]
    if not tables:
        raise OfficeError("这个 ods 里没有工作表")
    if sheet_index >= len(tables):
        raise OfficeError(f"只有 {len(tables)} 个工作表，没有第 {sheet_index + 1} 个")
    raw_rows: list[tuple[list[str], int]] = []
    for tr in tables[sheet_index].iter():
        if _local(tr.tag) != "table-row":
            continue
        cells: list[tuple[str, int]] = []
        for tc in tr:
            if _local(tc.tag) not in ("table-cell", "covered-table-cell"):
                continue
            try:
                repeat = max(1, int(_attr(tc, "table", "number-columns-repeated", "1") or 1))
            except ValueError:
                repeat = 1
            cells.append((_ods_cell_value(tc, formulas), repeat))
        while cells and not cells[-1][0].strip():
            cells.pop()  # 尾部空列（含大重复）不占位
        row: list[str] = []
        for val, repeat in cells:
            if len(row) + repeat > 4096:
                raise OfficeError("ods 列数异常过多，已拒绝打开")
            row.extend([val] * repeat)
        try:
            rrepeat = max(1, int(_attr(tr, "table", "number-rows-repeated", "1") or 1))
        except ValueError:
            rrepeat = 1
        raw_rows.append((row, rrepeat))
    while raw_rows and not any(c.strip() for c in raw_rows[-1][0]):
        raw_rows.pop()  # 尾部空行（含百万级重复）截断
    rows: list[list[str]] = []
    for row, repeat in raw_rows:
        if len(rows) + repeat > 100000:
            raise OfficeError("ods 行数异常过多，已拒绝打开")
        for _ in range(repeat):
            rows.append(list(row))
    return rows


def ods_computed_rows(path) -> list[list[str]]:
    """ods 读成显示值：公式本机重算，算不出回退文件缓存值（同 xlsx 策略）。"""
    formula_rows = ods_to_rows(path, formulas=True)
    cached_rows = ods_to_rows(path, formulas=False)
    computed = evaluate_table(formula_rows)
    for r, row in enumerate(formula_rows):
        for c, raw in enumerate(row):
            if str(raw or "").strip().startswith("=") and _is_error(computed[r][c]):
                cached = (cached_rows[r][c]
                          if r < len(cached_rows) and c < len(cached_rows[r]) else "")
                if cached and not str(cached).startswith("="):
                    computed[r][c] = cached
    return computed


def table_computed_rows(path) -> list[list[str]]:
    ext = Path(path).suffix.lower()
    if ext == ".xlsx":
        return xlsx_computed_rows(path)
    if ext == ".ods":
        return ods_computed_rows(path)
    return evaluate_table(read_table(path))


# ---- 页面设置 / 打印预览数据（学 Word/WPS/LibreOffice 的页面设置分组）----
PAPER_SIZES_MM = {"A3": (297.0, 420.0), "A4": (210.0, 297.0), "A5": (148.0, 210.0),
                  "B5": (176.0, 250.0), "LETTER": (215.9, 279.4),
                  "LEGAL": (215.9, 355.6)}


def normalize_page_setup(paper="A4", orientation="portrait", margins_mm=20.0,
                         font_size_pt=11.0, line_spacing=1.15) -> dict:
    """校验并规范化页面设置：纸张/方向/边距/字号/行距，非法值人话报错。"""
    paper_key = str(paper or "A4").strip().upper()
    if paper_key not in PAPER_SIZES_MM:
        raise OfficeError(f"纸张不认识：{paper}（可用 {'/'.join(PAPER_SIZES_MM)}）")
    orient = str(orientation or "portrait").strip().lower()
    orient = {"portrait": "portrait", "纵向": "portrait", "竖向": "portrait",
              "landscape": "landscape", "横向": "landscape"}.get(orient)
    if orient is None:
        raise OfficeError(f"方向不认识：{orientation}（portrait 纵向 / landscape 横向）")
    if isinstance(margins_mm, dict):
        margins = {k: float(margins_mm.get(k, 20.0))
                   for k in ("top", "bottom", "left", "right")}
    else:
        margins = {k: float(margins_mm) for k in ("top", "bottom", "left", "right")}
    if any(v < 0 or v > 100 for v in margins.values()):
        raise OfficeError("页边距要在 0~100mm 之间")
    font_size_pt = float(font_size_pt)
    line_spacing = float(line_spacing)
    if not 6 <= font_size_pt <= 72:
        raise OfficeError("字号要在 6~72pt 之间")
    if not 0.8 <= line_spacing <= 3:
        raise OfficeError("行距倍数要在 0.8~3 之间")
    w, h = PAPER_SIZES_MM[paper_key]
    if orient == "landscape":
        w, h = h, w
    content_w = w - margins["left"] - margins["right"]
    content_h = h - margins["top"] - margins["bottom"]
    if content_w < 30 or content_h < 30:
        raise OfficeError("边距太大，正文区不足 30mm，请减小边距或换大纸")
    return {"paper": paper_key, "orientation": orient,
            "width_mm": round(w, 1), "height_mm": round(h, 1),
            "margins_mm": {k: round(v, 1) for k, v in margins.items()},
            "content_width_mm": round(content_w, 1),
            "content_height_mm": round(content_h, 1),
            "font_size_pt": font_size_pt, "line_spacing": line_spacing}


def _parse_length_mm(value: str):
    m = re.fullmatch(r"([\d.]+)\s*(mm|cm|in|pt|pc)?", (value or "").strip())
    if not m:
        return None
    num, unit = float(m.group(1)), m.group(2) or "mm"
    return num * {"mm": 1, "cm": 10, "in": 25.4, "pt": 25.4 / 72, "pc": 25.4 / 6}[unit]


def page_setup_from_document(path) -> dict | None:
    """从 docx/odt/ods/xlsx 里读已存的页面设置（纸张/方向/边距），读不到返回 None。"""
    ext = Path(path).suffix.lower()
    try:
        if ext in (".odt", ".ods"):
            zf = _open_office_zip(path, ext[1:])
            with zf:
                names = zf.namelist()
                root = _zip_xml(zf, "styles.xml" if "styles.xml" in names else "content.xml")
            for el in root.iter():
                if _local(el.tag) == "page-layout-properties":
                    w = _parse_length_mm(_attr(el, "fo", "page-width", ""))
                    h = _parse_length_mm(_attr(el, "fo", "page-height", ""))
                    margins = {k: _parse_length_mm(_attr(el, "fo", f"margin-{k}", ""))
                               for k in ("top", "bottom", "left", "right")}
                    if w and h:
                        return {"width_mm": round(w, 1), "height_mm": round(h, 1),
                                "orientation": "landscape" if w > h else "portrait",
                                "margins_mm": {k: (round(v, 1) if v is not None else None)
                                               for k, v in margins.items()},
                                "source": ext}
        elif ext == ".docx":
            zf = _open_office_zip(path, "docx")
            with zf:
                root = _zip_xml(zf, "word/document.xml")
            sect = root.find(".//w:sectPr", _NS)
            if sect is not None:
                pg = sect.find("w:pgSz", _NS)
                mar = sect.find("w:pgMar", _NS)
                if pg is not None:
                    tw = lambda v: round(int(v) * 25.4 / 1440, 1) if v else None
                    return {"width_mm": tw(pg.get(f"{{{_NS['w']}}}w")),
                            "height_mm": tw(pg.get(f"{{{_NS['w']}}}h")),
                            "orientation": pg.get(f"{{{_NS['w']}}}orient", "portrait"),
                            "margins_mm": {k: tw(mar.get(f"{{{_NS['w']}}}{k}"))
                                           if mar is not None else None
                                           for k in ("top", "bottom", "left", "right")},
                            "source": ext}
        elif ext == ".xlsx":
            zf = _open_office_zip(path, "xlsx")
            with zf:
                sheets = sorted(n for n in zf.namelist()
                                if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
                if not sheets:
                    return None
                root = _zip_xml(zf, sheets[0])
            setup = root.find("s:pageSetup", _NS)
            mar = root.find("s:pageMargins", _NS)
            paper_sizes = {1: "LETTER", 5: "LEGAL", 8: "A3", 9: "A4", 11: "A5"}
            if setup is not None or mar is not None:
                inches = lambda v: round(float(v) * 25.4, 1) if v else None
                return {"paper": paper_sizes.get(
                            int(setup.get("paperSize", "0")) if setup is not None else 0),
                        "orientation": (setup.get("orientation", "portrait")
                                        if setup is not None else "portrait"),
                        "margins_mm": {k: inches(mar.get(k)) if mar is not None else None
                                       for k in ("top", "bottom", "left", "right")},
                        "source": ext}
    except OfficeError:
        return None
    return None


def print_preview_data(text="", path=None, paper="A4", orientation="portrait",
                       margins_mm=20.0, font_size_pt=11.0, line_spacing=1.15) -> dict:
    """打印预览数据层：纸张/边距/方向 + 每行字数、每页行数、估算页数。

    诚实边界：这是按字宽模型估算（中文全角、英文约半角），不是排版引擎渲染；
    真实分页受字体/图片/表格影响，打印前请在 WPS/LibreOffice 预览确认。
    给 path 时读该文件正文，并附文件里已存的页面设置（document_setup）。
    """
    doc_setup = None
    if path is not None:
        doc_setup = page_setup_from_document(path)
        paragraphs = document_paragraphs(path)
        text = "\n".join(paragraphs)
    setup = normalize_page_setup(paper, orientation, margins_mm,
                                 font_size_pt, line_spacing)
    font_mm = setup["font_size_pt"] * 25.4 / 72
    capacity = setup["content_width_mm"] / font_mm  # 全角字数/行
    lines_per_page = max(1, int(setup["content_height_mm"]
                                // (font_mm * setup["line_spacing"])))
    total_lines = 0
    para_count = 0
    for para in (text or "").splitlines():
        stripped = para.strip()
        if not stripped:
            total_lines += 1
            continue
        para_count += 1
        width = sum(1.0 if ord(ch) >= 0x2E80 else 0.3 if ch == " " else 0.55
                    for ch in stripped)
        factor = 1.6 if stripped.startswith("# ") else 1.3 if stripped.startswith("##") else 1.0
        total_lines += max(1, math.ceil(width * factor / capacity))
    total_lines = max(total_lines, 1)
    warnings = []
    if min(setup["margins_mm"].values()) < 10:
        warnings.append("边距小于 10mm，部分打印机可能裁边")
    if setup["orientation"] == "landscape":
        warnings.append("横向打印请确认打印机纸张方向一致")
    return {**setup, "chars_per_line_est": int(capacity),
            "lines_per_page": lines_per_page, "paragraphs": para_count,
            "chars": len(text or ""), "lines_est": total_lines,
            "pages_est": math.ceil(total_lines / lines_per_page),
            "document_setup": doc_setup, "warnings": warnings,
            "note": "页数为字宽模型估算，不是排版渲染；打印前请在 WPS/LibreOffice 预览确认"}


def _odf_page_layout_xml(setup: dict) -> str:
    m = setup["margins_mm"]
    return (
        '<style:page-layout style:name="PageLayout">'
        f'<style:page-layout-properties fo:page-width="{setup["width_mm"]}mm" '
        f'fo:page-height="{setup["height_mm"]}mm" '
        f'style:print-orientation="{setup["orientation"]}" '
        f'fo:margin-top="{m["top"]}mm" fo:margin-bottom="{m["bottom"]}mm" '
        f'fo:margin-left="{m["left"]}mm" fo:margin-right="{m["right"]}mm"/>'
        '</style:page-layout>')


def _write_odf_package(out, ext: str, content_xml: str, title="", author="",
                       setup: dict | None = None) -> Path:
    """写 ODF 包：mimetype 必须第一条且不压缩（规范要求，LibreOffice 靠它识别）。"""
    setup = setup or normalize_page_setup()
    meta = ('<?xml version="1.0" encoding="UTF-8"?>'
            '<office:document-meta xmlns:office="' + _ODF_NS["office"] + '" '
            'xmlns:dc="' + _ODF_NS["dc"] + '" xmlns:meta="' + _ODF_NS["meta"] + '" '
            'office:version="1.2"><office:meta>'
            f'<dc:title>{xml_escape(title)}</dc:title>'
            f'<dc:creator>{xml_escape(author)}</dc:creator>'
            f'<meta:generator>puppy-office {VERSION}</meta:generator>'
            '</office:meta></office:document-meta>')
    styles = ('<?xml version="1.0" encoding="UTF-8"?>'
              '<office:document-styles xmlns:office="' + _ODF_NS["office"] + '" '
              'xmlns:style="' + _ODF_NS["style"] + '" xmlns:fo="' + _ODF_NS["fo"] + '" '
              'office:version="1.2"><office:styles>'
              '<style:default-style style:family="paragraph">'
              '<style:text-properties style:font-name="Microsoft YaHei" '
              'fo:font-size="11pt"/></style:default-style>'
              '<style:style style:name="Standard" style:family="paragraph"/>'
              '</office:styles><office:automatic-styles>'
              + _odf_page_layout_xml(setup) +
              '</office:automatic-styles><office:master-styles>'
              '<style:master-page style:name="Default" '
              'style:page-layout-name="PageLayout"/></office:master-styles>'
              '</office:document-styles>')
    manifest = ('<?xml version="1.0" encoding="UTF-8"?>'
                '<manifest:manifest xmlns:manifest="' + _ODF_NS["manifest"] + '" '
                'manifest:version="1.2">'
                f'<manifest:file-entry manifest:full-path="/" '
                f'manifest:media-type="{_ODF_MIME[ext]}"/>'
                '<manifest:file-entry manifest:full-path="content.xml" '
                'manifest:media-type="text/xml"/>'
                '<manifest:file-entry manifest:full-path="styles.xml" '
                'manifest:media-type="text/xml"/>'
                '<manifest:file-entry manifest:full-path="meta.xml" '
                'manifest:media-type="text/xml"/></manifest:manifest>')
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, "w") as zf:
        zf.writestr(zipfile.ZipInfo("mimetype"), _ODF_MIME[ext],
                    compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/manifest.xml", manifest, zipfile.ZIP_DEFLATED)
        zf.writestr("content.xml", content_xml, zipfile.ZIP_DEFLATED)
        zf.writestr("styles.xml", styles, zipfile.ZIP_DEFLATED)
        zf.writestr("meta.xml", meta, zipfile.ZIP_DEFLATED)
    return out


_ODF_AUTO_STYLES = (
    '<office:automatic-styles>'
    '<style:style style:name="T_bold" style:family="text">'
    '<style:text-properties fo:font-weight="bold"/></style:style>'
    '<style:style style:name="T_italic" style:family="text">'
    '<style:text-properties fo:font-style="italic"/></style:style>'
    '<style:style style:name="T_bolditalic" style:family="text">'
    '<style:text-properties fo:font-weight="bold" fo:font-style="italic"/></style:style>'
    '<style:style style:name="T_strike" style:family="text">'
    '<style:text-properties style:text-line-through-style="solid"/></style:style>'
    '<style:style style:name="T_underline" style:family="text">'
    '<style:text-properties style:text-underline-style="solid" '
    'style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>'
    '<style:style style:name="T_code" style:family="text">'
    '<style:text-properties style:font-name="Consolas" fo:background-color="#f0f0f0"/>'
    '</style:style>'
    '<style:style style:name="P_quote" style:family="paragraph">'
    '<style:paragraph-properties fo:margin-left="0.8cm"/>'
    '<style:text-properties fo:color="#555555" fo:font-style="italic"/></style:style>'
    '<style:style style:name="P_code" style:family="paragraph">'
    '<style:paragraph-properties fo:background-color="#f0f0f0"/>'
    '<style:text-properties style:font-name="Consolas" fo:font-size="10pt"/></style:style>'
    '<style:style style:name="Cell_header" style:family="table-cell">'
    '<style:table-cell-properties fo:background-color="#dbeafe" '
    'fo:border="0.05pt solid #999999"/>'
    '<style:text-properties fo:font-weight="bold"/></style:style>'
    '<style:style style:name="Cell_normal" style:family="table-cell">'
    '<style:table-cell-properties fo:border="0.05pt solid #999999"/></style:style>'
    '</office:automatic-styles>')


def _odf_inline_xml(text: str) -> str:
    """Markdown 行内格式 -> ODF span/a（链接只放行 http/https/mailto）。"""
    out, pos = [], 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            out.append(xml_escape(text[pos:m.start()]))
        tok = m.group(0)
        if tok.startswith("`"):
            out.append(f'<text:span text:style-name="T_code">{xml_escape(tok[1:-1])}</text:span>')
        elif tok.startswith("["):
            lm = re.match(r"\[([^\]]+)\]\(([^)]+)\)", tok)
            url = lm.group(2)
            if re.match(r"^(https?://|mailto:)", url):
                out.append(f'<text:a xlink:href="{xml_escape(url, {chr(34): chr(38)+chr(113)+chr(117)+chr(111)+chr(116)+chr(59)})}" '
                           f'xlink:type="simple">{_odf_inline_xml(lm.group(1))}</text:a>')
            else:
                out.append(xml_escape(lm.group(1)))
        elif tok.startswith("**"):
            inner = tok[2:-2]
            style = "T_bolditalic" if inner.startswith("*") and inner.endswith("*") else "T_bold"
            inner = inner[1:-1] if style == "T_bolditalic" else inner
            out.append(f'<text:span text:style-name="{style}">{_odf_inline_xml(inner)}</text:span>')
        elif tok.startswith("~~"):
            out.append(f'<text:span text:style-name="T_strike">{_odf_inline_xml(tok[2:-2])}</text:span>')
        elif tok.startswith("<u>"):
            out.append(f'<text:span text:style-name="T_underline">{_odf_inline_xml(tok[3:-4])}</text:span>')
        else:
            out.append(f'<text:span text:style-name="T_italic">{_odf_inline_xml(tok[1:-1])}</text:span>')
        pos = m.end()
    if pos < len(text):
        out.append(xml_escape(text[pos:]))
    return "".join(out)


def md_to_odt(text: str, out, title="", author="", page_setup=None) -> Path:
    """Markdown/纯文本 -> odt：标题/粗斜删下划线/链接/列表/任务/表格/引用/代码块。

    标准库生成真 ODF 包（mimetype 首条不压缩、manifest、页面设置），
    LibreOffice/WPS 打开即有排版；结构化排版不是所见即所得编辑（诚实边界）。
    """
    setup = page_setup if isinstance(page_setup, dict) and "width_mm" in page_setup \
        else normalize_page_setup(**(page_setup or {}))
    body: list[str] = []
    lines = (text or "").splitlines()
    i = 0
    list_stack: list[int] = []  # 已打开的列表层级

    def close_lists(to_level=-1):
        while list_stack and list_stack[-1] > to_level:
            body.append("</text:list-item></text:list>")
            list_stack.pop()

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if stripped.startswith("```"):
            close_lists()
            i += 1
            code = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i])
                i += 1
            i += 1
            for code_line in code or [""]:
                body.append(f'<text:p text:style-name="P_code">{xml_escape(code_line)}</text:p>')
            continue
        if not stripped:
            close_lists()
            i += 1
            continue
        if stripped == "[TOC]":
            close_lists()
            for entry in doc_toc(text):
                body.append("<text:p>" + "　" * (entry["level"] - 1)
                            + xml_escape(entry["text"]) + "</text:p>")
            i += 1
            continue
        if re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", stripped):
            close_lists()
            body.append("<text:p>————————</text:p>")
            i += 1
            continue
        # 表格：当前行 + 分隔行
        if "|" in line and i + 1 < len(lines) and _is_table_sep(lines[i + 1]):
            close_lists()
            header = _split_table_row(line)
            i += 2
            rows = [header]
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows.append(_split_table_row(lines[i]))
                i += 1
            width = max(len(r) for r in rows)
            cells_xml = []
            for ri, row in enumerate(rows):
                row = row + [""] * (width - len(row))
                style = "Cell_header" if ri == 0 else "Cell_normal"
                cells_xml.append("<table:table-row>" + "".join(
                    f'<table:table-cell table:style-name="{style}">'
                    f"<text:p>{_odf_inline_xml(c)}</text:p></table:table-cell>"
                    for c in row) + "</table:table-row>")
            body.append('<table:table table:name="Table1">'
                        + '<table:table-column/>' * width
                        + "".join(cells_xml) + "</table:table>")
            continue
        m = re.match(r"^(#{1,6})\s+(.+)$", stripped)
        if m:
            close_lists()
            level = len(m.group(1))
            body.append(f'<text:h text:outline-level="{level}">'
                        f'{_odf_inline_xml(m.group(2).strip())}</text:h>')
            i += 1
            continue
        m = re.match(r"^(\s*)(?:[-*+]|\d+[.)])\s+(.*)$", line)
        if m:
            level = len(m.group(1).replace("\t", "  ")) // 2
            content = m.group(2)
            task = re.match(r"^\[( |x|X)\]\s+(.*)$", content)
            if task:
                content = ("☑ " if task.group(1).lower() == "x" else "☐ ") + task.group(2)
            if not list_stack or level > list_stack[-1]:
                body.append("<text:list><text:list-item>")
                list_stack.append(level)
            elif level == list_stack[-1]:
                body.append("</text:list-item><text:list-item>")
            else:
                close_lists(level)
                body.append("</text:list-item><text:list-item>")
            body.append(f"<text:p>{_odf_inline_xml(content)}</text:p>")
            i += 1
            continue
        close_lists()
        if stripped.startswith(">"):
            body.append(f'<text:p text:style-name="P_quote">'
                        f'{_odf_inline_xml(stripped.lstrip("> ").strip())}</text:p>')
        else:
            body.append(f"<text:p>{_odf_inline_xml(stripped)}</text:p>")
        i += 1
    close_lists()
    content = ('<?xml version="1.0" encoding="UTF-8"?>'
               '<office:document-content xmlns:office="' + _ODF_NS["office"] + '" '
               'xmlns:text="' + _ODF_NS["text"] + '" xmlns:table="' + _ODF_NS["table"] + '" '
               'xmlns:style="' + _ODF_NS["style"] + '" xmlns:fo="' + _ODF_NS["fo"] + '" '
               'xmlns:xlink="' + _ODF_NS["xlink"] + '" office:version="1.2">'
               + _ODF_AUTO_STYLES
               + '<office:body><office:text>' + "".join(body)
               + '</office:text></office:body></office:document-content>')
    return _write_odf_package(out, ".odt", content, title=title or Path(out).stem,
                              author=author, setup=setup)


def text_to_odt(text: str, out, title="", author="") -> Path:
    return md_to_odt(text, out, title=title, author=author)


def rows_to_ods(rows, out, sheet_name="Sheet1", page_setup=None) -> Path:
    """rows -> ods：数字/布尔真类型，=公式存 OpenFormula + 缓存值（同 xlsx 策略）。"""
    setup = page_setup if isinstance(page_setup, dict) and "width_mm" in page_setup \
        else normalize_page_setup(**(page_setup or {}))
    computed = None
    if any(str(v).strip().startswith("=") for row in rows for v in row if v is not None):
        computed = evaluate_table_values(rows)
    width = max((len(r) for r in rows), default=0)
    col_widths = []
    for ci in range(width):
        longest = max((len(str(r[ci])) if ci < len(r) else 0) for r in rows) if rows else 8
        col_widths.append(min(12.0, max(2.2, longest * 0.45)))
    auto = ['<office:automatic-styles>']
    for ci, w in enumerate(col_widths):
        auto.append(f'<style:style style:name="Col{ci}" style:family="table-column">'
                    f'<style:table-column-properties style:column-width="{w:.1f}cm"/></style:style>')
    auto.append('<style:style style:name="Cell_header" style:family="table-cell">'
                '<style:table-cell-properties fo:background-color="#dbeafe"/>'
                '<style:text-properties fo:font-weight="bold"/></style:style>')
    auto.append('</office:automatic-styles>')
    trs = []
    for ri, row in enumerate(rows):
        cells = []
        for ci in range(width):
            val = row[ci] if ci < len(row) else ""
            s = "" if val is None else str(val)
            style = ' table:style-name="Cell_header"' if ri == 0 else ""
            if s.strip().startswith("=") and computed is not None:
                result = computed[ri][ci] if ci < len(computed[ri]) else ""
                formula = xml_escape(_excel_formula_to_odf(s.strip()), {'"': "&quot;"})
                if isinstance(result, bool):
                    cells.append(f'<table:table-cell{style} table:formula="{formula}" '
                                 f'office:value-type="boolean" '
                                 f'office:boolean-value="{"true" if result else "false"}">'
                                 f'<text:p>{"TRUE" if result else "FALSE"}</text:p>'
                                 '</table:table-cell>')
                elif isinstance(result, (int, float)):
                    cells.append(f'<table:table-cell{style} table:formula="{formula}" '
                                 f'office:value-type="float" office:value="{result:g}">'
                                 f'<text:p>{format_cell_value(result)}</text:p>'
                                 '</table:table-cell>')
                else:
                    display = "" if result is None else str(result)
                    cells.append(f'<table:table-cell{style} table:formula="{formula}" '
                                 f'office:value-type="string">'
                                 f'<text:p>{xml_escape(display)}</text:p></table:table-cell>')
                continue
            if s.strip().upper() in ("TRUE", "FALSE") and s.strip():
                cells.append(f'<table:table-cell{style} office:value-type="boolean" '
                             f'office:boolean-value="{s.strip().lower()}">'
                             f'<text:p>{s.strip().upper()}</text:p></table:table-cell>')
                continue
            try:
                num = float(s.replace(",", "")) if s.strip() else None
            except ValueError:
                num = None
            if num is not None and s.strip() and not re.match(r"^0\d", s.strip()):
                cells.append(f'<table:table-cell{style} office:value-type="float" '
                             f'office:value="{num:g}"><text:p>{xml_escape(s)}</text:p>'
                             '</table:table-cell>')
            elif s:
                cells.append(f'<table:table-cell{style} office:value-type="string">'
                             f'<text:p>{xml_escape(s)}</text:p></table:table-cell>')
            else:
                cells.append(f'<table:table-cell{style}/>')
        trs.append("<table:table-row>" + "".join(cells) + "</table:table-row>")
    safe_name = xml_escape(str(sheet_name or "Sheet1")[:31])
    content = ('<?xml version="1.0" encoding="UTF-8"?>'
               '<office:document-content xmlns:office="' + _ODF_NS["office"] + '" '
               'xmlns:text="' + _ODF_NS["text"] + '" xmlns:table="' + _ODF_NS["table"] + '" '
               'xmlns:style="' + _ODF_NS["style"] + '" xmlns:fo="' + _ODF_NS["fo"] + '" '
               'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" '
               'office:version="1.2">' + "".join(auto)
               + f'<office:body><office:spreadsheet><table:table table:name="{safe_name}">'
               + "".join(f'<table:table-column table:style-name="Col{ci}"/>'
                         for ci in range(width))
               + "".join(trs)
               + '</table:table></office:spreadsheet></office:body>'
               '</office:document-content>')
    return _write_odf_package(out, ".ods", content, title=Path(out).stem, setup=setup)


def odf_info(path) -> dict:
    """odt/ods 基本信息：类型/标题/作者/段落或行数/页面设置/批注修订数。"""
    ext = Path(path).suffix.lower()
    if ext not in _ODF_MIME:
        raise OfficeError(f"只支持 odt/ods 信息：{Path(path).name}")
    zf = _open_office_zip(path, ext[1:])
    with zf:
        names = zf.namelist()
        mime = zf.read("mimetype").decode("utf-8", "replace").strip() \
            if "mimetype" in names else ""
        title = author = ""
        if "meta.xml" in names:
            meta = _zip_xml(zf, "meta.xml")
            for el in meta.iter():
                if _local(el.tag) == "title" and el.text:
                    title = el.text
                if _local(el.tag) == "creator" and el.text:
                    author = el.text
    info = {"file": str(path), "format": ext[1:], "mimetype": mime,
            "title": title, "author": author,
            "page_setup": page_setup_from_document(path)}
    if ext == ".odt":
        text = odt_to_text(path)
        info.update({"paragraphs": len([l for l in text.splitlines() if l.strip()]),
                     "chars": len(text)})
    else:
        rows = ods_to_rows(path)
        info.update({"rows": len(rows),
                     "columns": max((len(r) for r in rows), default=0)})
    review = document_review(path)
    info["comments"] = len(review["comments"])
    info["revisions"] = len(review["revisions"])
    return info


# ---- 文档段落提取 / 文档比较（学 LibreOffice/ONLYOFFICE/WPS 比较，段落级）----
def document_paragraphs(path) -> list[str]:
    """把文档抽成段落列表供比较/预览：docx/odt/txt/md/pdf/表格/演示都认。"""
    p = Path(path)
    if not p.exists():
        raise OfficeError(f"文件不存在：{p}")
    ext = p.suffix.lower()
    if ext == ".docx":
        text = docx_to_text(p)
    elif ext == ".odt":
        text = odt_to_text(p)
    elif ext in (".txt", ".md", ".markdown"):
        text = read_text_file(p)
    elif ext == ".pdf":
        text = pdf_extract_text(p)
    elif ext in (".csv", ".tsv", ".xlsx", ".ods"):
        rows = table_computed_rows(p)
        return [" | ".join(r).strip(" |") for r in rows if any(c.strip() for c in r)]
    elif ext == ".pptx":
        return [" ".join(s["texts"]).strip() for s in pptx_outline(p) if s["texts"]]
    else:
        raise OfficeError(f"暂不支持比较这种文件：{p.name}"
                          "（docx/odt/txt/md/pdf/csv/xlsx/ods/pptx）")
    blocks = [b.strip() for b in re.split(r"\n\s*\n", text) if b.strip()]
    if len(blocks) <= 1:
        return [l.strip() for l in text.splitlines() if l.strip()]
    # 块内多行（如列表）逐行成段，比较粒度更细
    paras: list[str] = []
    for block in blocks:
        paras.extend(l.strip() for l in block.splitlines() if l.strip())
    return paras


def _word_diff(old: str, new: str) -> list[dict]:
    """段内词级差异：中文按字、英文按词，标出增/删片段。"""
    tokenize = lambda s: re.findall(r"[A-Za-z0-9]+|[^\sA-Za-z0-9]", s)
    old_t, new_t = tokenize(old), tokenize(new)
    out = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(
            None, old_t, new_t, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        if i2 > i1:
            out.append({"op": "deleted", "text": "".join(old_t[i1:i2])})
        if j2 > j1:
            out.append({"op": "added", "text": "".join(new_t[j1:j2])})
    return out


def compare_paragraphs(old: list[str], new: list[str],
                       include_unchanged=False) -> dict:
    """段落级 diff：增/删/改（改带相似度与词级差异），学比较面板的汇总。"""
    matcher = difflib.SequenceMatcher(None, old, new, autojunk=False)
    changes: list[dict] = []
    summary = {"old_paragraphs": len(old), "new_paragraphs": len(new),
               "added": 0, "deleted": 0, "modified": 0, "unchanged": 0}
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            summary["unchanged"] += i2 - i1
            if include_unchanged:
                for k in range(i2 - i1):
                    changes.append({"type": "unchanged", "old_index": i1 + k + 1,
                                    "new_index": j1 + k + 1, "old_text": old[i1 + k],
                                    "new_text": new[j1 + k], "similarity": 1.0,
                                    "word_diff": []})
        elif tag == "delete":
            for i in range(i1, i2):
                summary["deleted"] += 1
                changes.append({"type": "deleted", "old_index": i + 1,
                                "new_index": None, "old_text": old[i],
                                "new_text": "", "similarity": 0.0, "word_diff": []})
        elif tag == "insert":
            for j in range(j1, j2):
                summary["added"] += 1
                changes.append({"type": "added", "old_index": None,
                                "new_index": j + 1, "old_text": "",
                                "new_text": new[j], "similarity": 0.0,
                                "word_diff": []})
        else:  # replace：成对的算修改，多出的算增/删
            paired = min(i2 - i1, j2 - j1)
            for k in range(paired):
                o, n = old[i1 + k], new[j1 + k]
                summary["modified"] += 1
                changes.append({
                    "type": "modified", "old_index": i1 + k + 1,
                    "new_index": j1 + k + 1, "old_text": o, "new_text": n,
                    "similarity": round(difflib.SequenceMatcher(
                        None, o, n, autojunk=False).ratio(), 3),
                    "word_diff": _word_diff(o, n)})
            for i in range(i1 + paired, i2):
                summary["deleted"] += 1
                changes.append({"type": "deleted", "old_index": i + 1,
                                "new_index": None, "old_text": old[i],
                                "new_text": "", "similarity": 0.0, "word_diff": []})
            for j in range(j1 + paired, j2):
                summary["added"] += 1
                changes.append({"type": "added", "old_index": None,
                                "new_index": j + 1, "old_text": "",
                                "new_text": new[j], "similarity": 0.0,
                                "word_diff": []})
    return {"summary": summary, "changes": changes}


def compare_documents(old_path, new_path, include_unchanged=False) -> dict:
    """比较两份文档（可跨格式，如 docx vs odt），只报告不改原文件。"""
    result = compare_paragraphs(document_paragraphs(old_path),
                                document_paragraphs(new_path),
                                include_unchanged=include_unchanged)
    result["old"] = str(old_path)
    result["new"] = str(new_path)
    result["note"] = ("段落级比较：格式/图片/表格结构差异不在内；"
                      "接受/拒绝修订请回 WPS/LibreOffice 处理")
    return result


def format_compare(result: dict, fmt="md") -> str:
    fmt = (fmt or "md").lower()
    if fmt == "json":
        return json.dumps(result, ensure_ascii=False, indent=1) + "\n"
    s = result["summary"]
    head = (f"文档比较：旧 {s['old_paragraphs']} 段 → 新 {s['new_paragraphs']} 段；"
            f"新增 {s['added']}、删除 {s['deleted']}、修改 {s['modified']}、"
            f"未变 {s['unchanged']}")
    lines = [f"# {head}" if fmt == "md" else head, ""]
    if not result["changes"]:
        lines.append("两份文档段落完全一致。")
    marks = {"added": "+", "deleted": "-", "modified": "~", "unchanged": "="}
    labels = {"added": "新增", "deleted": "删除", "modified": "修改",
              "unchanged": "未变"}
    for c in result["changes"]:
        where = (f"旧第{c['old_index']}段" if c["old_index"] else "") + \
                (" → " if c["old_index"] and c["new_index"] else "") + \
                (f"新第{c['new_index']}段" if c["new_index"] else "")
        lines.append(f"{marks[c['type']]} [{labels[c['type']]}] {where}"
                     + (f"（相似度 {c['similarity']}）"
                        if c["type"] == "modified" else ""))
        if c["old_text"]:
            lines.append(f"  - {c['old_text']}")
        if c["new_text"]:
            lines.append(f"  + {c['new_text']}")
        for wd in c.get("word_diff", []):
            lines.append(f"    {'删' if wd['op'] == 'deleted' else '增'}：{wd['text']}")
    lines.append("")
    lines.append(result.get("note", ""))
    return "\n".join(lines) + "\n"


# ---- 修订/批注提取汇总（学审阅窗格；只提取不接受/拒绝，诚实说明范围）----
def _review_summary(comments: list, revisions: list) -> dict:
    by_author: dict[str, int] = {}
    by_type: dict[str, int] = {}
    for item in comments + revisions:
        author = item.get("author") or "（未知作者）"
        by_author[author] = by_author.get(author, 0) + 1
        kind = item.get("type") or "comment"
        by_type[kind] = by_type.get(kind, 0) + 1
    return {"comments": len(comments), "revisions": len(revisions),
            "by_author": by_author, "by_type": by_type}


def _docx_review(zf: zipfile.ZipFile):
    comments, revisions = [], []
    names = zf.namelist()
    anchored: dict[str, str] = {}
    if "word/document.xml" in names:
        root = _zip_xml(zf, "word/document.xml")
        open_ids: dict[str, list[str]] = {}
        for el in root.iter():
            tag = _local(el.tag)
            if tag == "commentRangeStart":
                open_ids[el.get(f"{{{_NS['w']}}}id", "")] = []
            elif tag == "commentRangeEnd":
                cid = el.get(f"{{{_NS['w']}}}id", "")
                anchored[cid] = "".join(open_ids.pop(cid, []))
            elif tag == "t" and el.text:
                for buf in open_ids.values():
                    buf.append(el.text)
        rev_tags = {"ins": "insertion", "del": "deletion",
                    "moveFrom": "move-from", "moveTo": "move-to",
                    "rPrChange": "format", "pPrChange": "paragraph-format"}
        for el in root.iter():
            tag = _local(el.tag)
            if tag in rev_tags:
                # 段落标记修订 w:pPr/w:rPr/w:ins 无正文，跳过空壳
                if tag == "ins":
                    text = "".join(t.text or "" for t in el.iter(f"{{{_NS['w']}}}t"))
                elif tag == "del":
                    text = "".join(t.text or ""
                                   for t in el.iter(f"{{{_NS['w']}}}delText"))
                else:
                    text = "".join(t.text or "" for t in el.iter(f"{{{_NS['w']}}}t"))
                if not text and tag in ("ins", "del"):
                    continue
                revisions.append({
                    "type": rev_tags[tag],
                    "id": el.get(f"{{{_NS['w']}}}id", ""),
                    "author": el.get(f"{{{_NS['w']}}}author", ""),
                    "date": el.get(f"{{{_NS['w']}}}date", ""), "text": text})
    if "word/comments.xml" in names:
        root = _zip_xml(zf, "word/comments.xml")
        for el in root.iter(f"{{{_NS['w']}}}comment"):
            cid = el.get(f"{{{_NS['w']}}}id", "")
            comments.append({
                "type": "comment", "id": cid,
                "author": el.get(f"{{{_NS['w']}}}author", ""),
                "date": el.get(f"{{{_NS['w']}}}date", ""),
                "text": "\n".join(
                    "".join(t.text or "" for t in p.iter(f"{{{_NS['w']}}}t"))
                    for p in el.findall("w:p", _NS)).strip(),
                "anchored_text": anchored.get(cid, "")})
    return comments, revisions


def _odf_review(zf: zipfile.ZipFile):
    comments, revisions = [], []
    root = _zip_xml(zf, "content.xml")
    for el in root.iter():
        if _local(el.tag) == "annotation":
            author = date = ""
            texts = []
            for sub in el.iter():
                stag = _local(sub.tag)
                if stag == "creator" and sub.text:
                    author = sub.text
                elif stag == "date" and sub.text:
                    date = sub.text
                elif stag == "p":
                    texts.append(_odf_inline_text(sub).strip())
            comments.append({"type": "comment", "id": _attr(el, "office", "name", ""),
                             "author": author, "date": date,
                             "text": "\n".join(t for t in texts if t),
                             "anchored_text": ""})
        elif _local(el.tag) == "changed-region":
            for change in el:
                ctag = _local(change.tag)
                if ctag not in ("insertion", "deletion", "format-change"):
                    continue
                author = date = ""
                texts = []
                for sub in change.iter():
                    stag = _local(sub.tag)
                    if stag == "creator" and sub.text:
                        author = sub.text
                    elif stag == "date" and sub.text:
                        date = sub.text
                    elif stag in ("p", "h"):
                        texts.append(_odf_inline_text(sub).strip())
                revisions.append({
                    "type": ctag, "id": _attr(el, "text", "id", ""),
                    "author": author, "date": date,
                    "text": " ".join(t for t in texts if t)})
        elif _local(el.tag) in ("cell-content-change", "insertion", "deletion",
                                "movement") and _attr(el, "table", "id", ""):
            # ods 表格修订（table:tracked-changes 下），粗粒度提取
            author = date = ""
            for sub in el.iter():
                if _local(sub.tag) == "creator" and sub.text:
                    author = sub.text
                elif _local(sub.tag) == "date" and sub.text:
                    date = sub.text
            revisions.append({"type": _local(el.tag),
                              "id": _attr(el, "table", "id", ""),
                              "author": author, "date": date, "text": ""})
    return comments, revisions


def _xlsx_review(zf: zipfile.ZipFile):
    comments, revisions = [], []
    for name in sorted(zf.namelist()):
        if re.fullmatch(r"xl/comments\d*\.xml", name):
            root = _zip_xml(zf, name)
            authors = ["".join(t.text or "" for t in a.iter())
                       for a in root.iter() if _local(a.tag) == "author"]
            for el in root.iter():
                if _local(el.tag) != "comment":
                    continue
                try:
                    author = authors[int(el.get("authorId", "0"))]
                except (ValueError, IndexError):
                    author = ""
                comments.append({
                    "type": "comment", "id": el.get("ref", ""), "author": author,
                    "date": "",
                    "text": "".join(t.text or "" for t in el.iter()
                                    if _local(t.tag) == "t"),
                    "anchored_text": el.get("ref", "")})
        elif "threadedComments" in name and name.endswith(".xml"):
            root = _zip_xml(zf, name)
            for el in root.iter():
                if _local(el.tag) == "threadedComment":
                    comments.append({
                        "type": "comment", "id": el.get("ref", ""),
                        "author": el.get("personId", ""),
                        "date": el.get("dT", ""),
                        "text": "".join(t.text or "" for t in el.iter()
                                        if _local(t.tag) == "t"),
                        "anchored_text": el.get("ref", "")})
        elif re.match(r"xl/revisions/", name) and name.endswith(".xml"):
            root = _zip_xml(zf, name)
            for el in root.iter():
                if _local(el.tag) in ("rrc", "rcc", "rdc", "ric", "rmv"):
                    revisions.append({
                        "type": _local(el.tag), "id": el.get("ref", ""),
                        "author": el.get("userName", ""),
                        "date": el.get("dateTime", ""), "text": ""})
    return comments, revisions


def _pptx_review(zf: zipfile.ZipFile):
    comments = []
    authors: dict[str, str] = {}
    if "ppt/commentAuthors.xml" in zf.namelist():
        root = _zip_xml(zf, "ppt/commentAuthors.xml")
        for el in root.iter():
            if _local(el.tag) == "cmAuthor":
                authors[el.get("id", "")] = el.get("name", "")
    for name in sorted(zf.namelist()):
        if re.fullmatch(r"ppt/comments/comment\d+\.xml", name):
            root = _zip_xml(zf, name)
            for el in root.iter():
                if _local(el.tag) == "cm":
                    comments.append({
                        "type": "comment", "id": el.get("idx", ""),
                        "author": authors.get(el.get("authorId", ""), ""),
                        "date": el.get("dt", ""),
                        "text": "".join(t.text or "" for t in el.iter()
                                        if _local(t.tag) == "text"),
                        "anchored_text": ""})
    return comments, []


def document_review(path) -> dict:
    """提取修订/批注清单并汇总（作者/类型计数）。

    支持：docx（w:ins/w:del/移动/格式修订 + comments.xml 含锚定原文）、
    odt/ods（office:annotation + tracked-changes）、xlsx（批注/ threaded/
    修订日志粗粒度）、pptx（幻灯批注）、pdf（批注清单复用）。
    只提取报告，不接受/拒绝修订、不改文件；txt/md 无内嵌审阅层会明说。
    """
    p = Path(path)
    if not p.exists():
        raise OfficeError(f"文件不存在：{p}")
    ext = p.suffix.lower()
    notes: list[str] = []
    if ext in (".txt", ".md", ".markdown", ".csv"):
        comments, revisions = [], []
        notes.append("纯文本/CSV 没有内嵌修订批注层；要审阅请用 docx/odt/pdf")
    elif ext == ".pdf":
        try:
            items = pdf_list_annotations(p)
        except OfficeError as e:
            items = []
            notes.append(f"PDF 批注读取受限：{e}")
        comments = [{"type": i.get("kind", "annotation"), "id": str(i.get("page", "")),
                     "author": i.get("author", ""), "date": "",
                     "text": i.get("content", ""), "anchored_text": ""}
                    for i in items]
        revisions = []
        notes.append("PDF 只有批注层，没有 Word 式修订记录")
    elif ext in (".docx", ".odt", ".ods", ".xlsx", ".pptx"):
        zf = _open_office_zip(p, ext[1:])
        with zf:
            if ext == ".docx":
                comments, revisions = _docx_review(zf)
                notes.append("段落标记/表格行修订等空壳记录已跳过；"
                             "接受/拒绝请回 WPS/Word/LibreOffice")
            elif ext in (".odt", ".ods"):
                comments, revisions = _odf_review(zf)
                notes.append("ODF 修订按 changed-region 提取；"
                             "ods 表格修订为粗粒度（类型/作者/时间）")
            elif ext == ".xlsx":
                comments, revisions = _xlsx_review(zf)
                notes.append("xlsx 修订日志为粗粒度提取；批注锚点为单元格坐标")
            else:
                comments, revisions = _pptx_review(zf)
                notes.append("pptx 只有幻灯批注，没有修订记录")
    else:
        raise OfficeError(f"暂不支持提取审阅层：{p.name}"
                          "（docx/odt/ods/xlsx/pptx/pdf/txt/md/csv）")
    return {"file": str(p), "format": ext[1:], "comments": comments,
            "revisions": revisions,
            "summary": _review_summary(comments, revisions), "notes": notes}


def format_review(review: dict, fmt="md") -> str:
    fmt = (fmt or "md").lower()
    if fmt == "json":
        return json.dumps(review, ensure_ascii=False, indent=1) + "\n"
    s = review["summary"]
    lines = [f"{'# ' if fmt == 'md' else ''}修订/批注清单：{Path(review['file']).name}"
             f"（批注 {s['comments']} 条、修订 {s['revisions']} 条）", ""]
    if s["by_author"]:
        lines.append("按作者：" + "、".join(f"{a} {n}" for a, n in s["by_author"].items()))
    if s["by_type"]:
        lines.append("按类型：" + "、".join(f"{t} {n}" for t, n in s["by_type"].items()))
    if lines[-1]:
        lines.append("")
    for c in review["comments"]:
        lines.append(f"- [批注] {c['author'] or '未知作者'} {c['date']}".rstrip()
                     + (f"（锚定：{c['anchored_text']}）" if c.get("anchored_text") else ""))
        if c["text"]:
            lines.append(f"  {c['text']}")
    for r in review["revisions"]:
        lines.append(f"- [修订/{r['type']}] {r['author'] or '未知作者'} {r['date']}".rstrip())
        if r["text"]:
            lines.append(f"  {r['text']}")
    if not review["comments"] and not review["revisions"]:
        lines.append("（没有修订或批注）")
    for note in review.get("notes", []):
        lines.append(f"注：{note}")
    return "\n".join(lines) + "\n"


# ---- 宏：诚实不做，只检测不执行 ----
MACRO_POLICY = (
    "小狗办公不执行宏（VBA/StarBasic/JavaScript 宏都不跑）：宏是不可信代码，"
    "能读写文件、联网、调用系统命令，LibreOffice/Collabora 默认也禁用或警告。"
    "替代办法：批量转换、邮件合并、公式、文档比较/体检等内置功能覆盖常见自动化；"
    "确需宏逻辑时，请在 LibreOffice/WPS 里审查代码后手动运行，或改写成本机脚本。")


def macro_scan(path) -> dict:
    """检测文件是否带宏部件（只看包内条目名，绝不执行/解压运行）。"""
    p = Path(path)
    if not p.exists():
        raise OfficeError(f"文件不存在：{p}")
    ext = p.suffix.lower()
    entries: list[str] = []
    if ext in (".docx", ".docm", ".xlsx", ".xlsm", ".pptx", ".pptm",
               ".odt", ".ods", ".odp"):
        try:
            zf = _open_office_zip(p, ext[1:])
        except OfficeError:
            return {"file": str(p), "has_macros": ext in (".docm", ".xlsm", ".pptm"),
                    "entries": [], "executed": False, "policy": MACRO_POLICY,
                    "note": "文件打不开，仅按扩展名判断"}
        with zf:
            for name in zf.namelist():
                low = name.lower()
                if ("vbaproject" in low or low.startswith("basic/")
                        or "/basic/" in low or low.startswith("scripts/")
                        or low.endswith((".bas", ".vba"))):
                    entries.append(name)
    has = bool(entries) or ext in (".docm", ".xlsm", ".pptm")
    return {"file": str(p), "has_macros": has, "entries": entries,
            "executed": False, "policy": MACRO_POLICY,
            "note": "检测到宏部件，已忽略不执行" if has else "未检测到宏部件"}


# ---- 批量转换增强（目录/多文件、失败隔离、汇总报告、不覆盖源文件）----
CONVERSIONS = {
    (".docx", ".txt"), (".docx", ".md"), (".docx", ".html"), (".docx", ".odt"),
    (".docx", ".pdf"),
    (".odt", ".txt"), (".odt", ".md"), (".odt", ".html"), (".odt", ".docx"),
    (".odt", ".pdf"),
    (".txt", ".docx"), (".md", ".docx"), (".txt", ".odt"), (".md", ".odt"),
    (".txt", ".html"), (".md", ".html"), (".txt", ".pdf"), (".md", ".pdf"),
    (".txt", ".pptx"), (".md", ".pptx"),
    (".csv", ".xlsx"), (".csv", ".ods"), (".xlsx", ".csv"), (".xlsx", ".ods"),
    (".ods", ".csv"), (".ods", ".xlsx"), (".ods", ".txt"),
    (".pptx", ".txt"), (".pptx", ".md"), (".pdf", ".txt"),
}
_BATCH_SOURCE_EXTS = {".docx", ".odt", ".txt", ".md", ".csv", ".xlsx", ".ods",
                      ".pptx", ".pdf"} | IMAGE_EXTS


def convert_file(src, out=None) -> Path:
    """单文件转换（v1.4 扩 ODF）：绝不覆盖源文件本身。"""
    src = Path(src)
    if not src.exists():
        raise OfficeError(f"文件不存在：{src}")
    if src.is_dir():
        raise OfficeError(f"这是文件夹，请用批量转换：{src}")
    ext = src.suffix.lower()
    if ext in IMAGE_EXTS:
        dst = Path(out) if out else src.with_suffix(".pdf")
        if dst.resolve() == src.resolve():
            raise OfficeError("输出不能覆盖源文件，请换一个输出路径")
        dst.parent.mkdir(parents=True, exist_ok=True)
        return images_to_pdf([src], dst)
    if not out:
        raise OfficeError("请指定输出文件（决定转成什么格式）")
    dst = Path(out)
    if dst.resolve() == src.resolve():
        raise OfficeError("输出不能覆盖源文件，请换一个输出路径")
    pair = (ext, dst.suffix.lower())
    if pair not in CONVERSIONS:
        raise OfficeError(f"暂不支持 {ext} → {dst.suffix}；支持的转换见 README")
    dst.parent.mkdir(parents=True, exist_ok=True)
    target = dst.suffix.lower()
    if ext in (".docx", ".odt"):
        md_text = (docx_to_text(src, markdown=True) if ext == ".docx"
                   else odt_to_text(src, markdown=True))
        plain = (docx_to_text(src) if ext == ".docx" else odt_to_text(src))
        if target == ".html":
            dst.write_text(md_to_html(md_text, title=src.stem), encoding="utf-8")
        elif target == ".docx":
            md_to_docx(md_text, dst, title=src.stem)
        elif target == ".odt":
            md_to_odt(md_text, dst, title=src.stem)
        elif target == ".pdf":
            text_to_pdf(plain, dst, title=src.stem)
        else:
            dst.write_text(md_text if target == ".md" else plain, encoding="utf-8")
    elif target == ".pptx":
        outline_to_pptx(read_text_file(src), dst)
    elif target == ".docx":
        text_to_docx(read_text_file(src), dst)
    elif target == ".odt":
        md_to_odt(read_text_file(src), dst, title=src.stem)
    elif target == ".html":
        dst.write_text(md_to_html(read_text_file(src), title=src.stem),
                       encoding="utf-8")
    elif target == ".pdf":
        text_to_pdf(read_text_file(src), dst, title=src.stem)
    elif pair in ((".csv", ".xlsx"), (".ods", ".xlsx")):
        rows_to_xlsx(read_table(src), dst)
    elif pair in ((".csv", ".ods"), (".xlsx", ".ods")):
        rows_to_ods(read_table(src), dst)
    elif pair in ((".xlsx", ".csv"), (".ods", ".csv")):
        write_csv_rows(table_computed_rows(src), dst)  # 公式算成值再导出
    elif pair == (".ods", ".txt"):
        dst.write_text("\n".join(" | ".join(r) for r in table_computed_rows(src)) + "\n",
                       encoding="utf-8")
    elif ext == ".pptx":
        outline = pptx_outline(src)
        dst.write_text(outline_to_md(outline) if target == ".md"
                       else "\n".join(" ".join(s["texts"]) for s in outline),
                       encoding="utf-8")
    elif pair == (".pdf", ".txt"):
        dst.write_text(pdf_extract_text(src), encoding="utf-8")
    recent_add(src)
    return dst


def batch_convert(inputs, target_ext: str, out_dir, recursive=False,
                  report_path=None) -> list[dict]:
    """批量转到同一目标格式：多文件或目录（可递归），失败隔离、逐条报告。

    - 输出目录与源同处也不覆盖源文件：目标已存在自动加 (1)(2) 序号
    - 目录模式保留相对子路径（防同名互撞），路径穿越被 _safe_join 拦下
    - 符号链接文件/目录跳过并报告（防顺链接写到别处）
    - report_path 给定时把汇总报告写成 md/json/txt
    """
    target_ext = target_ext.lower()
    if not target_ext.startswith("."):
        target_ext = "." + target_ext
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    jobs: list[tuple[Path, Path]] = []  # (源, 相对输出路径)
    results: list[dict] = []
    for item in inputs:
        item = Path(item)
        if item.is_dir():
            if item.is_symlink():
                results.append({"src": str(item), "out": "", "ok": False,
                                "status": "skipped",
                                "error": "跳过符号链接目录（安全）"})
                continue
            found = sorted(item.rglob("*") if recursive else item.iterdir())
            for f in found:
                if f.is_dir():
                    continue
                if f.suffix.lower() not in _BATCH_SOURCE_EXTS:
                    continue
                rel = f.relative_to(item) if recursive else Path(f.name)
                jobs.append((f, rel.with_suffix(target_ext)))
        else:
            jobs.append((item, Path(item.stem + target_ext)))
    for src, rel_out in jobs:
        if src.is_symlink():
            results.append({"src": str(src), "out": "", "ok": False,
                            "status": "skipped", "error": "跳过符号链接文件（安全）"})
            continue
        try:
            dst = _unique(_safe_join(out_dir, rel_out))
            if dst.resolve() == src.resolve():
                dst = _unique(dst.with_name(dst.stem + "-转换" + dst.suffix))
            convert_file(src, dst)
            results.append({"src": str(src), "out": str(dst), "ok": True,
                            "status": "ok", "error": ""})
        except Exception as e:
            results.append({"src": str(src), "out": "", "ok": False,
                            "status": "error", "error": str(e)})
    if report_path:
        report_path = Path(report_path)
        report_path.parent.mkdir(parents=True, exist_ok=True)
        fmt = report_path.suffix.lower().lstrip(".")
        report_path.write_text(
            batch_convert_report(results, fmt if fmt in ("md", "json", "txt") else "md"),
            encoding="utf-8")
    return results


def batch_convert_report(results: list[dict], fmt="md") -> str:
    ok = sum(1 for r in results if r["ok"])
    skipped = sum(1 for r in results if r.get("status") == "skipped")
    failed = len(results) - ok - skipped
    if fmt == "json":
        return json.dumps({"total": len(results), "ok": ok, "failed": failed,
                           "skipped": skipped, "results": results},
                          ensure_ascii=False, indent=1) + "\n"
    lines = [f"{'# ' if fmt == 'md' else ''}批量转换汇总：共 {len(results)} 个，"
             f"成功 {ok}、失败 {failed}、跳过 {skipped}", ""]
    for r in results:
        if r["ok"]:
            lines.append(f"✅ {r['src']} → {r['out']}")
        elif r.get("status") == "skipped":
            lines.append(f"⏭ {r['src']}：{r['error']}")
        else:
            lines.append(f"❌ {r['src']}：{r['error']}")
    return "\n".join(lines) + "\n"
