#!/usr/bin/env python3
"""本地 MSG/EML 转 PDF 工具：批量转换邮件并分离附件。"""

from __future__ import annotations

import argparse
import hashlib
import html
import json
import os
import queue
import re
import shutil
import sys
import threading
import traceback
from dataclasses import dataclass
from email import policy
from email.parser import BytesParser
import mimetypes
from pathlib import Path

HERE = Path(__file__).resolve().parent
VENDOR = HERE / "vendor"
if VENDOR.exists():
    sys.path.insert(0, str(VENDOR))

import extract_msg
from bs4 import BeautifulSoup
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate, Frame, KeepTogether, PageTemplate, Paragraph, Spacer, Table, TableStyle,
)


INVALID = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def user_config_dir() -> Path:
    if sys.platform == "win32":
        base = Path(os.environ.get("APPDATA", Path.home()))
        return base / "EmailToPDF"
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / "EmailToPDF"
    return Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config")) / "email-to-pdf"


SETTINGS_FILE = user_config_dir() / "settings.json"


def load_settings() -> dict:
    try:
        data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError, TypeError):
        return {}


def save_output_setting(path: str):
    try:
        SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
        SETTINGS_FILE.write_text(
            json.dumps({"output_dir": path}, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass


def safe_name(value: str, fallback: str = "未命名") -> str:
    value = INVALID.sub("_", (value or "").strip()).rstrip(". ")
    return value[:180] or fallback


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    for index in range(2, 10000):
        candidate = path.with_name(f"{path.stem}_{index}{path.suffix}")
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"无法生成不重名的文件：{path.name}")


def clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).replace("\x00", "").strip()


def body_text(message) -> str:
    text = clean_text(getattr(message, "body", ""))
    if text:
        return text
    raw_html = getattr(message, "htmlBody", None)
    if isinstance(raw_html, bytes):
        raw_html = raw_html.decode("utf-8", errors="replace")
    if raw_html:
        soup = BeautifulSoup(raw_html, "html.parser")
        return soup.get_text("\n", strip=True)
    return "（邮件无可读取的正文）"


@dataclass
class MailContent:
    subject: str = ""
    sender: str = ""
    to: str = ""
    cc: str = ""
    date: str = ""
    body: str = ""


def parse_eml(source: Path) -> tuple[MailContent, list[tuple[str, bytes]]]:
    """按 MIME 标准读取 EML，并返回正文与需要单独保存的附件。"""
    message = BytesParser(policy=policy.default).parsebytes(source.read_bytes())

    plain_parts, html_parts, attachments = [], [], []
    for index, part in enumerate(message.walk(), 1):
        if part.is_multipart():
            continue
        disposition = part.get_content_disposition()
        filename = part.get_filename()
        content_type = part.get_content_type()
        is_attachment = disposition == "attachment" or bool(filename)
        if is_attachment:
            payload = part.get_payload(decode=True)
            if payload is None:
                content = part.get_content()
                if isinstance(content, str):
                    payload = content.encode("utf-8", errors="replace")
                elif hasattr(content, "as_bytes"):
                    payload = content.as_bytes(policy=policy.default)
                else:
                    payload = bytes(content)
            if not filename:
                extension = mimetypes.guess_extension(content_type) or ".bin"
                filename = f"附件_{index}{extension}"
            attachments.append((safe_name(str(filename), f"附件_{index}"), payload))
            continue
        try:
            content = part.get_content()
        except Exception:
            payload = part.get_payload(decode=True) or b""
            content = payload.decode(part.get_content_charset() or "utf-8", errors="replace")
        if content_type == "text/plain" and isinstance(content, str):
            plain_parts.append(content)
        elif content_type == "text/html" and isinstance(content, str):
            html_parts.append(content)

    if plain_parts:
        body = "\n\n".join(plain_parts)
    elif html_parts:
        body = "\n\n".join(BeautifulSoup(value, "html.parser").get_text("\n", strip=True)
                              for value in html_parts)
    else:
        body = "（邮件无可读取的正文）"

    def header(name: str) -> str:
        return clean_text(message.get(name, ""))

    return MailContent(subject=header("Subject"), sender=header("From"), to=header("To"),
                       cc=header("Cc"), date=header("Date"), body=body), attachments


def attachment_name(att, index: int) -> str:
    for attr in ("longFilename", "shortFilename", "name"):
        value = clean_text(getattr(att, attr, ""))
        if value:
            return safe_name(value, f"附件_{index}")
    return f"附件_{index}"


def save_attachment(att, target: Path) -> Path:
    target.parent.mkdir(parents=True, exist_ok=True)
    target = unique_path(target)
    try:
        result = att.save(customPath=str(target.parent), customFilename=target.name)
        if target.exists():
            return target
        if isinstance(result, tuple) and result:
            possible = target.parent / str(result[-1])
            if possible.exists():
                return possible
    except Exception:
        data = getattr(att, "data", None)
        if isinstance(data, (bytes, bytearray)):
            target.write_bytes(data)
            return target
        raise
    raise RuntimeError(f"附件未能保存：{target.name}")


MAIL_FONT = "MailChinese"


def register_fonts():
    """优先嵌入系统中文字体，保证 PDF 换一台电脑也能正常显示。"""
    global MAIL_FONT
    candidates = [
        str(Path.home() / "Library/Fonts/SourceHanSerifCN-Regular.otf"),
        "/Library/Fonts/SourceHanSerifCN-Regular.otf",
        "/System/Library/Fonts/STHeiti Medium.ttc",
        "/System/Library/Fonts/Supplemental/Songti.ttc",
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simsun.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    ]
    for path in candidates:
        if Path(path).exists():
            try:
                pdfmetrics.registerFont(TTFont(MAIL_FONT, path, subfontIndex=0))
                return
            except Exception:
                continue
    pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    MAIL_FONT = "STSong-Light"


class MailDocTemplate(BaseDocTemplate):
    def __init__(self, filename, title):
        super().__init__(filename, pagesize=A4, leftMargin=19 * mm, rightMargin=19 * mm,
                         topMargin=20 * mm, bottomMargin=18 * mm, title=title,
                         author="邮件转 PDF 工具")
        frame = Frame(self.leftMargin, self.bottomMargin, self.width, self.height, id="mail")
        self.addPageTemplates(PageTemplate(id="mail", frames=frame, onPage=self._decorate))

    def _decorate(self, canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#DED8D1"))
        canvas.line(self.leftMargin, 13 * mm, A4[0] - self.rightMargin, 13 * mm)
        canvas.setFont(MAIL_FONT, 8)
        canvas.setFillColor(colors.HexColor("#6B625D"))
        canvas.drawString(self.leftMargin, 8.5 * mm, "由邮件转 PDF 工具生成")
        canvas.drawRightString(A4[0] - self.rightMargin, 8.5 * mm, f"第 {doc.page} 页")
        canvas.restoreState()


def paragraph_text(text: str) -> str:
    escaped = html.escape(clean_text(text) or "—")
    escaped = escaped.replace("\t", "　　").replace("\n", "<br/>")
    return escaped


def create_pdf(message, pdf_path: Path, attachment_names: list[str]):
    register_fonts()
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("MailTitle", parent=styles["Title"], fontName=MAIL_FONT,
                                 fontSize=18, leading=26, textColor=colors.HexColor("#1A1A1A"),
                                 alignment=TA_LEFT, spaceAfter=6 * mm)
    meta_label = ParagraphStyle("MetaLabel", fontName=MAIL_FONT, fontSize=9.5,
                                leading=14, textColor=colors.HexColor("#6B625D"))
    meta_value = ParagraphStyle("MetaValue", fontName=MAIL_FONT, fontSize=9.5,
                                leading=14, textColor=colors.HexColor("#1A1A1A"))
    section = ParagraphStyle("Section", fontName=MAIL_FONT, fontSize=12, leading=18,
                             textColor=colors.HexColor("#D97757"), spaceBefore=5 * mm,
                             spaceAfter=3 * mm)
    body = ParagraphStyle("Body", fontName=MAIL_FONT, fontSize=10.5, leading=17,
                          textColor=colors.HexColor("#25211F"), alignment=TA_LEFT,
                          splitLongWords=True, wordWrap="CJK", allowWidows=0, allowOrphans=0)
    small = ParagraphStyle("Small", parent=body, fontSize=9, leading=14,
                           textColor=colors.HexColor("#4A4543"))

    subject = clean_text(getattr(message, "subject", "")) or "（无主题）"
    fields = [
        ("发件人", clean_text(getattr(message, "sender", ""))),
        ("收件人", clean_text(getattr(message, "to", ""))),
        ("抄送", clean_text(getattr(message, "cc", ""))),
        ("发送时间", clean_text(getattr(message, "date", ""))),
    ]
    rows = []
    for label, value in fields:
        if value:
            rows.append([Paragraph(label, meta_label), Paragraph(paragraph_text(value), meta_value)])
    table = Table(rows, colWidths=[24 * mm, 132 * mm], hAlign="LEFT")
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F5F1EC")),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#E1DAD3")),
        ("INNERGRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#E8E2DC")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))

    story = [Paragraph(paragraph_text(subject), title_style), table,
             Paragraph("邮件正文", section)]
    chunks = re.split(r"\n{2,}", body_text(message))
    for chunk in chunks:
        if chunk.strip():
            story.extend([Paragraph(paragraph_text(chunk), body), Spacer(1, 2.2 * mm)])
    story.append(Paragraph(f"附件（{len(attachment_names)}）", section))
    if attachment_names:
        for index, name in enumerate(attachment_names, 1):
            story.append(Paragraph(f"{index}. {paragraph_text(name)}", small))
            story.append(Spacer(1, 1.2 * mm))
    else:
        story.append(Paragraph("无附件", small))
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    MailDocTemplate(str(pdf_path), subject).build(story)


@dataclass
class ConversionResult:
    source: Path
    pdf: Path | None
    attachment_count: int
    error: str = ""
    duplicate: bool = False
    duplicate_of: str = ""


def convert_one(source: Path, output_root: Path) -> ConversionResult:
    message = None
    try:
        mail_dir = unique_path(output_root / safe_name(source.stem))
        mail_dir.mkdir(parents=True, exist_ok=False)
        attachment_dir = mail_dir / "附件"
        names = []
        if source.suffix.lower() == ".eml":
            message, eml_attachments = parse_eml(source)
            for name, data in eml_attachments:
                target = unique_path(attachment_dir / name)
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(data)
                names.append(target.name)
        else:
            message = extract_msg.openMsg(str(source))
            for index, att in enumerate(message.attachments, 1):
                name = attachment_name(att, index)
                saved = save_attachment(att, attachment_dir / name)
                names.append(saved.name)
        pdf_path = mail_dir / f"{safe_name(source.stem)}.pdf"
        create_pdf(message, pdf_path, names)
        return ConversionResult(source, pdf_path, len(names))
    except Exception as exc:
        return ConversionResult(source, None, 0, f"{type(exc).__name__}: {exc}")
    finally:
        if message is not None and hasattr(message, "close"):
            try:
                message.close()
            except Exception:
                pass


def collect_emails(input_path: Path | list[Path] | tuple[Path, ...], recursive: bool = True) -> list[Path]:
    if isinstance(input_path, (list, tuple)):
        found = []
        for item in input_path:
            found.extend(collect_emails(Path(item), recursive))
        return sorted(dict.fromkeys(found), key=lambda p: str(p).lower())
    if input_path.is_file():
        return [input_path] if input_path.suffix.lower() in {".msg", ".eml"} else []
    iterator = input_path.rglob("*") if recursive else input_path.glob("*")
    return sorted((p for p in iterator if p.is_file() and p.suffix.lower() in {".msg", ".eml"}),
                  key=lambda p: str(p).lower())


def file_digest(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_index(output_root: Path) -> dict:
    path = output_root / ".email_conversion_index.json"
    legacy = output_root / ".msg_conversion_index.json"
    try:
        data = json.loads((path if path.exists() else legacy).read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError, TypeError):
        return {}


def save_index(output_root: Path, index: dict):
    path = output_root / ".email_conversion_index.json"
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(path)


def convert_batch(input_path: Path | list[Path] | tuple[Path, ...], output_root: Path, recursive: bool = True,
                  progress=None) -> list[ConversionResult]:
    files = collect_emails(input_path, recursive)
    output_root.mkdir(parents=True, exist_ok=True)
    results = []
    for index, source in enumerate(files, 1):
        if progress:
            progress(index, len(files), source.name)
        digest = file_digest(source)
        prior = load_index(output_root).get(digest)
        prior_pdf = Path(prior.get("pdf", "")) if isinstance(prior, dict) else Path()
        if prior and prior_pdf.is_file():
            results.append(ConversionResult(source, prior_pdf, 0, duplicate=True,
                                             duplicate_of=prior.get("source", "")))
            continue
        result = convert_one(source, output_root)
        results.append(result)
        if not result.error and result.pdf:
            current = load_index(output_root)
            current[digest] = {"source": str(source), "pdf": str(result.pdf)}
            save_index(output_root, current)
    failures = [r for r in results if r.error]
    if failures:
        log = output_root / "转换失败记录.txt"
        log.write_text("\n".join(f"{r.source}\n  {r.error}" for r in failures), encoding="utf-8")
    duplicates = [r for r in results if r.duplicate]
    if duplicates:
        log = output_root / "重复邮件记录.txt"
        log.write_text("\n".join(f"重复：{r.source}\n原邮件：{r.duplicate_of or '此前已转换'}"
                                 for r in duplicates), encoding="utf-8")
    return results


def cli(args) -> int:
    input_path = Path(args.input).expanduser().resolve()
    output = Path(args.output).expanduser().resolve() if args.output else input_path.parent / "邮件转换结果"
    results = convert_batch(input_path, output, not args.no_recursive,
                            lambda i, n, f: print(f"[{i}/{n}] {f}"))
    if not results:
        print("未找到 .msg 或 .eml 文件", file=sys.stderr)
        return 2
    duplicates = sum(r.duplicate for r in results)
    ok = sum(not r.error and not r.duplicate for r in results)
    failures = sum(bool(r.error) for r in results)
    print(f"完成：新转换 {ok}，重复跳过 {duplicates}，失败 {failures}；输出：{output}")
    return 0 if not failures else 1


def gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("邮件转 PDF · MSG / EML")
    root.geometry("920x600")
    root.minsize(840, 550)
    bg, card, ink, aux, accent = "#FAF8F5", "#FFFFFF", "#1A1A1A", "#4A4543", "#D97757"
    root.configure(bg=bg)
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure("Claude.Horizontal.TProgressbar", background=accent, troughcolor="#E9E3DD",
                    borderwidth=0, lightcolor=accent, darkcolor=accent)
    ui_font = "思源宋体 CN"
    font = (ui_font, 13)
    input_var = tk.StringVar()
    output_var = tk.StringVar(value=load_settings().get("output_dir", ""))
    status_var = tk.StringVar(value="可一次多选 MSG / EML，也可扫描整个文件夹")
    selected_sources: list[Path] = []
    ui_events: queue.Queue = queue.Queue()

    header = tk.Frame(root, bg=bg)
    header.pack(fill="x", padx=48, pady=(38, 24))
    tk.Label(header, text="LOCAL EMAIL ARCHIVE", font=(ui_font, 10), fg=accent, bg=bg).pack(anchor="w")
    tk.Label(header, text="邮件转 PDF", font=(ui_font, 28, "bold"), fg=ink, bg=bg).pack(anchor="w", pady=(5, 3))
    tk.Label(header, text="MSG 与 EML 批量转换 · 附件独立归档 · 重复邮件自动识别",
             font=font, fg=aux, bg=bg).pack(anchor="w")

    panel_border = tk.Frame(root, bg="#E7E0D9", padx=1, pady=1)
    panel_border.pack(fill="x", padx=48)
    panel = tk.Frame(panel_border, bg=card, padx=24, pady=22)
    panel.pack(fill="both")

    def row(label, variable, choose, choose_folder=None):
        line = tk.Frame(panel, bg=card)
        line.pack(fill="x", pady=8)
        tk.Label(line, text=label, width=8, anchor="w", font=(ui_font, 12), fg=aux, bg=card).pack(side="left")
        entry_border = tk.Frame(line, bg="#E7E0D9", padx=1, pady=1)
        entry_border.pack(side="left", fill="x", expand=True, padx=(0, 12))
        entry = tk.Entry(entry_border, textvariable=variable, font=(ui_font, 12), relief="flat",
                         bg=bg, fg=ink, insertbackground=accent, readonlybackground=bg)
        entry.pack(fill="x", ipady=8, padx=10)
        tk.Button(line, text="多选邮件" if choose_folder else "选择位置", command=choose,
                  font=(ui_font, 12), bg=bg, fg=ink, activebackground="#EFE9E3",
                  activeforeground=ink, relief="flat", bd=0,
                  padx=16, pady=8, cursor="hand2").pack(side="right")
        if choose_folder:
            tk.Button(line, text="扫描文件夹", command=choose_folder, font=(ui_font, 12), bg=bg, fg=ink,
                      activebackground="#EFE9E3", relief="flat", bd=0, padx=16, pady=8,
                      cursor="hand2").pack(side="right", padx=(0, 8))

    def choose_input():
        paths = filedialog.askopenfilenames(
            title="选择一封或多封 MSG / EML 邮件（可按 Command/Shift 多选）")
        if paths:
            valid = [Path(path) for path in paths if Path(path).suffix.lower() in {".msg", ".eml"}]
            ignored = len(paths) - len(valid)
            if not valid:
                messagebox.showwarning("未选择邮件", "请选择扩展名为 .msg 或 .eml 的邮件文件。")
                return
            selected_sources[:] = valid
            input_var.set(str(selected_sources[0]) if len(valid) == 1 else f"已选择 {len(valid)} 封邮件")
            if not output_var.get().strip():
                output_var.set(str(selected_sources[0].parent / "邮件转换结果"))
            note = f"；已忽略 {ignored} 个其他文件" if ignored else ""
            status_var.set(f"已选择 {len(valid)} 封 MSG / EML 邮件{note}，点击“开始转换”即可批量处理")

    def choose_input_folder():
        path = filedialog.askdirectory(title="选择包含 MSG / EML 的文件夹（自动扫描子文件夹）")
        if path:
            selected_sources[:] = [Path(path)]
            input_var.set(path)
            if not output_var.get().strip():
                output_var.set(str(Path(path) / "邮件转换结果"))
            count = len(collect_emails(Path(path)))
            status_var.set(f"文件夹中识别到 {count} 封 MSG / EML 邮件")

    def choose_output():
        path = filedialog.askdirectory(title="选择输出文件夹")
        if path:
            output_var.set(path)
            save_output_setting(path)

    row("邮件来源", input_var, choose_input, choose_input_folder)
    row("保存位置", output_var, choose_output)
    progress = ttk.Progressbar(root, mode="determinate", style="Claude.Horizontal.TProgressbar")
    progress.pack(fill="x", padx=48, pady=(26, 12))
    tk.Label(root, textvariable=status_var, font=(ui_font, 12), fg=aux, bg=bg,
             wraplength=800, justify="left").pack(anchor="w", padx=48)

    def set_progress(i, n, filename):
        # 后台线程只写入队列，不直接调用任何 Tk 方法。
        ui_events.put(("progress", i, n, filename))

    def finish(results, error, output):
        """仅由 Tk 主线程调用，恢复按钮并显示结果。"""
        button.configure(state="normal", text="开始转换")
        root.update_idletasks()
        if error:
            status_var.set("转换失败，可以重新选择邮件后再次转换")
            messagebox.showerror("转换失败", error[-1500:])
            return
        results = results or []
        duplicates = sum(r.duplicate for r in results)
        ok = sum(not r.error and not r.duplicate for r in results)
        failures = sum(bool(r.error) for r in results)
        attachments = sum(r.attachment_count for r in results)
        progress["value"] = len(results)
        status_var.set(f"完成：新转换 {ok} 封，重复跳过 {duplicates} 封，失败 {failures} 封；可继续转换")
        messagebox.showinfo("转换完成", f"新转换 {ok} 封邮件\n重复识别并跳过 {duplicates} 封\n提取附件 {attachments} 个\n失败 {failures} 封\n\n文件保存在：\n{output}\n\n可继续选择邮件再次转换。")

    def poll_ui_events():
        """由主线程定时消费后台消息，避免 macOS Tk 跨线程锁死。"""
        try:
            while True:
                event = ui_events.get_nowait()
                if event[0] == "progress":
                    _, i, n, filename = event
                    progress["maximum"] = max(n, 1)
                    progress["value"] = i - 1
                    status_var.set(f"正在处理 {i}/{n}：{filename}")
                elif event[0] == "done":
                    _, results, error, output = event
                    finish(results, error, output)
        except queue.Empty:
            pass
        root.after(80, poll_ui_events)

    def start():
        source = list(selected_sources) if selected_sources else Path(input_var.get()).expanduser()
        output = Path(output_var.get()).expanduser()
        if isinstance(source, Path) and not source.exists():
            messagebox.showwarning("请选择邮件", "请选择有效的 MSG、EML 文件或文件夹。")
            return
        files = collect_emails(source)
        if not files:
            messagebox.showinfo("没有邮件", "所选位置没有找到 .msg 或 .eml 文件。")
            return
        save_output_setting(str(output))
        button.configure(state="disabled", text="正在转换…")
        root.update_idletasks()

        def work():
            results, error = None, ""
            try:
                results = convert_batch(source, output, True, set_progress)
            except Exception:
                error = traceback.format_exc()
            finally:
                ui_events.put(("done", results, error, output))
        threading.Thread(target=work, daemon=True).start()

    button = tk.Button(root, text="开始转换", command=start, font=(ui_font, 14, "bold"),
                       bg=accent, fg="white", activebackground="#C86849", activeforeground="white",
                       relief="flat", bd=0, padx=42, pady=12, cursor="hand2")
    button.pack(pady=26)
    root.after(80, poll_ui_events)
    tk.Label(root, text="所有邮件仅在本机处理，不会上传或修改原文件",
             font=(ui_font, 10), fg=aux, bg=bg).pack(side="bottom", pady=18)
    root.mainloop()


def main():
    parser = argparse.ArgumentParser(description="将 MSG/EML 邮件转换为 PDF 并提取附件")
    parser.add_argument("input", nargs="?", help="MSG、EML 文件或文件夹；不提供时打开界面")
    parser.add_argument("-o", "--output", help="输出文件夹")
    parser.add_argument("--no-recursive", action="store_true", help="不扫描子文件夹")
    args = parser.parse_args()
    if args.input:
        raise SystemExit(cli(args))
    gui()


if __name__ == "__main__":
    main()
