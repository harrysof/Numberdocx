#!/usr/bin/env python3
"""
Simple Word Page Stamper
========================
Adds plain text or incrementing numbers to exact rendered pages in a .docx file.

This uses Microsoft Word through COM automation because a .docx file does not
store fixed pages by itself. Word calculates pages after layout.
"""

import os
import re
import shutil
import subprocess
import sys
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk


BG = "#f4f6f8"
PANEL = "#ffffff"
INK = "#1f2937"
MUTED = "#64748b"
LINE = "#d6dde6"
PRIMARY = "#2563eb"
DANGER = "#dc2626"
SUCCESS = "#16a34a"
ENTRY = "#ffffff"

FONT_TITLE = ("Segoe UI", 16, "bold")
FONT_HEAD = ("Segoe UI", 11, "bold")
FONT_BODY = ("Segoe UI", 10)
FONT_SMALL = ("Segoe UI", 9)

TOOL_MARK = "SimplePageStamper"


def ensure_win32com():
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        answer = messagebox.askyesno(
            "Missing dependency",
            "This tool needs pywin32 so Python can control Microsoft Word.\n\n"
            "Install it now?",
        )
        if not answer:
            return False
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "pywin32"])
            import win32com.client  # noqa: F401
            return True
        except Exception as exc:
            messagebox.showerror("Install failed", str(exc))
            return False


def word_color_from_hex(hex_color):
    value = hex_color.strip().lstrip("#")
    if len(value) != 6:
        raise ValueError("Color must be a 6-digit hex value like 000000.")
    red = int(value[0:2], 16)
    green = int(value[2:4], 16)
    blue = int(value[4:6], 16)
    return red + (green * 256) + (blue * 65536)


def int_to_roman(number):
    if number < 1 or number > 3999:
        raise ValueError("Roman numerals support numbers from 1 to 3999.")
    values = [
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ]
    result = []
    remaining = number
    for value, symbol in values:
        count, remaining = divmod(remaining, value)
        result.append(symbol * count)
    return "".join(result)


def int_to_letters(number):
    if number < 1:
        raise ValueError("Letter numbering starts at 1.")
    result = []
    remaining = number
    while remaining:
        remaining -= 1
        result.append(chr(ord("A") + (remaining % 26)))
        remaining //= 26
    return "".join(reversed(result))


def format_counter(number, number_format):
    if number_format == "roman_upper":
        return int_to_roman(number)
    if number_format == "roman_lower":
        return int_to_roman(number).lower()
    if number_format == "letters_upper":
        return int_to_letters(number)
    if number_format == "letters_lower":
        return int_to_letters(number).lower()
    return str(number)


def parse_page_list(text):
    pages = set()
    cleaned = text.strip()
    if not cleaned:
        return pages

    parts = [part for part in re.split(r"[,\s]+", cleaned) if part]
    for part in parts:
        if "-" in part:
            start_text, end_text = part.split("-", 1)
            if not start_text.isdigit() or not end_text.isdigit():
                raise ValueError(f"Invalid page range: {part}")
            start = int(start_text)
            end = int(end_text)
            if start < 1 or end < 1 or start > end:
                raise ValueError(f"Invalid page range: {part}")
            pages.update(range(start, end + 1))
        else:
            if not part.isdigit():
                raise ValueError(f"Invalid page number: {part}")
            page = int(part)
            if page < 1:
                raise ValueError("Page numbers must be 1 or higher.")
            pages.add(page)
    return pages


def open_word_doc(path, visible=False):
    import win32com.client

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = visible
    doc = word.Documents.Open(os.path.abspath(path))
    doc.Repaginate()
    return word, doc


def make_backup(path):
    folder = os.path.dirname(os.path.abspath(path))
    stem, ext = os.path.splitext(os.path.basename(path))
    backup_path = os.path.join(folder, f"{stem}_stamper_backup{ext}")
    if os.path.exists(backup_path):
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(folder, f"{stem}_stamper_backup_{stamp}{ext}")
    shutil.copy2(path, backup_path)
    return backup_path


def page_count(doc):
    # wdStatisticPages = 2
    return int(doc.ComputeStatistics(2))


def get_page_anchor(doc, page_number):
    # wdGoToPage = 1, wdGoToAbsolute = 1
    return doc.GoTo(What=1, Which=1, Count=int(page_number))


def remove_tool_marks(doc):
    removed = 0
    for index in range(doc.Shapes.Count, 0, -1):
        shape = doc.Shapes.Item(index)
        try:
            if str(shape.AlternativeText).startswith(TOOL_MARK) or shape.Name.startswith(TOOL_MARK):
                shape.Delete()
                removed += 1
        except Exception:
            continue
    return removed


def tool_shape_page(shape):
    try:
        alt_text = str(shape.AlternativeText)
        if alt_text.startswith(f"{TOOL_MARK}|page="):
            return int(alt_text.split("=", 1)[1])
    except Exception:
        pass

    try:
        match = re.match(rf"^{re.escape(TOOL_MARK)}_(\d+)", str(shape.Name))
        if match:
            return int(match.group(1))
    except Exception:
        pass

    return None


def remove_tool_marks_on_pages(doc, pages):
    page_set = set(pages)
    removed = 0
    for index in range(doc.Shapes.Count, 0, -1):
        shape = doc.Shapes.Item(index)
        try:
            if tool_shape_page(shape) in page_set:
                shape.Delete()
                removed += 1
        except Exception:
            continue
    return removed


def add_page_stamp(doc, page_number, text, options):
    anchor = get_page_anchor(doc, page_number)
    setup = doc.PageSetup

    width = float(options["box_width"])
    height = float(options["box_height"])
    page_width = float(setup.PageWidth)
    page_height = float(setup.PageHeight)

    alignment = options["alignment"]
    if alignment == "left":
        left = float(setup.LeftMargin)
    elif alignment == "right":
        left = page_width - float(setup.RightMargin) - width
    else:
        left = (page_width - width) / 2

    location = options["location"]
    offset = float(options["offset"])
    if location == "top":
        top = max(5.0, float(setup.TopMargin) - height - offset)
    else:
        top = min(page_height - height - 5.0, page_height - float(setup.BottomMargin) + offset)

    # msoTextOrientationHorizontal = 1
    shape = doc.Shapes.AddTextbox(1, left, top, width, height, anchor)
    shape.Name = f"{TOOL_MARK}_{page_number}"
    shape.AlternativeText = f"{TOOL_MARK}|page={page_number}"

    # wdRelativeHorizontalPositionPage = 1, wdRelativeVerticalPositionPage = 1
    shape.RelativeHorizontalPosition = 1
    shape.RelativeVerticalPosition = 1
    shape.Left = left
    shape.Top = top

    # wdWrapNone = 3
    shape.WrapFormat.Type = 3
    shape.Line.Visible = False
    shape.Fill.Visible = False

    text_range = shape.TextFrame.TextRange
    text_range.Text = str(text)
    text_range.Font.Name = options["font_name"]
    text_range.Font.Size = float(options["font_size"])
    text_range.Font.Bold = -1 if options["bold"] else 0
    text_range.Font.Italic = -1 if options["italic"] else 0
    text_range.Font.Color = word_color_from_hex(options["color"])

    # Paragraph alignment: 0 left, 1 center, 2 right.
    text_range.ParagraphFormat.Alignment = {"left": 0, "center": 1, "right": 2}[alignment]
    shape.TextFrame.MarginLeft = 0
    shape.TextFrame.MarginRight = 0
    shape.TextFrame.MarginTop = 0
    shape.TextFrame.MarginBottom = 0
    return shape


class SimplePageStamper(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Simple Word Page Stamper")
        self.configure(bg=BG)
        self.minsize(760, 640)
        self.resizable(True, True)

        self.doc_path = None
        self._build_ui()
        self._center(760, 680)

    def _center(self, width, height):
        x = (self.winfo_screenwidth() - width) // 2
        y = (self.winfo_screenheight() - height) // 2
        self.geometry(f"{width}x{height}+{x}+{y}")

    def _build_ui(self):
        header = tk.Frame(self, bg=PANEL, padx=22, pady=16)
        header.pack(fill="x")
        tk.Label(header, text="Simple Word Page Stamper", bg=PANEL, fg=INK, font=FONT_TITLE).pack(anchor="w")
        tk.Label(
            header,
            text="Add incrementing numbers to a page range, or put one exact value on one page.",
            bg=PANEL,
            fg=MUTED,
            font=FONT_BODY,
        ).pack(anchor="w", pady=(4, 0))

        file_row = tk.Frame(self, bg=BG, padx=22, pady=14)
        file_row.pack(fill="x")
        self._button(file_row, "Open .docx", self._open_file, PRIMARY).pack(side="left")
        self.file_label = tk.Label(file_row, text="No document selected", bg=BG, fg=MUTED, font=FONT_BODY)
        self.file_label.pack(side="left", padx=12)
        self.var_backup = tk.BooleanVar(value=True)
        tk.Checkbutton(
            file_row,
            text="Create backup before saving",
            variable=self.var_backup,
            bg=BG,
            fg=INK,
            font=FONT_SMALL,
        ).pack(side="right")

        body = tk.Frame(self, bg=BG, padx=22)
        body.pack(fill="both", expand=True)

        self._build_shared_settings(body)
        self._build_range_panel(body)
        self._build_single_panel(body)

        footer = tk.Frame(self, bg=PANEL, padx=22, pady=12)
        footer.pack(fill="x", pady=(10, 0))
        self._button(footer, "Remove tool stamps", self._remove_stamps, DANGER).pack(side="left")
        self.status = tk.Label(footer, text="", bg=PANEL, fg=SUCCESS, font=FONT_SMALL)
        self.status.pack(side="right")

    def _build_shared_settings(self, parent):
        panel = self._panel(parent, "Shared placement and style")

        row = self._row(panel)
        self.var_location = tk.StringVar(value="bottom")
        self._label(row, "Place at").pack(side="left")
        for label, value in [("Top", "top"), ("Bottom", "bottom")]:
            self._radio(row, label, self.var_location, value).pack(side="left", padx=(10, 0))

        self.var_alignment = tk.StringVar(value="center")
        self._label(row, "   Align").pack(side="left", padx=(18, 0))
        for label, value in [("Left", "left"), ("Center", "center"), ("Right", "right")]:
            self._radio(row, label, self.var_alignment, value).pack(side="left", padx=(10, 0))

        row = self._row(panel)
        self.var_font = tk.StringVar(value="Times New Roman")
        self._label(row, "Font").pack(side="left")
        ttk.Combobox(
            row,
            textvariable=self.var_font,
            values=["Times New Roman", "Arial", "Calibri", "Georgia", "Garamond", "Cambria", "Courier New"],
            width=18,
            font=FONT_BODY,
        ).pack(side="left", padx=8)

        self.var_font_size = tk.DoubleVar(value=12)
        self._label(row, "Size").pack(side="left", padx=(14, 0))
        tk.Spinbox(row, from_=6, to=72, increment=0.5, textvariable=self.var_font_size, width=6).pack(side="left", padx=8)

        self.var_color = tk.StringVar(value="000000")
        self._label(row, "Color").pack(side="left", padx=(14, 0))
        tk.Entry(row, textvariable=self.var_color, width=9, bg=ENTRY, fg=INK, relief="solid", bd=1).pack(side="left", padx=8)

        self.var_bold = tk.BooleanVar(value=False)
        self.var_italic = tk.BooleanVar(value=False)
        tk.Checkbutton(row, text="Bold", variable=self.var_bold, bg=PANEL, fg=INK, font=FONT_BODY).pack(side="left", padx=(10, 0))
        tk.Checkbutton(row, text="Italic", variable=self.var_italic, bg=PANEL, fg=INK, font=FONT_BODY).pack(side="left", padx=(8, 0))

        row = self._row(panel)
        self.var_offset = tk.DoubleVar(value=8)
        self.var_box_width = tk.DoubleVar(value=120)
        self.var_box_height = tk.DoubleVar(value=24)
        self._label(row, "Vertical offset").pack(side="left")
        tk.Spinbox(row, from_=-100, to=100, increment=1, textvariable=self.var_offset, width=7).pack(side="left", padx=8)
        self._label(row, "Box width").pack(side="left", padx=(14, 0))
        tk.Spinbox(row, from_=30, to=400, increment=5, textvariable=self.var_box_width, width=7).pack(side="left", padx=8)
        self._label(row, "Box height").pack(side="left", padx=(14, 0))
        tk.Spinbox(row, from_=10, to=100, increment=2, textvariable=self.var_box_height, width=7).pack(side="left", padx=8)

        row = self._row(panel)
        self.var_overwrite = tk.BooleanVar(value=True)
        tk.Checkbutton(
            row,
            text="Overwrite existing stamps on affected pages",
            variable=self.var_overwrite,
            bg=PANEL,
            fg=INK,
            font=FONT_BODY,
        ).pack(side="left")

    def _build_range_panel(self, parent):
        panel = self._panel(parent, "Increment numbers across a page range")

        row = self._row(panel)
        self.var_from_page = tk.IntVar(value=1)
        self.var_to_page = tk.IntVar(value=1)
        self.var_first_number = tk.IntVar(value=1)
        self._label(row, "From page").pack(side="left")
        tk.Spinbox(row, from_=1, to=9999, textvariable=self.var_from_page, width=7).pack(side="left", padx=8)
        self._label(row, "To page").pack(side="left", padx=(12, 0))
        tk.Spinbox(row, from_=1, to=9999, textvariable=self.var_to_page, width=7).pack(side="left", padx=8)
        self._label(row, "Start with").pack(side="left", padx=(12, 0))
        tk.Spinbox(row, from_=-9999, to=9999, textvariable=self.var_first_number, width=8).pack(side="left", padx=8)

        row = self._row(panel)
        self.var_number_format = tk.StringVar(value="decimal")
        self._label(row, "Format").pack(side="left")
        ttk.Combobox(
            row,
            textvariable=self.var_number_format,
            values=[
                "decimal",
                "roman_upper",
                "roman_lower",
                "letters_upper",
                "letters_lower",
            ],
            state="readonly",
            width=14,
            font=FONT_BODY,
        ).pack(side="left", padx=8)

        row = self._row(panel)
        self.var_prefix = tk.StringVar(value="")
        self.var_suffix = tk.StringVar(value="")
        self._label(row, "Prefix").pack(side="left")
        tk.Entry(row, textvariable=self.var_prefix, width=16, bg=ENTRY, fg=INK, relief="solid", bd=1).pack(side="left", padx=8)
        self._label(row, "Suffix").pack(side="left", padx=(12, 0))
        tk.Entry(row, textvariable=self.var_suffix, width=16, bg=ENTRY, fg=INK, relief="solid", bd=1).pack(side="left", padx=8)

        row = self._row(panel)
        self.var_hidden_pages = tk.StringVar(value="")
        self._label(row, "Hide pages").pack(side="left")
        tk.Entry(row, textvariable=self.var_hidden_pages, width=24, bg=ENTRY, fg=INK, relief="solid", bd=1).pack(side="left", padx=8)
        tk.Label(
            row,
            text="Example: 3, 5-6. Hidden pages still count.",
            bg=PANEL,
            fg=MUTED,
            font=FONT_SMALL,
        ).pack(side="left", padx=(4, 0))

        row = self._row(panel)
        self._button(row, "Apply range numbering", self._apply_range, PRIMARY).pack(side="left")

    def _build_single_panel(self, parent):
        panel = self._panel(parent, "Put one number or character on one page")

        row = self._row(panel)
        self.var_single_page = tk.IntVar(value=1)
        self.var_single_text = tk.StringVar(value="")
        self._label(row, "Page").pack(side="left")
        tk.Spinbox(row, from_=1, to=9999, textvariable=self.var_single_page, width=7).pack(side="left", padx=8)
        self._label(row, "Text").pack(side="left", padx=(12, 0))
        tk.Entry(row, textvariable=self.var_single_text, width=28, bg=ENTRY, fg=INK, relief="solid", bd=1).pack(side="left", padx=8)

        row = self._row(panel)
        self._button(row, "Apply to this page only", self._apply_single, PRIMARY).pack(side="left")

    def _panel(self, parent, title):
        frame = tk.Frame(parent, bg=PANEL, bd=1, relief="solid", highlightbackground=LINE, highlightcolor=LINE)
        frame.pack(fill="x", pady=(0, 12))
        tk.Label(frame, text=title, bg=PANEL, fg=INK, font=FONT_HEAD).pack(anchor="w", padx=14, pady=(12, 2))
        return frame

    def _row(self, parent):
        frame = tk.Frame(parent, bg=PANEL)
        frame.pack(fill="x", padx=14, pady=8)
        return frame

    def _label(self, parent, text):
        return tk.Label(parent, text=text, bg=PANEL, fg=INK, font=FONT_BODY)

    def _radio(self, parent, text, variable, value):
        return tk.Radiobutton(parent, text=text, variable=variable, value=value, bg=PANEL, fg=INK, font=FONT_BODY)

    def _button(self, parent, text, command, color):
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg=color,
            fg="white",
            activebackground=color,
            activeforeground="white",
            font=FONT_BODY,
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2",
        )

    def _open_file(self):
        path = filedialog.askopenfilename(
            title="Open Word document",
            filetypes=[("Word Documents", "*.docx;*.docm"), ("All files", "*.*")],
        )
        if not path:
            return
        self.doc_path = path
        self.file_label.configure(text=os.path.basename(path), fg=INK)
        self.status.configure(text="Document selected.")

    def _require_path(self):
        if not self.doc_path:
            messagebox.showwarning("No document", "Open a Word document first.")
            return False
        if not os.path.exists(self.doc_path):
            messagebox.showerror("Missing file", "The selected document no longer exists.")
            return False
        return True

    def _stamp_options(self):
        return {
            "location": self.var_location.get(),
            "alignment": self.var_alignment.get(),
            "font_name": self.var_font.get(),
            "font_size": self.var_font_size.get(),
            "color": self.var_color.get(),
            "bold": self.var_bold.get(),
            "italic": self.var_italic.get(),
            "offset": self.var_offset.get(),
            "box_width": self.var_box_width.get(),
            "box_height": self.var_box_height.get(),
        }

    def _with_document(self, action):
        if not self._require_path() or not ensure_win32com():
            return

        word = None
        doc = None
        try:
            backup_path = make_backup(self.doc_path) if self.var_backup.get() else None
            word, doc = open_word_doc(self.doc_path, visible=False)
            result = action(doc)
            doc.Save()
            if backup_path:
                result = f"{result}\n\nBackup created:\n{backup_path}"
            self.status.configure(text=result, fg=SUCCESS)
            messagebox.showinfo("Done", result)
        except Exception as exc:
            messagebox.showerror("Error", str(exc))
        finally:
            if doc is not None:
                doc.Close(SaveChanges=False)
            if word is not None:
                word.Quit()

    def _validate_page_range(self, doc, first_page, last_page):
        total = page_count(doc)
        if first_page < 1 or last_page < 1:
            raise ValueError("Page numbers must be 1 or higher.")
        if first_page > last_page:
            raise ValueError("From page must be less than or equal to To page.")
        if last_page > total:
            raise ValueError(f"This document has {total} page(s), so page {last_page} does not exist.")
        return total

    def _apply_range(self):
        first_page = int(self.var_from_page.get())
        last_page = int(self.var_to_page.get())
        first_number = int(self.var_first_number.get())
        number_format = self.var_number_format.get()
        hidden_pages = parse_page_list(self.var_hidden_pages.get())
        prefix = self.var_prefix.get()
        suffix = self.var_suffix.get()
        options = self._stamp_options()

        def action(doc):
            self._validate_page_range(doc, first_page, last_page)
            outside_range = [page for page in hidden_pages if page < first_page or page > last_page]
            if outside_range:
                raise ValueError("Hidden pages must be inside the selected range.")
            affected_pages = range(first_page, last_page + 1)
            removed = remove_tool_marks_on_pages(doc, affected_pages) if self.var_overwrite.get() else 0
            for page in range(first_page, last_page + 1):
                number = first_number + (page - first_page)
                if page in hidden_pages:
                    continue
                formatted = format_counter(number, number_format)
                add_page_stamp(doc, page, f"{prefix}{formatted}{suffix}", options)
            hidden_count = len(hidden_pages)
            detail = f"Added numbers to pages {first_page}-{last_page}."
            if hidden_count:
                detail += f" Hidden pages: {hidden_count}."
            if removed:
                detail += f" Replaced {removed} old stamp(s)."
            return detail

        self._with_document(action)

    def _apply_single(self):
        page = int(self.var_single_page.get())
        text = self.var_single_text.get()
        if text == "":
            messagebox.showwarning("No text", "Enter the number, letter, or character to place on the page.")
            return
        options = self._stamp_options()

        def action(doc):
            self._validate_page_range(doc, page, page)
            removed = remove_tool_marks_on_pages(doc, {page}) if self.var_overwrite.get() else 0
            add_page_stamp(doc, page, text, options)
            detail = f"Added '{text}' to page {page}."
            if removed:
                detail += f" Replaced {removed} old stamp(s)."
            return detail

        self._with_document(action)

    def _remove_stamps(self):
        def action(doc):
            removed = remove_tool_marks(doc)
            return f"Removed {removed} stamp(s) created by this tool."

        self._with_document(action)


if __name__ == "__main__":
    app = SimplePageStamper()
    app.mainloop()
