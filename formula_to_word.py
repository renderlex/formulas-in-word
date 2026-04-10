"""
Формули → Word  /  Formulas → Word
Конвеєр: LaTeX → MathML → OMML → Word (.docx)
Pipeline: LaTeX → MathML → OMML → Word (.docx)
"""
from __future__ import annotations

import ctypes
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from io import BytesIO

os.environ["NO_ALBUMENTATIONS_UPDATE"] = "1"
os.environ["QT_LOGGING_RULES"] = "*.debug=false;*.warning=false"
import warnings
warnings.filterwarnings("ignore", category=UserWarning)

# ── Глобальні (ледачий імпорт) ──────────────
PILImage = None
ImageTk = None
plt = None
FigureCanvasAgg = None
latex2mathml_convert = None
etree = None
DocxDocument = None


# ═══════════════════════════════════════════════
#  Локалізація / Localization
# ═══════════════════════════════════════════════

STRINGS = {
    "ua": {
        "title": "Формули \u2192 Word",
        "loading": "Завантаження...",
        "tab_ocr": "  \U0001F4F7 Розпізнати з фото  ",
        "tab_manual": "  \u2328 Ввести LaTeX  ",
        "btn_open": "\U0001F4C2 Відкрити фото",
        "btn_paste_img": "\U0001F4CB Вставити з буфера",
        "btn_recognize": "\U0001F50D Розпізнати",
        "btn_reset_crop": "\u2702 Скинути виділення",
        "hint_crop": "  Виділіть ОДНУ формулу мишкою, потім \u00ABРозпізнати\u00BB",
        "lf_photo": "Фото (виділіть одну формулу)",
        "lf_latex_ocr": "LaTeX (відредагуйте якщо OCR помилився)",
        "btn_preview": "\U0001F441 Перевірити",
        "btn_add": "\u2795 До списку",
        "btn_save": "\U0001F4BE Зберегти у Word",
        "btn_copy": "\U0001F4CB Копіювати формулу",
        "btn_save_one": "\U0001F4BE Зберегти 1 у Word",
        "lf_preview": "Прев\u02BCю (так формула виглядатиме)",
        "lf_preview_short": "Прев\u02BCю",
        "hint_latex": "Введіть формулу LaTeX. Приклади:",
        "lf_formula_list": "Список формул (додайте кілька, потім збережіть усі)",
        "btn_remove": "\u274C Видалити обрану",
        "btn_clear": "\U0001F5D1 Очистити",
        "btn_save_all": "\U0001F4BE Зберегти ВСІ у Word",
        "ready": "Готово \u2714",
        "photo_loaded": "Фото: {name}",
        "area_selected": "Область виділено \u2714 \u2014 натисніть \u00ABРозпізнати\u00BB",
        "recognizing": "Розпізнаю...",
        "recognized": "Розпізнано \u2714 \u2014 перевірте результат та натисніть \u00ABПеревірити\u00BB",
        "preview_ok": "Прев\u02BCю оновлено \u2714 \u2014 формула коректна",
        "added": "Додано формулу #{n} до списку",
        "list_cleared": "Список очищено",
        "list_count": "Формул у списку: {n}",
        "saving": "Збереження...",
        "saved": "Збережено: {name} \u2714",
        "copied": "Формулу скопійовано у буфер обміну \u2714",
        "pasted": "Зображення вставлено з буфера \u2714",
        "err_no_photo": "Спочатку відкрийте фото.",
        "err_ocr_loading": "Модель OCR ще завантажується...",
        "err_no_formula": "Немає формули.",
        "err_enter_formula": "Введіть формулу.",
        "err_invalid_latex": "Невалідний LaTeX",
        "err_error": "Помилка: {err}",
        "err_ocr": "Помилка OCR: {err}",
        "err_preview": "Помилка прев\u02BCю: {err}",
        "err_save": "Помилка збереження",
        "err_copy": "Помилка копіювання: {err}",
        "err_clipboard": "Не вдалося відкрити буфер обміну",
        "err_no_xslt_copy": "XSLT не завантажено \u2014 встановіть MS Office",
        "err_no_clipboard_img": "Немає зображення у буфері обміну.",
        "err_xslt_not_found": "\u26A0 MML2OMML.XSL не знайдено \u2014 встановіть MS Office",
        "err_ocr_load": "OCR не завантажено: {err}",
        "err_load": "Помилка завантаження: {err}",
        "err_xslt": "Помилка XSLT: {err}",
        "dlg_attention": "Увага",
        "dlg_error": "Помилка",
        "dlg_done": "Готово",
        "dlg_ocr_inaccurate": "OCR \u2014 неточний результат",
        "dlg_need_xsl": "Потрібен XSL",
        "dlg_save_word": "Зберегти Word",
        "dlg_open_photo": "Оберіть фото з формулою",
        "dlg_no_area": "Область не виділено.\nOCR найкраще працює з ОДНІЄЮ формулою.\n\nРозпізнати все зображення?",
        "dlg_ocr_bad": "Розпізнана формула може бути некоректною:\n{err}\n\nВідредагуйте LaTeX вручну та натисніть \u00ABПеревірити\u00BB.",
        "dlg_saved": "Файл збережено:\n{path}\n\nФормул: {n}",
        "dlg_some_invalid": "Деякі формули невалідні (будуть пропущені):\n{errors}\n\nЗберегти {n} валідних?",
        "dlg_none_valid": "Жодна формула не пройшла валідацію:\n{errors}",
        "dlg_list_empty": "Список порожній \u2014 додайте формули.",
        "dlg_need_xsl_msg": "Файл MML2OMML.XSL не знайдено.\nВін постачається з Microsoft Office.\n\nВкажіть його розташування.",
        "filter_images": "Зображення",
        "filter_all": "Всі",
        "filter_word": "Word",
        "filter_xsl": "XSL",
        "splash_title": "Формули \u2192 Word",
        "splash_1": "Pillow\u2026", "splash_1d": "обробка зображень",
        "splash_2": "lxml + python-docx\u2026", "splash_2d": "Word-документи",
        "splash_3": "matplotlib\u2026", "splash_3d": "прев\u02BCю формул",
        "splash_4": "latex2mathml + XSLT\u2026", "splash_4d": "конвертер",
        "splash_5": "pix2tex OCR\u2026", "splash_5d": "модель розпізнавання (може зайняти ~30с)",
        "lang_switch": "EN \U0001F310",
    },
    "en": {
        "title": "Formulas \u2192 Word",
        "loading": "Loading...",
        "tab_ocr": "  \U0001F4F7 Recognize from photo  ",
        "tab_manual": "  \u2328 Enter LaTeX  ",
        "btn_open": "\U0001F4C2 Open photo",
        "btn_paste_img": "\U0001F4CB Paste from clipboard",
        "btn_recognize": "\U0001F50D Recognize",
        "btn_reset_crop": "\u2702 Reset selection",
        "hint_crop": "  Select ONE formula with mouse, then click \u00ABRecognize\u00BB",
        "lf_photo": "Photo (select one formula)",
        "lf_latex_ocr": "LaTeX (edit if OCR made mistakes)",
        "btn_preview": "\U0001F441 Preview",
        "btn_add": "\u2795 Add to list",
        "btn_save": "\U0001F4BE Save to Word",
        "btn_copy": "\U0001F4CB Copy formula",
        "btn_save_one": "\U0001F4BE Save 1 to Word",
        "lf_preview": "Preview (formula will look like this)",
        "lf_preview_short": "Preview",
        "hint_latex": "Enter LaTeX formula. Examples:",
        "lf_formula_list": "Formula list (add several, then save all)",
        "btn_remove": "\u274C Remove selected",
        "btn_clear": "\U0001F5D1 Clear",
        "btn_save_all": "\U0001F4BE Save ALL to Word",
        "ready": "Ready \u2714",
        "photo_loaded": "Photo: {name}",
        "area_selected": "Area selected \u2714 \u2014 click \u00ABRecognize\u00BB",
        "recognizing": "Recognizing\u2026",
        "recognized": "Recognized \u2714 \u2014 check result and click \u00ABPreview\u00BB",
        "preview_ok": "Preview updated \u2714 \u2014 formula is correct",
        "added": "Added formula #{n} to list",
        "list_cleared": "List cleared",
        "list_count": "Formulas in list: {n}",
        "saving": "Saving\u2026",
        "saved": "Saved: {name} \u2714",
        "copied": "Formula copied to clipboard \u2714",
        "pasted": "Image pasted from clipboard \u2714",
        "err_no_photo": "Open a photo first.",
        "err_ocr_loading": "OCR model is still loading\u2026",
        "err_no_formula": "No formula.",
        "err_enter_formula": "Enter a formula.",
        "err_invalid_latex": "Invalid LaTeX",
        "err_error": "Error: {err}",
        "err_ocr": "OCR error: {err}",
        "err_preview": "Preview error: {err}",
        "err_save": "Save error",
        "err_copy": "Copy error: {err}",
        "err_clipboard": "Could not open clipboard",
        "err_no_xslt_copy": "XSLT not loaded \u2014 install MS Office",
        "err_no_clipboard_img": "No image in clipboard.",
        "err_xslt_not_found": "\u26A0 MML2OMML.XSL not found \u2014 install MS Office",
        "err_ocr_load": "OCR not loaded: {err}",
        "err_load": "Loading error: {err}",
        "err_xslt": "XSLT error: {err}",
        "dlg_attention": "Attention",
        "dlg_error": "Error",
        "dlg_done": "Done",
        "dlg_ocr_inaccurate": "OCR \u2014 inaccurate result",
        "dlg_need_xsl": "XSL needed",
        "dlg_save_word": "Save Word",
        "dlg_open_photo": "Choose a photo with formula",
        "dlg_no_area": "Area not selected.\nOCR works best with ONE formula.\n\nRecognize entire image?",
        "dlg_ocr_bad": "Recognized formula may be incorrect:\n{err}\n\nEdit LaTeX manually and click \u00ABPreview\u00BB.",
        "dlg_saved": "File saved:\n{path}\n\nFormulas: {n}",
        "dlg_some_invalid": "Some formulas are invalid (will be skipped):\n{errors}\n\nSave {n} valid?",
        "dlg_none_valid": "No formula passed validation:\n{errors}",
        "dlg_list_empty": "List is empty \u2014 add formulas.",
        "dlg_need_xsl_msg": "MML2OMML.XSL file not found.\nIt comes with Microsoft Office.\n\nSpecify its location.",
        "filter_images": "Images",
        "filter_all": "All",
        "filter_word": "Word",
        "filter_xsl": "XSL",
        "splash_title": "Formulas \u2192 Word",
        "splash_1": "Pillow\u2026", "splash_1d": "image processing",
        "splash_2": "lxml + python-docx\u2026", "splash_2d": "Word documents",
        "splash_3": "matplotlib\u2026", "splash_3d": "formula preview",
        "splash_4": "latex2mathml + XSLT\u2026", "splash_4d": "converter",
        "splash_5": "pix2tex OCR\u2026", "splash_5d": "recognition model (may take ~30s)",
        "lang_switch": "UA \U0001F310",
    },
}


# ═══════════════════════════════════════════════
#  Конвеєр:  LaTeX → MathML → OMML → Word
# ═══════════════════════════════════════════════

def find_mml2omml_xslt() -> str | None:
    for env in ("ProgramFiles", "ProgramFiles(x86)"):
        base = os.environ.get(env, "")
        if not base:
            continue
        office = os.path.join(base, "Microsoft Office")
        if not os.path.isdir(office):
            continue
        for root, _dirs, files in os.walk(office):
            for f in files:
                if f.upper() == "MML2OMML.XSL":
                    return os.path.join(root, f)
    return None


MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def fix_omml_fonts(omml_root):
    for mr in omml_root.iter(f"{{{MATH_NS}}}r"):
        w_rpr = mr.find(f"{{{WORD_NS}}}rPr")
        if w_rpr is None:
            w_rpr = etree.SubElement(mr, f"{{{WORD_NS}}}rPr")
            mt = mr.find(f"{{{MATH_NS}}}t")
            if mt is not None:
                mr.remove(w_rpr)
                mr.insert(list(mr).index(mt), w_rpr)
        r_fonts = w_rpr.find(f"{{{WORD_NS}}}rFonts")
        if r_fonts is None:
            r_fonts = etree.SubElement(w_rpr, f"{{{WORD_NS}}}rFonts")
        r_fonts.set(f"{{{WORD_NS}}}ascii", "Cambria Math")
        r_fonts.set(f"{{{WORD_NS}}}hAnsi", "Cambria Math")


def latex_to_omml(latex: str, xslt_transform) -> etree._Element:
    s = latex.strip()
    for a, b in [("$$", "$$"), ("$", "$"), ("\\[", "\\]"), ("\\(", "\\)")]:
        if s.startswith(a) and s.endswith(b):
            s = s[len(a):-len(b)].strip()
    mathml_str = latex2mathml_convert(s)
    mathml_tree = etree.fromstring(mathml_str.encode("utf-8"))
    omml_tree = xslt_transform(mathml_tree)
    omml_root = omml_tree.getroot()
    fix_omml_fonts(omml_root)
    return omml_root


def insert_omml_into_paragraph(paragraph, omml_element):
    for child in list(paragraph._element):
        tag = etree.QName(child.tag).localname if isinstance(child.tag, str) else ""
        if tag != "pPr":
            paragraph._element.remove(child)
    paragraph._element.append(omml_element)


def save_formulas_to_word(formulas: list[str], output_path: str, xslt_transform):
    doc = DocxDocument()
    for latex in formulas:
        omml = latex_to_omml(latex, xslt_transform)
        p = doc.add_paragraph()
        insert_omml_into_paragraph(p, omml)
    doc.save(output_path)
    return len(formulas)


# ═══════════════════════════════════════════════
#  Допоміжні утиліти
# ═══════════════════════════════════════════════

def validate_latex(latex: str) -> tuple[bool, str]:
    s = latex.strip()
    if not s:
        return False, "Empty / Порожній рядок"
    for a, b in [("$$", "$$"), ("$", "$"), ("\\[", "\\]"), ("\\(", "\\)")]:
        if s.startswith(a) and s.endswith(b):
            s = s[len(a):-len(b)].strip()
    if len(s) < 2:
        return False, "Too short / Занадто коротка"
    for o, c in [("{", "}"), ("(", ")"), ("[", "]")]:
        if s.count(o) != s.count(c):
            return False, f"{o}{c} ({s.count(o)} vs {s.count(c)})"
    try:
        result = latex2mathml_convert(s)
        if not result or len(result) < 10:
            return False, "MathML empty"
        return True, ""
    except Exception as e:
        return False, str(e)


def render_latex_preview(latex: str, dpi: int = 120):
    s = latex.strip()
    for a, b in [("$$", "$$"), ("$", "$"), ("\\[", "\\]"), ("\\(", "\\)")]:
        if s.startswith(a) and s.endswith(b):
            s = s[len(a):-len(b)].strip()
    fig = plt.figure(figsize=(8, 1.2))
    fig.patch.set_facecolor("white")
    fig.text(0.5, 0.5, f"${s}$", fontsize=18, ha="center", va="center")
    canvas = FigureCanvasAgg(fig)
    canvas.draw()
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight",
                pad_inches=0.15, facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return PILImage.open(buf)


def preprocess_for_ocr(img):
    import numpy as np
    gray = img.convert("L")
    arr = np.array(gray)
    mask = arr < 230
    if mask.any():
        rows = mask.any(axis=1)
        cols = mask.any(axis=0)
        r0, r1 = np.where(rows)[0][[0, -1]]
        c0, c1 = np.where(cols)[0][[0, -1]]
        pad = 20
        r0, r1 = max(0, r0 - pad), min(arr.shape[0], r1 + pad)
        c0, c1 = max(0, c0 - pad), min(arr.shape[1], c1 + pad)
        arr = arr[r0:r1, c0:c1]
    arr = np.clip((arr.astype(float) - 128) * 2.0 + 128, 0, 255).astype(np.uint8)
    thresh = np.mean(arr)
    arr = np.where(arr < thresh, 0, 255).astype(np.uint8)
    result = PILImage.fromarray(arr, mode="L").convert("RGB")
    w, h = result.size
    if w < 200:
        s = 400 / w
        result = result.resize((int(w * s), int(h * s)), PILImage.LANCZOS)
    elif w > 800:
        s = 600 / w
        result = result.resize((int(w * s), int(h * s)), PILImage.LANCZOS)
    return result


def _clipboard_alloc_set(kernel32, user32, fmt, data: bytes):
    GMEM_MOVEABLE = 0x0002
    h = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(data))
    p = kernel32.GlobalLock(h)
    ctypes.memmove(p, data, len(data))
    kernel32.GlobalUnlock(h)
    user32.SetClipboardData(fmt, h)


def _make_cf_html(fragment: str) -> bytes:
    header_tmpl = (
        "Version:0.9\r\n"
        "StartHTML:{:010d}\r\n"
        "EndHTML:{:010d}\r\n"
        "StartFragment:{:010d}\r\n"
        "EndFragment:{:010d}\r\n"
    )
    prefix = "<html><body>\r\n<!--StartFragment-->"
    suffix = "<!--EndFragment-->\r\n</body></html>"
    dummy = header_tmpl.format(0, 0, 0, 0)
    h_len = len(dummy.encode("utf-8"))
    p_b = prefix.encode("utf-8")
    f_b = fragment.encode("utf-8")
    s_b = suffix.encode("utf-8")
    start_html = h_len
    start_frag = h_len + len(p_b)
    end_frag = start_frag + len(f_b)
    end_html = end_frag + len(s_b)
    header = header_tmpl.format(start_html, end_html, start_frag, end_frag)
    return header.encode("utf-8") + p_b + f_b + s_b


# ═══════════════════════════════════════════════
#  GUI-додаток
# ═══════════════════════════════════════════════

class FormulaApp:
    def __init__(self):
        self.root = tk.Tk()
        self._lang = "ua"
        self._i18n: list[tuple] = []  # (widget, key, prop)

        self.root.title(self._t("title"))
        self.root.geometry("950x750")
        self.root.minsize(750, 600)

        self.ocr_model = None
        self.xslt_transform = None
        self.xslt_path = None
        self.current_image = None
        self.formula_list: list[str] = []

        self._crop_rect = None
        self._crop_start = None
        self._crop_end = None
        self._img_offset = (0, 0)
        self._img_scale = 1.0

        self._build_gui()
        self._init_backend()

    # ── i18n ──────────────────────────────────

    def _t(self, key, **kw):
        s = STRINGS[self._lang].get(key, key)
        return s.format(**kw) if kw else s

    def _reg(self, widget, key, prop="text"):
        self._i18n.append((widget, key, prop))
        return widget

    def _switch_lang(self):
        self._lang = "en" if self._lang == "ua" else "ua"
        self.root.title(self._t("title"))
        for widget, key, prop in self._i18n:
            if prop == "tab":
                self.notebook.tab(widget, text=self._t(key))
            else:
                widget.configure(**{prop: self._t(key)})
        self._hint_latex_lbl.configure(text=self._make_hint_text())
        self._update_list_count()

    # ── Побудова GUI ──────────────────────────

    def _build_gui(self):
        # Top bar — language toggle
        top_bar = ttk.Frame(self.root)
        top_bar.pack(fill=tk.X, padx=8, pady=(4, 0))
        self._reg(
            ttk.Button(top_bar, text=self._t("lang_switch"),
                       command=self._switch_lang, width=8),
            "lang_switch"
        ).pack(side=tk.RIGHT)

        # Status bar
        self.status_var = tk.StringVar(value=self._t("loading"))
        ttk.Label(self.root, textvariable=self.status_var,
                  relief=tk.SUNKEN, anchor=tk.W,
                  font=("Segoe UI", 9)).pack(fill=tk.X, side=tk.BOTTOM, padx=8, pady=(0, 4))

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        # Tab 1 — OCR
        self._tab1 = ttk.Frame(self.notebook)
        self.notebook.add(self._tab1, text=self._t("tab_ocr"))
        self._i18n.append((self._tab1, "tab_ocr", "tab"))
        self._build_ocr_tab(self._tab1)

        # Tab 2 — Manual LaTeX
        self._tab2 = ttk.Frame(self.notebook)
        self.notebook.add(self._tab2, text=self._t("tab_manual"))
        self._i18n.append((self._tab2, "tab_manual", "tab"))
        self._build_manual_tab(self._tab2)

    def _build_ocr_tab(self, parent):
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill=tk.X, padx=8, pady=(8, 4))

        self._reg(ttk.Button(btn_frame, text=self._t("btn_open"),
                             command=self._load_image), "btn_open"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(btn_frame, text=self._t("btn_paste_img"),
                             command=self._paste_image), "btn_paste_img"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(btn_frame, text=self._t("btn_recognize"),
                             command=self._do_ocr), "btn_recognize"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(btn_frame, text=self._t("btn_reset_crop"),
                             command=self._reset_crop), "btn_reset_crop"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Label(btn_frame, text=self._t("hint_crop"),
                            font=("Segoe UI", 9), foreground="#0066cc"),
                  "hint_crop").pack(side=tk.LEFT, padx=8)

        # Image area
        lf = self._reg(ttk.LabelFrame(parent, text=self._t("lf_photo")), "lf_photo")
        lf.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        self.img_canvas = tk.Canvas(lf, bg="#f0f0f0", height=180, cursor="crosshair")
        self.img_canvas.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)
        self._canvas_img = None
        self._tk_img = None
        self.img_canvas.bind("<ButtonPress-1>", self._crop_press)
        self.img_canvas.bind("<B1-Motion>", self._crop_drag)
        self.img_canvas.bind("<ButtonRelease-1>", self._crop_release)

        # LaTeX result
        lf2 = self._reg(ttk.LabelFrame(parent, text=self._t("lf_latex_ocr")), "lf_latex_ocr")
        lf2.pack(fill=tk.X, padx=8, pady=4)
        self.ocr_latex = scrolledtext.ScrolledText(lf2, height=3, font=("Consolas", 12), wrap=tk.WORD)
        self.ocr_latex.pack(fill=tk.X, padx=4, pady=4)

        # Action buttons
        act = ttk.Frame(parent)
        act.pack(fill=tk.X, padx=8, pady=2)
        self._reg(ttk.Button(act, text=self._t("btn_preview"),
                             command=self._preview_ocr), "btn_preview"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(act, text=self._t("btn_add"),
                             command=self._add_ocr_to_list), "btn_add"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(act, text=self._t("btn_save"),
                             command=self._save_ocr), "btn_save"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(act, text=self._t("btn_copy"),
                             command=self._copy_ocr), "btn_copy"
                  ).pack(side=tk.LEFT, padx=2)

        # Preview
        plf = self._reg(ttk.LabelFrame(parent, text=self._t("lf_preview")), "lf_preview")
        plf.pack(fill=tk.X, padx=8, pady=(2, 8))
        self.ocr_preview = tk.Canvas(plf, bg="white", height=55)
        self.ocr_preview.pack(fill=tk.X, padx=4, pady=4)
        self._ocr_prev_img = None
        self._tk_ocr_prev = None

    def _make_hint_text(self):
        return (self._t("hint_latex") + "\n"
                + r"\frac{\partial T}{\partial t} = k \nabla^2 T"
                + "       "
                + r"\dot{m} = C_d A \sqrt{2 \rho \Delta p}")

    def _build_manual_tab(self, parent):
        self._hint_latex_lbl = ttk.Label(
            parent, text=self._make_hint_text(),
            font=("Segoe UI", 10), foreground="#555", justify=tk.LEFT)
        self._hint_latex_lbl.pack(anchor=tk.W, padx=8, pady=(8, 4))

        self.manual_latex = scrolledtext.ScrolledText(
            parent, height=3, font=("Consolas", 13), wrap=tk.WORD)
        self.manual_latex.pack(fill=tk.X, padx=8, pady=4)

        btn = ttk.Frame(parent)
        btn.pack(fill=tk.X, padx=8, pady=4)
        self._reg(ttk.Button(btn, text=self._t("btn_preview"),
                             command=self._preview_manual), "btn_preview"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(btn, text=self._t("btn_add"),
                             command=self._add_manual_to_list), "btn_add"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(btn, text=self._t("btn_save_one"),
                             command=self._save_manual), "btn_save_one"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(btn, text=self._t("btn_copy"),
                             command=self._copy_manual), "btn_copy"
                  ).pack(side=tk.LEFT, padx=2)

        plf = self._reg(ttk.LabelFrame(parent, text=self._t("lf_preview_short")),
                        "lf_preview_short")
        plf.pack(fill=tk.X, padx=8, pady=(2, 4))
        self.manual_preview = tk.Canvas(plf, bg="white", height=55)
        self.manual_preview.pack(fill=tk.X, padx=4, pady=4)
        self._man_prev_img = None
        self._tk_man_prev = None

        # Formula list
        llf = self._reg(ttk.LabelFrame(parent, text=self._t("lf_formula_list")),
                        "lf_formula_list")
        llf.pack(fill=tk.BOTH, expand=True, padx=8, pady=(4, 8))

        self.formula_listbox = tk.Listbox(
            llf, height=6, font=("Consolas", 10), selectmode=tk.SINGLE)
        self.formula_listbox.pack(fill=tk.BOTH, expand=True, padx=4, pady=(4, 2))

        lb = ttk.Frame(llf)
        lb.pack(fill=tk.X, padx=4, pady=(2, 4))
        self._reg(ttk.Button(lb, text=self._t("btn_remove"),
                             command=self._remove_from_list), "btn_remove"
                  ).pack(side=tk.LEFT, padx=2)
        self._reg(ttk.Button(lb, text=self._t("btn_clear"),
                             command=self._clear_list), "btn_clear"
                  ).pack(side=tk.LEFT, padx=2)

        self._list_count_var = tk.StringVar(value="")
        ttk.Label(lb, textvariable=self._list_count_var,
                  font=("Segoe UI", 9), foreground="#555").pack(side=tk.LEFT, padx=8)

        self._reg(ttk.Button(lb, text=self._t("btn_save_all"),
                             command=self._save_all), "btn_save_all"
                  ).pack(side=tk.RIGHT, padx=2)

    # ── Backend init ──────────────────────────

    def _init_backend(self):
        self._splash = tk.Frame(self.root, bg="#2b2b2b")
        self._splash.place(relx=0, rely=0, relwidth=1, relheight=1)

        inner = tk.Frame(self._splash, bg="#2b2b2b")
        inner.place(relx=0.5, rely=0.45, anchor=tk.CENTER)

        tk.Label(inner, text=self._t("splash_title"),
                 font=("Segoe UI", 22, "bold"), fg="white", bg="#2b2b2b").pack(pady=(0, 10))

        self._splash_text = tk.StringVar(value="")
        tk.Label(inner, textvariable=self._splash_text,
                 font=("Segoe UI", 11), fg="#ccc", bg="#2b2b2b").pack(pady=(0, 12))

        self._splash_bar = ttk.Progressbar(inner, length=360, mode="determinate", maximum=5)
        self._splash_bar.pack(pady=(0, 10))

        self._splash_detail = tk.StringVar(value="")
        tk.Label(inner, textvariable=self._splash_detail,
                 font=("Segoe UI", 9), fg="#999", bg="#2b2b2b").pack()

        threading.Thread(target=self._load_libs, daemon=True).start()

    def _splash_step(self, n, text, detail=""):
        self.root.after(0, lambda: (
            self._splash_bar.__setitem__("value", n),
            self._splash_text.set(f"[{n}/5] {text}"),
            self._splash_detail.set(detail),
        ))

    def _load_libs(self):
        global PILImage, ImageTk, plt, FigureCanvasAgg, latex2mathml_convert, etree, DocxDocument
        import traceback

        def _log_err(msg):
            try:
                log_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(__file__)
                with open(os.path.join(log_dir, 'error.log'), 'a', encoding='utf-8') as f:
                    f.write(msg + '\n')
            except Exception:
                pass

        try:
            self._splash_step(1, self._t("splash_1"), self._t("splash_1d"))
            from PIL import Image as _I, ImageTk as _IT
            PILImage = _I
            ImageTk = _IT

            self._splash_step(2, self._t("splash_2"), self._t("splash_2d"))
            from lxml import etree as _e
            etree = _e
            from docx import Document as _D
            DocxDocument = _D

            self._splash_step(3, self._t("splash_3"), self._t("splash_3d"))
            import matplotlib
            matplotlib.use("Agg")
            import matplotlib.pyplot as _plt
            from matplotlib.backends.backend_agg import FigureCanvasAgg as _F
            plt = _plt
            FigureCanvasAgg = _F

            self._splash_step(4, self._t("splash_4"), self._t("splash_4d"))
            import latex2mathml.converter
            latex2mathml_convert = latex2mathml.converter.convert
            self.xslt_path = find_mml2omml_xslt()
            if self.xslt_path:
                try:
                    xslt_tree = etree.parse(self.xslt_path)
                    self.xslt_transform = etree.XSLT(xslt_tree)
                except Exception as e:
                    self._set_status(self._t("err_xslt", err=e))
            else:
                self._set_status(self._t("err_xslt_not_found"))

            self._splash_step(5, self._t("splash_5"), self._t("splash_5d"))
            try:
                from pix2tex.cli import LatexOCR
                if getattr(sys, 'frozen', False):
                    import contextlib as _cl
                    import pix2tex.utils as _pu
                    _model_dir = os.path.join(sys._MEIPASS, 'pix2tex', 'model')
                    @_cl.contextmanager
                    def _patched_in_model_path():
                        saved = os.getcwd()
                        os.chdir(_model_dir)
                        try:
                            yield
                        finally:
                            os.chdir(saved)
                    _pu.in_model_path = _patched_in_model_path
                self.ocr_model = LatexOCR()
            except Exception as e:
                _log_err(f"OCR load error:\n{traceback.format_exc()}")
                self._set_status(self._t("err_ocr_load", err=e))

        except Exception as e:
            _log_err(f"FATAL _load_libs error:\n{traceback.format_exc()}")
            self._set_status(self._t("err_load", err=e))

        self.root.after(0, self._hide_splash)

    def _hide_splash(self):
        self._splash.destroy()
        self._set_status(self._t("ready"))

    def _set_status(self, text):
        self.root.after(0, lambda: self.status_var.set(text))

    # ── Зображення ────────────────────────────

    def _load_image(self):
        path = filedialog.askopenfilename(
            title=self._t("dlg_open_photo"),
            filetypes=[(self._t("filter_images"), "*.png *.jpg *.jpeg *.bmp *.tiff *.webp"),
                       (self._t("filter_all"), "*.*")])
        if not path:
            return
        self.current_image = PILImage.open(path)
        self._reset_crop()
        self._display_image(self.current_image, self.img_canvas, "_tk_img", "_canvas_img")
        self._set_status(self._t("photo_loaded", name=os.path.basename(path)))

    def _paste_image(self):
        try:
            from PIL import ImageGrab
            img = ImageGrab.grabclipboard()
            if img is None:
                messagebox.showwarning("", self._t("err_no_clipboard_img"))
                return
            self.current_image = img.convert("RGB")
            self._reset_crop()
            self._display_image(self.current_image, self.img_canvas, "_tk_img", "_canvas_img")
            self._set_status(self._t("pasted"))
        except Exception as e:
            messagebox.showerror(self._t("dlg_error"), str(e))

    def _display_image(self, pil_img, canvas, tk_attr, id_attr):
        canvas.update_idletasks()
        cw = max(canvas.winfo_width(), 200)
        ch = max(canvas.winfo_height(), 100)
        img = pil_img.copy()
        ow, oh = img.size
        img.thumbnail((cw - 10, ch - 10), PILImage.LANCZOS)
        dw, dh = img.size
        if canvas is self.img_canvas:
            self._img_scale = ow / dw
            self._img_offset = ((cw - dw) // 2, (ch - dh) // 2)
        tk_img = ImageTk.PhotoImage(img)
        setattr(self, tk_attr, tk_img)
        old = getattr(self, id_attr, None)
        if old:
            canvas.delete(old)
        new_id = canvas.create_image(cw // 2, ch // 2, image=tk_img, anchor=tk.CENTER)
        setattr(self, id_attr, new_id)

    # ── Crop ──────────────────────────────────

    def _crop_press(self, ev):
        if not self.current_image:
            return
        self._crop_start = (ev.x, ev.y)
        self._crop_end = None
        if self._crop_rect:
            self.img_canvas.delete(self._crop_rect)
            self._crop_rect = None

    def _crop_drag(self, ev):
        if not self._crop_start:
            return
        if self._crop_rect:
            self.img_canvas.delete(self._crop_rect)
        self._crop_rect = self.img_canvas.create_rectangle(
            *self._crop_start, ev.x, ev.y,
            outline="red", width=2, dash=(4, 4))

    def _crop_release(self, ev):
        if not self._crop_start:
            return
        x0, y0 = self._crop_start
        if abs(ev.x - x0) < 10 or abs(ev.y - y0) < 10:
            self._crop_start = None
            return
        self._crop_end = (ev.x, ev.y)
        self._set_status(self._t("area_selected"))

    def _reset_crop(self):
        if self._crop_rect:
            self.img_canvas.delete(self._crop_rect)
            self._crop_rect = None
        self._crop_start = None
        self._crop_end = None

    def _get_cropped(self):
        if not self.current_image or not self._crop_start or not self._crop_end:
            return None
        ox, oy = self._img_offset
        sc = self._img_scale
        x0, y0 = self._crop_start
        x1, y1 = self._crop_end
        ix0 = int((min(x0, x1) - ox) * sc)
        iy0 = int((min(y0, y1) - oy) * sc)
        ix1 = int((max(x0, x1) - ox) * sc)
        iy1 = int((max(y0, y1) - oy) * sc)
        w, h = self.current_image.size
        ix0, iy0 = max(0, ix0), max(0, iy0)
        ix1, iy1 = min(w, ix1), min(h, iy1)
        if ix1 - ix0 < 5 or iy1 - iy0 < 5:
            return None
        return self.current_image.crop((ix0, iy0, ix1, iy1))

    # ── OCR ───────────────────────────────────

    def _do_ocr(self):
        if not self.current_image:
            messagebox.showwarning("", self._t("err_no_photo"))
            return
        if not self.ocr_model:
            messagebox.showwarning("", self._t("err_ocr_loading"))
            return
        img = self._get_cropped()
        if img is None:
            if not messagebox.askyesno(self._t("dlg_attention"), self._t("dlg_no_area")):
                return
            img = self.current_image
        self._set_status(self._t("recognizing"))
        self.root.update_idletasks()

        def worker():
            try:
                processed = preprocess_for_ocr(img)
                result = self.ocr_model(processed)
                self.root.after(0, lambda: self._ocr_done(result))
            except Exception as e:
                self.root.after(0, lambda: self._ocr_fail(str(e)))
        threading.Thread(target=worker, daemon=True).start()

    def _ocr_done(self, latex):
        self.ocr_latex.delete("1.0", tk.END)
        self.ocr_latex.insert("1.0", latex)
        ok, err = validate_latex(latex)
        if ok:
            self._set_status(self._t("recognized"))
            self._show_preview(latex, self.ocr_preview, "_tk_ocr_prev", "_ocr_prev_img")
        else:
            self._set_status(f"\u26A0 OCR: {err}")
            messagebox.showwarning(
                self._t("dlg_ocr_inaccurate"),
                self._t("dlg_ocr_bad", err=err))

    def _ocr_fail(self, err):
        self._set_status(self._t("err_ocr", err=err))
        messagebox.showerror(self._t("dlg_error"), err)

    # ── Preview ───────────────────────────────

    def _show_preview(self, latex, canvas, tk_attr, id_attr):
        try:
            img = render_latex_preview(latex)
            self._display_image(img, canvas, tk_attr, id_attr)
        except Exception as e:
            self._set_status(self._t("err_preview", err=e))

    def _preview_ocr(self):
        self._validate_and_preview(self.ocr_latex, self.ocr_preview,
                                   "_tk_ocr_prev", "_ocr_prev_img")

    def _preview_manual(self):
        self._validate_and_preview(self.manual_latex, self.manual_preview,
                                   "_tk_man_prev", "_man_prev_img")

    def _validate_and_preview(self, text_widget, canvas, tk_attr, id_attr):
        latex = text_widget.get("1.0", tk.END).strip()
        if not latex:
            messagebox.showwarning("", self._t("err_enter_formula"))
            return
        ok, err = validate_latex(latex)
        if not ok:
            messagebox.showwarning(self._t("err_invalid_latex"),
                                   self._t("err_error", err=err))
            return
        self._show_preview(latex, canvas, tk_attr, id_attr)
        self._set_status(self._t("preview_ok"))

    # ── Formula list ──────────────────────────

    def _add_ocr_to_list(self):
        self._add_to_list(self.ocr_latex.get("1.0", tk.END).strip())

    def _add_manual_to_list(self):
        self._add_to_list(self.manual_latex.get("1.0", tk.END).strip())

    def _add_to_list(self, latex: str):
        if not latex:
            messagebox.showwarning("", self._t("err_no_formula"))
            return
        ok, err = validate_latex(latex)
        if not ok:
            messagebox.showwarning(self._t("err_invalid_latex"),
                                   self._t("err_error", err=err))
            return
        self.formula_list.append(latex)
        display = latex[:70] + ("\u2026" if len(latex) > 70 else "")
        self.formula_listbox.insert(tk.END, f"  {len(self.formula_list)}.  {display}")
        self._update_list_count()
        self._set_status(self._t("added", n=len(self.formula_list)))

    def _remove_from_list(self):
        sel = self.formula_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        self.formula_listbox.delete(idx)
        del self.formula_list[idx]
        self.formula_listbox.delete(0, tk.END)
        for i, f in enumerate(self.formula_list):
            display = f[:70] + ("\u2026" if len(f) > 70 else "")
            self.formula_listbox.insert(tk.END, f"  {i+1}.  {display}")
        self._update_list_count()

    def _clear_list(self):
        self.formula_list.clear()
        self.formula_listbox.delete(0, tk.END)
        self._update_list_count()
        self._set_status(self._t("list_cleared"))

    def _update_list_count(self):
        n = len(self.formula_list)
        self._list_count_var.set(self._t("list_count", n=n) if n else "")

    # ── Save to Word ──────────────────────────

    def _save_all(self):
        if not self.formula_list:
            messagebox.showwarning("", self._t("dlg_list_empty"))
            return
        self._do_save(list(self.formula_list))

    def _save_ocr(self):
        latex = self.ocr_latex.get("1.0", tk.END).strip()
        if latex:
            self._do_save([latex])

    def _save_manual(self):
        latex = self.manual_latex.get("1.0", tk.END).strip()
        if latex:
            self._do_save([latex])

    def _do_save(self, formulas: list[str]):
        if not formulas:
            messagebox.showwarning("", self._t("err_no_formula"))
            return
        valid, errors = [], []
        for i, f in enumerate(formulas):
            ok, err = validate_latex(f)
            if ok:
                valid.append(f)
            else:
                errors.append(f"  #{i+1}: {err}")
        if errors:
            if not valid:
                messagebox.showerror(self._t("dlg_error"),
                                     self._t("dlg_none_valid", errors="\n".join(errors)))
                return
            if not messagebox.askyesno(
                    self._t("dlg_attention"),
                    self._t("dlg_some_invalid", errors="\n".join(errors), n=len(valid))):
                return
        if not self.xslt_transform:
            self._ask_xslt()
            if not self.xslt_transform:
                return
        path = filedialog.asksaveasfilename(
            title=self._t("dlg_save_word"),
            defaultextension=".docx",
            filetypes=[(self._t("filter_word"), "*.docx")])
        if not path:
            return
        try:
            self._set_status(self._t("saving"))
            self.root.update_idletasks()
            save_formulas_to_word(valid, path, self.xslt_transform)
            self._set_status(self._t("saved", name=os.path.basename(path)))
            messagebox.showinfo(self._t("dlg_done"),
                                self._t("dlg_saved", path=path, n=len(valid)))
        except Exception as e:
            self._set_status(self._t("err_error", err=e))
            messagebox.showerror(self._t("err_save"), str(e))

    def _ask_xslt(self):
        messagebox.showinfo(self._t("dlg_need_xsl"), self._t("dlg_need_xsl_msg"))
        path = filedialog.askopenfilename(
            title="MML2OMML.XSL",
            filetypes=[(self._t("filter_xsl"), "*.xsl"),
                       (self._t("filter_all"), "*.*")])
        if path and os.path.isfile(path):
            try:
                xslt_tree = etree.parse(path)
                self.xslt_transform = etree.XSLT(xslt_tree)
                self.xslt_path = path
            except Exception as e:
                messagebox.showerror(self._t("dlg_error"), str(e))

    # ── Copy formula to clipboard ─────────────

    def _copy_ocr(self):
        self._copy_formula(self.ocr_latex.get("1.0", tk.END).strip())

    def _copy_manual(self):
        self._copy_formula(self.manual_latex.get("1.0", tk.END).strip())

    def _copy_formula(self, latex: str):
        """Copy formula as MathML to clipboard — pastes as equation in Word 2016+."""
        if not latex:
            messagebox.showwarning("", self._t("err_no_formula"))
            return
        ok, err = validate_latex(latex)
        if not ok:
            messagebox.showwarning(self._t("err_invalid_latex"),
                                   self._t("err_error", err=err))
            return
        try:
            s = latex.strip()
            for a, b in [("$$", "$$"), ("$", "$"), ("\\[", "\\]"), ("\\(", "\\)")]:
                if s.startswith(a) and s.endswith(b):
                    s = s[len(a):-len(b)].strip()

            mathml_str = latex2mathml_convert(s)

            user32 = ctypes.windll.user32
            kernel32 = ctypes.windll.kernel32
            kernel32.GlobalAlloc.restype = ctypes.c_void_p
            kernel32.GlobalLock.restype = ctypes.c_void_p

            if not user32.OpenClipboard(0):
                raise RuntimeError(self._t("err_clipboard"))
            try:
                user32.EmptyClipboard()

                # 1. MathML in CF_HTML — Word 2016+ converts to native equation
                cf_html = user32.RegisterClipboardFormatW("HTML Format")
                _clipboard_alloc_set(kernel32, user32, cf_html,
                                     _make_cf_html(mathml_str))

                # 2. MathML as custom clipboard format
                cf_mml = user32.RegisterClipboardFormatW("MathML Presentation")
                _clipboard_alloc_set(kernel32, user32, cf_mml,
                                     mathml_str.encode("utf-8") + b"\x00")

                # 3. Plain LaTeX as text fallback
                _clipboard_alloc_set(kernel32, user32, 13,  # CF_UNICODETEXT
                                     latex.encode("utf-16-le") + b"\x00\x00")
            finally:
                user32.CloseClipboard()

            self._set_status(self._t("copied"))
        except Exception as e:
            self._set_status(self._t("err_copy", err=e))
            messagebox.showerror(self._t("dlg_error"), str(e))

    # ── Run ───────────────────────────────────

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = FormulaApp()
    app.run()
