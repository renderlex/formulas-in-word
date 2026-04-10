"""
formula_to_word.py — Recognize mathematical formulas from images and insert them
into a Word document as native formula objects (OMML), not pictures.

Pipeline:
    Image → LaTeX (pix2tex OCR) → MathML (latex2mathml) → OMML (MML2OMML.XSL) → Word (python-docx)
"""

import io
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import matplotlib
import matplotlib.pyplot as plt
from lxml import etree
from PIL import Image, ImageTk

import latex2mathml.converter
from docx import Document

matplotlib.use("Agg")

# ---------------------------------------------------------------------------
# Common locations for Microsoft's MML2OMML.XSL
# ---------------------------------------------------------------------------
_MML2OMML_SEARCH_PATHS = [
    r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\root\Office15\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\Office16\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Office15\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\Office15\MML2OMML.XSL",
]


def find_mml2omml_xsl():
    """Return the path to MML2OMML.XSL if found in a known location, else None."""
    for path in _MML2OMML_SEARCH_PATHS:
        if os.path.exists(path):
            return path
    return None


# ---------------------------------------------------------------------------
# Conversion helpers
# ---------------------------------------------------------------------------

def latex_to_omml(latex_str: str, xsl_path: str) -> etree._Element:
    """Convert a LaTeX formula string to an OMML XML element.

    Steps:
        1. LaTeX  → MathML  via latex2mathml
        2. MathML → OMML    via the MML2OMML.XSL XSLT stylesheet
    """
    # 1. LaTeX → MathML
    mathml_str = latex2mathml.converter.convert(latex_str)

    # 2. MathML → OMML
    mathml_tree = etree.fromstring(mathml_str.encode("utf-8"))
    xslt_doc = etree.parse(xsl_path)
    transform = etree.XSLT(xslt_doc)
    omml_tree = transform(mathml_tree)

    return omml_tree.getroot()


def insert_formula_into_doc(doc: Document, latex_str: str, xsl_path: str):
    """Append a native OMML formula paragraph to *doc* and return it."""
    omml_element = latex_to_omml(latex_str, xsl_path)
    paragraph = doc.add_paragraph()
    paragraph._element.append(omml_element)
    return paragraph


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

class FormulaToWordApp(tk.Tk):
    """Main application window."""

    def __init__(self):
        super().__init__()
        self.title("Formulas → Word")
        self.geometry("820x680")
        self.resizable(True, True)

        self.image_path: str | None = None
        self.xsl_path: str | None = find_mml2omml_xsl()
        self.formula_list: list[str] = []
        self._pix2tex_model = None

        self._build_ui()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------

    def _build_ui(self):
        # ── Image / OCR controls ───────────────────────────────────────
        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=10, pady=(10, 4))

        ttk.Button(top, text="Open Image", command=self._open_image).pack(
            side=tk.LEFT, padx=(0, 6)
        )
        self._image_label = ttk.Label(top, text="No image selected", width=40,
                                      anchor=tk.W)
        self._image_label.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(top, text="Recognize Formula",
                   command=self._recognize_formula).pack(side=tk.LEFT)

        # ── LaTeX text field ───────────────────────────────────────────
        latex_frame = ttk.LabelFrame(self, text="LaTeX")
        latex_frame.pack(fill=tk.X, padx=10, pady=4)

        self._latex_text = scrolledtext.ScrolledText(
            latex_frame, height=4, font=("Courier", 11)
        )
        self._latex_text.pack(fill=tk.X, padx=5, pady=5)

        # ── Action buttons ─────────────────────────────────────────────
        btn_row = ttk.Frame(self)
        btn_row.pack(fill=tk.X, padx=10, pady=4)

        ttk.Button(btn_row, text="LaTeX Preview",
                   command=self._preview_latex).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_row, text="Add to List",
                   command=self._add_to_list).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_row, text="Save to Word",
                   command=self._save_to_word).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_row, text="Set XSL Path",
                   command=self._set_xsl_path).pack(side=tk.LEFT, padx=(0, 6))

        self._xsl_status_var = tk.StringVar()
        self._xsl_status_label = ttk.Label(btn_row,
                                           textvariable=self._xsl_status_var)
        self._xsl_status_label.pack(side=tk.LEFT, padx=4)
        self._refresh_xsl_status()

        # ── Preview area ───────────────────────────────────────────────
        preview_frame = ttk.LabelFrame(self, text="Preview")
        preview_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)

        self._preview_label = ttk.Label(preview_frame)
        self._preview_label.pack(expand=True)

        # ── Formula list (batch mode) ──────────────────────────────────
        list_frame = ttk.LabelFrame(self, text="Formula List (Batch Mode)")
        list_frame.pack(fill=tk.BOTH, padx=10, pady=4)

        vsb = ttk.Scrollbar(list_frame, orient=tk.VERTICAL)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self._formula_listbox = tk.Listbox(
            list_frame, yscrollcommand=vsb.set, height=5
        )
        self._formula_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.config(command=self._formula_listbox.yview)

        list_btns = ttk.Frame(list_frame)
        list_btns.pack(side=tk.BOTTOM, fill=tk.X, padx=4, pady=4)
        ttk.Button(list_btns, text="Remove Selected",
                   command=self._remove_from_list).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(list_btns, text="Clear List",
                   command=self._clear_list).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(list_btns, text="Save List to Word",
                   command=self._save_list_to_word).pack(side=tk.LEFT)

        # ── Status bar ─────────────────────────────────────────────────
        self._status_var = tk.StringVar(value="Ready")
        ttk.Label(self, textvariable=self._status_var, relief=tk.SUNKEN,
                  anchor=tk.W).pack(fill=tk.X, side=tk.BOTTOM, padx=0, pady=0)

    # ------------------------------------------------------------------
    # XSL helpers
    # ------------------------------------------------------------------

    def _refresh_xsl_status(self):
        if self.xsl_path and os.path.exists(self.xsl_path):
            self._xsl_status_var.set("XSL: ✓ Found")
            self._xsl_status_label.configure(foreground="green")
        else:
            self._xsl_status_var.set("XSL: ✗ Not found")
            self._xsl_status_label.configure(foreground="red")

    def _check_xsl(self) -> bool:
        if self.xsl_path and os.path.exists(self.xsl_path):
            return True
        messagebox.showerror(
            "MML2OMML.XSL Not Found",
            "The MML2OMML.XSL file was not found.\n\n"
            "Click 'Set XSL Path' to locate it manually.\n\n"
            "Typical locations:\n"
            r"  C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"
            "\n"
            r"  C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
        )
        return False

    def _set_xsl_path(self):
        path = filedialog.askopenfilename(
            title="Select MML2OMML.XSL",
            filetypes=[("XSL files", "*.XSL *.xsl"), ("All files", "*.*")],
        )
        if path:
            self.xsl_path = path
            self._refresh_xsl_status()
            self._status_var.set(f"XSL path set: {path}")

    # ------------------------------------------------------------------
    # Image / OCR
    # ------------------------------------------------------------------

    def _open_image(self):
        path = filedialog.askopenfilename(
            title="Open Image",
            filetypes=[
                ("Image files", "*.png *.jpg *.jpeg *.bmp *.tiff *.gif"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self.image_path = path
            self._image_label.config(text=os.path.basename(path))
            self._status_var.set(f"Image loaded: {path}")

    def _load_pix2tex(self):
        """Lazily load pix2tex to avoid slow startup."""
        if self._pix2tex_model is None:
            self._status_var.set(
                "Loading OCR model — first run may download ~500 MB…"
            )
            self.update()
            from pix2tex.cli import LatexOCR  # noqa: PLC0415

            self._pix2tex_model = LatexOCR()
        return self._pix2tex_model

    def _recognize_formula(self):
        if not self.image_path:
            messagebox.showwarning("No Image", "Please open an image first.")
            return

        self._status_var.set("Recognizing formula…")
        self.update()

        def _run():
            try:
                model = self._load_pix2tex()
                img = Image.open(self.image_path)
                latex = model(img)
                self._latex_text.delete("1.0", tk.END)
                self._latex_text.insert("1.0", latex)
                self._status_var.set("Formula recognized successfully.")
            except Exception as exc:  # noqa: BLE001
                self._status_var.set(f"Recognition error: {exc}")
                messagebox.showerror("Recognition Error", str(exc))

        threading.Thread(target=_run, daemon=True).start()

    # ------------------------------------------------------------------
    # LaTeX preview
    # ------------------------------------------------------------------

    def _preview_latex(self):
        latex = self._latex_text.get("1.0", tk.END).strip()
        if not latex:
            messagebox.showwarning("Empty Formula",
                                   "Please enter or recognize a LaTeX formula first.")
            return

        try:
            fig, ax = plt.subplots(figsize=(6, 1.8))
            ax.text(
                0.5, 0.5,
                f"${latex}$",
                fontsize=22,
                ha="center",
                va="center",
                transform=ax.transAxes,
            )
            ax.axis("off")

            buf = io.BytesIO()
            fig.savefig(buf, format="png", bbox_inches="tight", dpi=110)
            plt.close(fig)
            buf.seek(0)

            img = Image.open(buf)
            photo = ImageTk.PhotoImage(img)
            self._preview_label.config(image=photo)
            self._preview_label.image = photo  # prevent garbage collection
            self._status_var.set("Preview updated.")
        except Exception as exc:  # noqa: BLE001
            self._status_var.set(f"Preview error: {exc}")
            messagebox.showerror("Preview Error", str(exc))

    # ------------------------------------------------------------------
    # Batch list helpers
    # ------------------------------------------------------------------

    def _add_to_list(self):
        latex = self._latex_text.get("1.0", tk.END).strip()
        if not latex:
            messagebox.showwarning(
                "Empty Formula",
                "Please enter or recognize a LaTeX formula first.",
            )
            return
        self.formula_list.append(latex)
        display = latex if len(latex) <= 60 else latex[:57] + "…"
        self._formula_listbox.insert(tk.END, display)
        self._status_var.set(
            f"Added to list. Total: {len(self.formula_list)} formula(s)."
        )

    def _remove_from_list(self):
        sel = self._formula_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        self._formula_listbox.delete(idx)
        del self.formula_list[idx]
        self._status_var.set(
            f"Removed. Total: {len(self.formula_list)} formula(s)."
        )

    def _clear_list(self):
        self.formula_list.clear()
        self._formula_listbox.delete(0, tk.END)
        self._status_var.set("Formula list cleared.")

    # ------------------------------------------------------------------
    # Save to Word
    # ------------------------------------------------------------------

    def _save_to_word(self):
        latex = self._latex_text.get("1.0", tk.END).strip()
        if not latex:
            messagebox.showwarning(
                "Empty Formula",
                "Please enter or recognize a LaTeX formula first.",
            )
            return
        if not self._check_xsl():
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx"), ("All files", "*.*")],
        )
        if not path:
            return

        try:
            doc = Document()
            insert_formula_into_doc(doc, latex, self.xsl_path)
            doc.save(path)
            self._status_var.set(f"Saved to {path}")
            messagebox.showinfo("Saved", f"Formula saved to:\n{path}")
        except Exception as exc:  # noqa: BLE001
            self._status_var.set(f"Save error: {exc}")
            messagebox.showerror("Save Error", str(exc))

    def _save_list_to_word(self):
        if not self.formula_list:
            messagebox.showwarning("Empty List", "The formula list is empty.")
            return
        if not self._check_xsl():
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx"), ("All files", "*.*")],
        )
        if not path:
            return

        try:
            doc = Document()
            for latex in self.formula_list:
                insert_formula_into_doc(doc, latex, self.xsl_path)
            doc.save(path)
            n = len(self.formula_list)
            self._status_var.set(f"Saved {n} formula(s) to {path}")
            messagebox.showinfo("Saved", f"{n} formula(s) saved to:\n{path}")
        except Exception as exc:  # noqa: BLE001
            self._status_var.set(f"Save error: {exc}")
            messagebox.showerror("Save Error", str(exc))


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    app = FormulaToWordApp()
    app.mainloop()
