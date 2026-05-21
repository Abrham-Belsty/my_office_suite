"""
Tkinter fallback Word Processor.
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except Exception:
    PIL_AVAILABLE = False

try:
    import docx
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False


class WordProcessorApp(tk.Tk):
    DEFAULT_FONT = ("Segoe UI", 11)

    def __init__(self):
        super().__init__()
        self.title("Python Word Processor")
        self.geometry("900x700")
        self.current_file = None
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TButton", padding=6)

        self.text_widget = tk.Text(self, wrap="word", undo=True, font=self.DEFAULT_FONT, padx=10, pady=10)
        self.text_widget.pack(expand=True, fill="both")
        self.create_menu()
        self.create_toolbar()
        self.create_status_bar()
        self.text_widget.bind("<<Modified>>", self.on_text_modified)
        self.update_title()

    def create_menu(self):
        menubar = tk.Menu(self)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="New", command=self.new_document, accelerator="Ctrl+N")
        file_menu.add_command(label="Open...", command=self.open_document, accelerator="Ctrl+O")
        file_menu.add_command(label="Save", command=self.save_document, accelerator="Ctrl+S")
        file_menu.add_command(label="Save As...", command=self.save_as_document)
        file_menu.add_separator()
        if DOCX_AVAILABLE:
            file_menu.add_command(label="Export as DOCX...", command=self.export_to_docx)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.on_close)
        menubar.add_cascade(label="File", menu=file_menu)
        self.config(menu=menubar)

        # Keyboard shortcuts
        self.bind_all("<Control-n>", lambda e: self.new_document())
        self.bind_all("<Control-o>", lambda e: self.open_document())
        self.bind_all("<Control-s>", lambda e: self.save_document())

    def create_toolbar(self):
        toolbar = ttk.Frame(self)
        toolbar.pack(fill="x", padx=6, pady=4)

        # Font family
        families = sorted(set(tkfont.families()))
        self.font_family = tk.StringVar(value=self.DEFAULT_FONT[0])
        fam_cb = ttk.Combobox(toolbar, textvariable=self.font_family, values=families, width=20)
        fam_cb.pack(side="left", padx=4)
        fam_cb.bind("<<ComboboxSelected>>", lambda e: self.apply_font())

        # Font size
        self.font_size = tk.IntVar(value=self.DEFAULT_FONT[1])
        size_cb = ttk.Combobox(toolbar, textvariable=self.font_size, values=list(range(8, 33)), width=4)
        size_cb.pack(side="left", padx=4)
        size_cb.bind("<<ComboboxSelected>>", lambda e: self.apply_font())

        # Bold / Italic / Underline
        b_btn = ttk.Button(toolbar, text="B", command=self.toggle_bold)
        b_btn.pack(side="left", padx=2)
        i_btn = ttk.Button(toolbar, text="I", command=self.toggle_italic)
        i_btn.pack(side="left", padx=2)
        u_btn = ttk.Button(toolbar, text="U", command=self.toggle_underline)
        u_btn.pack(side="left", padx=2)

        # Alignment
        left_btn = ttk.Button(toolbar, text="⬅", command=lambda: self.set_alignment("left"))
        left_btn.pack(side="left", padx=6)
        center_btn = ttk.Button(toolbar, text="⬌", command=lambda: self.set_alignment("center"))
        center_btn.pack(side="left", padx=2)
        right_btn = ttk.Button(toolbar, text="➡", command=lambda: self.set_alignment("right"))
        right_btn.pack(side="left", padx=2)

        # Bullet
        bullet_btn = ttk.Button(toolbar, text="• List", command=self.insert_bullet)
        bullet_btn.pack(side="left", padx=8)

        # Insert image
        img_btn = ttk.Button(toolbar, text="Image", command=self.insert_image)
        img_btn.pack(side="left", padx=8)

        # Shortcuts
        self.bind_all("<Control-b>", lambda e: self.toggle_bold())
        self.bind_all("<Control-i>", lambda e: self.toggle_italic())
        self.bind_all("<Control-u>", lambda e: self.toggle_underline())

        # Prepare base font
        self.base_font = tkfont.Font(font=self.DEFAULT_FONT)
        # Keep images referenced
        self._images = []

    def create_status_bar(self):
        self.statusbar = ttk.Label(self, text="Words: 0", anchor="w")
        self.statusbar.pack(fill="x", side="bottom")

    def update_title(self):
        name = os.path.basename(self.current_file) if self.current_file else "Untitled"
        self.title(f"Python Word Processor - {name}")

    def on_text_modified(self, event=None):
        self.text_widget.edit_modified(False)
        self.statusbar.config(text=f"Words: {self.word_count()}")

    def word_count(self):
        text = self.text_widget.get("1.0", "end-1c")
        return len(text.split())

    def maybe_save(self):
        if not self.text_widget.get("1.0", "end-1c").strip():
            return True
        if messagebox.askyesno("Save Changes", "Save changes before continuing?"):
            return self.save_document()
        return True

    def new_document(self):
        if not self.maybe_save():
            return
        self.text_widget.delete("1.0", "end")
        self.current_file = None
        self.update_title()

    def open_document(self):
        if not self.maybe_save():
            return
        path = filedialog.askopenfilename(
            title="Open Document",
            filetypes=[("Text Files", "*.txt"), ("HTML Files", "*.html"), ("Word Documents", "*.docx"), ("All Files", "*")]
        )
        if not path:
            return
        try:
            if path.endswith(".docx") and DOCX_AVAILABLE:
                document = docx.Document(path)
                text = "\n".join(paragraph.text for paragraph in document.paragraphs)
            else:
                with open(path, "r", encoding="utf-8") as f:
                    text = f.read()
            self.text_widget.delete("1.0", "end")
            self.text_widget.insert("1.0", text)
            # Reset tags
            for tag in list(self.text_widget.tag_names()):
                try:
                    self.text_widget.tag_delete(tag)
                except Exception:
                    pass
            self.current_file = path
            self.update_title()
        except Exception as exc:
            messagebox.showerror("Error", f"Cannot open file: {exc}")

    def save_document(self):
        if not self.current_file:
            return self.save_as_document()
        return self._write_file(self.current_file)

    def save_as_document(self):
        path = filedialog.asksaveasfilename(
            title="Save Document",
            defaultextension=".txt",
            filetypes=[("Text Files", "*.txt"), ("HTML Files", "*.html")]
        )
        if not path:
            return False
        self.current_file = path
        self.update_title()
        return self._write_file(path)

    def _write_file(self, path):
        try:
            content = self.text_widget.get("1.0", "end-1c")
            with open(path, "w", encoding="utf-8") as f:
                f.write(content)
            return True
        except Exception as exc:
            messagebox.showerror("Error", f"Cannot save file: {exc}")
            return False

    def export_to_docx(self):
        if not DOCX_AVAILABLE:
            messagebox.showwarning("Warning", "python-docx is not installed.")
            return
        path = filedialog.asksaveasfilename(
            title="Export as DOCX",
            defaultextension=".docx",
            filetypes=[("Word Documents", "*.docx")]
        )
        if not path:
            return
        try:
            doc = docx.Document()
            text = self.text_widget.get("1.0", "end-1c")
            for line in text.split("\n"):
                doc.add_paragraph(line)
            doc.save(path)
            messagebox.showinfo("Exported", f"Saved DOCX to {path}")
        except Exception as exc:
            messagebox.showerror("Error", f"Export failed: {exc}")

    def on_close(self):
        if self.maybe_save():
            self.destroy()

    # --- Formatting helpers ---
    def _apply_tag_with_font(self, tag, **font_opts):
        f = self.base_font.copy()
        f.configure(**font_opts)
        self.text_widget.tag_configure(tag, font=f)

    def toggle_bold(self):
        try:
            sel_start = self.text_widget.index("sel.first")
            sel_end = self.text_widget.index("sel.last")
        except tk.TclError:
            return
        if "bold" in self.text_widget.tag_names("sel.first"):
            self.text_widget.tag_remove("bold", sel_start, sel_end)
        else:
            self._apply_tag_with_font("bold", weight="bold")
            self.text_widget.tag_add("bold", sel_start, sel_end)

    def toggle_italic(self):
        try:
            sel_start = self.text_widget.index("sel.first")
            sel_end = self.text_widget.index("sel.last")
        except tk.TclError:
            return
        if "italic" in self.text_widget.tag_names("sel.first"):
            self.text_widget.tag_remove("italic", sel_start, sel_end)
        else:
            self._apply_tag_with_font("italic", slant="italic")
            self.text_widget.tag_add("italic", sel_start, sel_end)

    def toggle_underline(self):
        try:
            sel_start = self.text_widget.index("sel.first")
            sel_end = self.text_widget.index("sel.last")
        except tk.TclError:
            return
        if "underline" in self.text_widget.tag_names("sel.first"):
            self.text_widget.tag_remove("underline", sel_start, sel_end)
        else:
            self._apply_tag_with_font("underline", underline=1)
            self.text_widget.tag_add("underline", sel_start, sel_end)

    def apply_font(self):
        try:
            sel_start = self.text_widget.index("sel.first")
            sel_end = self.text_widget.index("sel.last")
        except tk.TclError:
            return
        fam = self.font_family.get()
        size = int(self.font_size.get())
        tag = f"font_{fam}_{size}"
        f = tkfont.Font(family=fam, size=size)
        self.text_widget.tag_configure(tag, font=f)
        self.text_widget.tag_add(tag, sel_start, sel_end)

    def set_alignment(self, which):
        # apply to current paragraph
        idx = self.text_widget.index("insert linestart")
        line_end = self.text_widget.index("insert lineend")
        tag = f"align_{which}"
        justify = {"left": "left", "center": "center", "right": "right"}.get(which, "left")
        self.text_widget.tag_configure(tag, justify=justify)
        self.text_widget.tag_add(tag, idx, line_end)

    def insert_bullet(self):
        try:
            sel_start = self.text_widget.index("sel.first linestart")
        except tk.TclError:
            sel_start = self.text_widget.index("insert linestart")
        self.text_widget.insert(sel_start, "• ")

    def insert_image(self):
        path = filedialog.askopenfilename(title="Insert Image", filetypes=[("Images", "*.png;*.gif;*.jpg;*.jpeg;*.bmp" )])
        if not path:
            return
        try:
            if PIL_AVAILABLE:
                img = Image.open(path)
                img.thumbnail((600, 600))
                tkimg = ImageTk.PhotoImage(img)
            else:
                tkimg = tk.PhotoImage(file=path)
            self._images.append(tkimg)
            self.text_widget.image_create("insert", image=tkimg)
        except Exception as exc:
            messagebox.showerror("Error", f"Could not insert image: {exc}")


if __name__ == "__main__":
    app = WordProcessorApp()
    app.mainloop()
