"""
Tkinter fallback Presentation application.
"""

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


class Slide:
    def __init__(self, title="", content=""):
        self.title = title
        self.content = content


class PresentationApp(tk.Tk):
    DEFAULT_FONT = ("Segoe UI", 11)

    def __init__(self):
        super().__init__()
        self.title("Python Presentation")
        self.geometry("1000x700")
        self.current_file = None
        self.slides = []
        self.current_slide = 0
        style = ttk.Style(self)
        style.theme_use("clam")
        self.create_widgets()
        self.add_slide()

    def create_widgets(self):
        menubar = tk.Menu(self)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="New", command=self.new_presentation)
        file_menu.add_command(label="Open...", command=self.open_presentation)
        file_menu.add_command(label="Save", command=self.save_presentation)
        file_menu.add_command(label="Save As...", command=self.save_as_presentation)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.on_close)
        menubar.add_cascade(label="File", menu=file_menu)
        self.config(menu=menubar)

        main_frame = ttk.Frame(self)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)

        left_frame = ttk.Frame(main_frame)
        left_frame.pack(side="left", fill="y")
        ttk.Label(left_frame, text="Slides").pack()
        self.slide_list = tk.Listbox(left_frame, width=24, height=30)
        self.slide_list.pack(fill="y", expand=True)
        self.slide_list.bind("<<ListboxSelect>>", self.on_slide_selected)
        tk.Button(left_frame, text="+ New Slide", command=self.add_slide).pack(pady=10, fill="x")

        right_frame = ttk.Frame(main_frame)
        right_frame.pack(side="left", fill="both", expand=True, padx=(10, 0))
        ttk.Label(right_frame, text="Slide Title:").pack(anchor="w")
        self.title_edit = ttk.Entry(right_frame, font=("Segoe UI", 14), width=40)
        self.title_edit.pack(fill="x", pady=(0, 10))
        self.title_edit.bind("<KeyRelease>", lambda e: self.update_current_slide())

        ttk.Label(right_frame, text="Slide Content:").pack(anchor="w")
        self.content_edit = tk.Text(right_frame, wrap="word", height=20, font=self.DEFAULT_FONT)
        self.content_edit.pack(fill="both", expand=True)
        self.content_edit.bind("<KeyRelease>", lambda e: self.update_current_slide())

        buttons = tk.Frame(self)
        buttons.pack(fill="x", padx=10, pady=(0, 10))
        tk.Button(buttons, text="◀ Previous", command=self.previous_slide).pack(side="left")
        tk.Button(buttons, text="Next ▶", command=self.next_slide).pack(side="left", padx=5)
        tk.Button(buttons, text="🗑 Delete Slide", command=self.delete_current_slide).pack(side="left", padx=5)

        self.status_label = tk.Label(self, text="Slide 1 of 1", anchor="w")
        self.status_label.pack(fill="x", padx=10)

    def add_slide(self):
        slide = Slide("Slide " + str(len(self.slides) + 1), "")
        self.slides.append(slide)
        self.slide_list.insert("end", slide.title)
        self.slide_list.select_clear(0, "end")
        self.slide_list.select_set("end")
        self.current_slide = len(self.slides) - 1
        self.display_slide()
        self.update_status()

    def delete_current_slide(self):
        if len(self.slides) <= 1:
            messagebox.showwarning("Warning", "Cannot delete the last slide")
            return
        if messagebox.askyesno("Delete Slide", "Delete this slide?"):
            self.slides.pop(self.current_slide)
            self.slide_list.delete(self.current_slide)
            self.current_slide = max(0, self.current_slide - 1)
            self.slide_list.select_clear(0, "end")
            self.slide_list.select_set(self.current_slide)
            self.display_slide()
            self.update_status()

    def display_slide(self):
        slide = self.slides[self.current_slide]
        self.title_edit.delete(0, "end")
        self.title_edit.insert(0, slide.title)
        self.content_edit.delete("1.0", "end")
        self.content_edit.insert("1.0", slide.content)

    def update_current_slide(self):
        slide = self.slides[self.current_slide]
        slide.title = self.title_edit.get()
        slide.content = self.content_edit.get("1.0", "end-1c")
        self.slide_list.delete(self.current_slide)
        self.slide_list.insert(self.current_slide, slide.title)
        self.slide_list.select_clear(0, "end")
        self.slide_list.select_set(self.current_slide)

    def on_slide_selected(self, event):
        selection = self.slide_list.curselection()
        if selection:
            self.current_slide = selection[0]
            self.display_slide()
            self.update_status()

    def previous_slide(self):
        if self.current_slide > 0:
            self.current_slide -= 1
            self.slide_list.select_clear(0, "end")
            self.slide_list.select_set(self.current_slide)
            self.display_slide()
            self.update_status()

    def next_slide(self):
        if self.current_slide < len(self.slides) - 1:
            self.current_slide += 1
            self.slide_list.select_clear(0, "end")
            self.slide_list.select_set(self.current_slide)
            self.display_slide()
            self.update_status()

    def new_presentation(self):
        if messagebox.askyesno("New Presentation", "Discard current presentation?"):
            self.slides = []
            self.slide_list.delete(0, "end")
            self.add_slide()
            self.current_file = None

    def open_presentation(self):
        if not messagebox.askyesno("Open Presentation", "Discard current presentation?"):
            return
        path = filedialog.askopenfilename(
            title="Open Presentation",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*")]
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
            slides = []
            for part in content.split("\n---\n"):
                lines = part.split("\n", 1)
                title = lines[0].strip() if lines else "Untitled"
                body = lines[1] if len(lines) > 1 else ""
                slides.append(Slide(title, body))
            if slides:
                self.slides = slides
                self.slide_list.delete(0, "end")
                for slide in slides:
                    self.slide_list.insert("end", slide.title)
                self.current_slide = 0
                self.slide_list.select_set(0)
                self.display_slide()
                self.update_status()
                self.current_file = path
        except Exception as exc:
            messagebox.showerror("Error", f"Cannot open file: {exc}")

    def save_presentation(self):
        if not self.current_file:
            return self.save_as_presentation()
        return self.write_file(self.current_file)

    def save_as_presentation(self):
        path = filedialog.asksaveasfilename(
            title="Save Presentation",
            defaultextension=".txt",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*")]
        )
        if not path:
            return False
        self.current_file = path
        return self.write_file(path)

    def write_file(self, path):
        try:
            with open(path, "w", encoding="utf-8") as f:
                for index, slide in enumerate(self.slides):
                    f.write(slide.title + "\n")
                    f.write(slide.content)
                    if index < len(self.slides) - 1:
                        f.write("\n---\n")
            return True
        except Exception as exc:
            messagebox.showerror("Error", f"Save failed: {exc}")
            return False

    def update_status(self):
        self.status_label.config(text=f"Slide {self.current_slide + 1} of {len(self.slides)}")

    def on_close(self):
        if messagebox.askyesno("Exit", "Exit the presentation app?"):
            self.destroy()


if __name__ == "__main__":
    app = PresentationApp()
    app.mainloop()
