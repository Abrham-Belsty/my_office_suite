"""
Office Suite Launcher with PyQt6 and Tkinter fallback.
"""

import os
import sys
import subprocess

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

PYQT6_AVAILABLE = False
try:
    from PyQt6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout,
        QHBoxLayout, QPushButton, QLabel
    )
    from PyQt6.QtGui import QFont
    from PyQt6.QtCore import Qt
    PYQT6_AVAILABLE = True
except ImportError:
    pass


def launch_script(script_name):
    script_path = os.path.join(SCRIPT_DIR, script_name)
    if not os.path.exists(script_path):
        print(f"Script not found: {script_path}", file=sys.stderr)
        return
    subprocess.Popen([sys.executable, script_path], close_fds=True)


if PYQT6_AVAILABLE:
    class OfficeSuiteLauncher(QMainWindow):
        def __init__(self):
            super().__init__()
            self.init_ui()

        def init_ui(self):
            self.setWindowTitle("Python Office Suite")
            self.setGeometry(300, 300, 600, 400)

            central_widget = QWidget()
            self.setCentralWidget(central_widget)
            layout = QVBoxLayout(central_widget)

            title = QLabel("📦 Python Office Suite")
            title_font = QFont()
            title_font.setPointSize(24)
            title_font.setBold(True)
            title.setFont(title_font)
            title.setAlignment(Qt.AlignmentFlag.AlignCenter)
            layout.addWidget(title)

            subtitle = QLabel("Complete Microsoft Office Alternative")
            subtitle.setAlignment(Qt.AlignmentFlag.AlignCenter)
            layout.addWidget(subtitle)

            layout.addSpacing(30)
            apps_layout = QHBoxLayout()

            self.word_btn = self.create_app_button(
                "📝", "Word Processor",
                "Create and edit documents",
                lambda: launch_script("word_processor.py")
            )
            apps_layout.addWidget(self.word_btn)

            self.spreadsheet_btn = self.create_app_button(
                "📊", "Spreadsheet",
                "Create and edit spreadsheets",
                lambda: launch_script("spreadsheet.py")
            )
            apps_layout.addWidget(self.spreadsheet_btn)

            self.presentation_btn = self.create_app_button(
                "📽️", "Presentation",
                "Create and edit presentations",
                lambda: launch_script("presentation.py")
            )
            apps_layout.addWidget(self.presentation_btn)

            layout.addLayout(apps_layout)
            layout.addSpacing(40)

            footer = QLabel("© 2026 Python Office Suite | Built with PyQt6")
            footer.setAlignment(Qt.AlignmentFlag.AlignCenter)
            layout.addWidget(footer)

            self.setStyleSheet("""
                QMainWindow {
                    background-color: #f5f5f5;
                }
                QPushButton {
                    background-color: white;
                    border: 1px solid #ddd;
                    border-radius: 8px;
                    padding: 20px;
                }
                QPushButton:hover {
                    background-color: #e8e8e8;
                    border-color: #0078d4;
                }
            """)

        def create_app_button(self, icon, title, description, callback):
            button = QPushButton()
            button.setMinimumSize(150, 150)
            layout = QVBoxLayout(button)

            icon_label = QLabel(icon)
            icon_label.setFont(QFont("Segoe UI", 36))
            icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            layout.addWidget(icon_label)

            title_label = QLabel(title)
            title_label.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
            title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            layout.addWidget(title_label)

            desc_label = QLabel(description)
            desc_label.setFont(QFont("Segoe UI", 9))
            desc_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            desc_label.setWordWrap(True)
            layout.addWidget(desc_label)

            button.clicked.connect(callback)
            return button

    if __name__ == "__main__":
        app = QApplication(sys.argv)
        window = OfficeSuiteLauncher()
        window.show()
        sys.exit(app.exec())

else:
    import tkinter as tk
    from tkinter import ttk, messagebox

    class OfficeSuiteLauncher(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title("Python Office Suite")
            self.geometry("640x420")
            self.configure(bg="#f5f5f5")
            self.init_ui()

        def init_ui(self):
            title = tk.Label(self, text="📦 Python Office Suite",
                             font=("Segoe UI", 24, "bold"), bg="#f5f5f5")
            title.pack(pady=(20, 10))

            subtitle = tk.Label(self, text="Complete Microsoft Office Alternative",
                                font=("Segoe UI", 12), bg="#f5f5f5")
            subtitle.pack()

            btn_frame = tk.Frame(self, bg="#f5f5f5")
            btn_frame.pack(pady=30, fill="x", padx=20)

            self.create_app_button(btn_frame, "📝", "Word Processor",
                                   "Create and edit documents",
                                   "tk_word_processor.py")
            self.create_app_button(btn_frame, "📊", "Spreadsheet",
                                   "Create and edit spreadsheets",
                                   "tk_spreadsheet.py")
            self.create_app_button(btn_frame, "📽️", "Presentation",
                                   "Create and edit presentations",
                                   "tk_presentation.py")

            footer = tk.Label(self, text="© 2026 Python Office Suite | Built with Tkinter",
                              font=("Segoe UI", 10), bg="#f5f5f5")
            footer.pack(side="bottom", pady=20)

        def create_app_button(self, parent, icon, title, description, script_name):
            frame = tk.Frame(parent, bg="white", bd=1, relief="solid")
            frame.pack(side="left", expand=True, fill="both", padx=10)
            frame.bind("<Button-1>", lambda e: launch_script(script_name))

            icon_label = tk.Label(frame, text=icon, font=("Segoe UI", 36), bg="white")
            icon_label.pack(pady=(20, 10))
            title_label = tk.Label(frame, text=title, font=("Segoe UI", 12, "bold"), bg="white")
            title_label.pack()
            desc_label = tk.Label(frame, text=description, font=("Segoe UI", 9), bg="white", wraplength=180)
            desc_label.pack(pady=(10, 20))

            for widget in (frame, icon_label, title_label, desc_label):
                widget.bind("<Button-1>", lambda e, n=script_name: launch_script(n))

    if __name__ == "__main__":
        app = OfficeSuiteLauncher()
        app.mainloop()
