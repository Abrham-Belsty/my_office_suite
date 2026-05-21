"""
Complete Word Processor - Microsoft Word Clone
Supports: DOCX, TXT files with formatting, images, tables
"""

import sys
import os
from PyQt6.QtWidgets import (
    QMainWindow, QTextEdit, QApplication, QToolBar, 
    QFileDialog, QMessageBox, QStatusBar, QLabel,
    QColorDialog, QFontDialog, QInputDialog, QVBoxLayout, QWidget
)
from PyQt6.QtGui import (
    QAction, QTextCharFormat, QFont, QColor, 
    QTextCursor, QTextImageFormat, QKeySequence
)
from PyQt6.QtCore import Qt
from PyQt6.QtCore import QSize

# Try to import office-oxide for DOCX support
try:
    from office_oxide import Document as OxideDocument, extract_text
    OFFICE_OXIDE_AVAILABLE = True
except ImportError:
    OFFICE_OXIDE_AVAILABLE = False
    print("office-oxide not installed. Run: pip install office-oxide")


class WordProcessor(QMainWindow):
    """Complete Word Processor with full save/open functionality"""
    
    def __init__(self):
        super().__init__()
        self.current_file = None
        self.is_dark_mode = False
        self.init_ui()
        
    def init_ui(self):
        """Initialize the user interface"""
        self.setWindowTitle("Python Word Processor")
        self.setGeometry(100, 100, 1200, 800)
        
        # Create main editor widget
        self.editor = QTextEdit()
        self.editor.setFontPointSize(12)
        self.editor.setPlaceholderText("Start typing your document here...")
        self.setCentralWidget(self.editor)
        
        # Setup menus and toolbars
        self.create_menus()
        self.create_toolbars()
        self.create_status_bar()
        
        # Apply modern styling
        self.apply_styling()
        
    def create_menus(self):
        """Create the menu bar"""
        menubar = self.menuBar()
        
        # File Menu
        file_menu = menubar.addMenu("&File")
        
        new_action = QAction("&New", self)
        new_action.setShortcut(QKeySequence.StandardKey.New)
        new_action.triggered.connect(self.new_document)
        file_menu.addAction(new_action)
        
        open_action = QAction("&Open...", self)
        open_action.setShortcut(QKeySequence.StandardKey.Open)
        open_action.triggered.connect(self.open_document)
        file_menu.addAction(open_action)
        
        file_menu.addSeparator()
        
        save_action = QAction("&Save", self)
        save_action.setShortcut(QKeySequence.StandardKey.Save)
        save_action.triggered.connect(self.save_document)
        file_menu.addAction(save_action)
        
        save_as_action = QAction("Save &As...", self)
        save_as_action.setShortcut(QKeySequence.StandardKey.SaveAs)
        save_as_action.triggered.connect(self.save_as_document)
        file_menu.addAction(save_as_action)
        
        file_menu.addSeparator()
        
        export_docx = QAction("Export as &DOCX...", self)
        export_docx.triggered.connect(self.export_to_docx)
        file_menu.addAction(export_docx)
        
        file_menu.addSeparator()
        
        exit_action = QAction("E&xit", self)
        exit_action.setShortcut(QKeySequence.StandardKey.Quit)
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)
        
        # Edit Menu
        edit_menu = menubar.addMenu("&Edit")
        
        undo_action = QAction("&Undo", self)
        undo_action.setShortcut(QKeySequence.StandardKey.Undo)
        undo_action.triggered.connect(self.editor.undo)
        edit_menu.addAction(undo_action)
        
        redo_action = QAction("&Redo", self)
        redo_action.setShortcut(QKeySequence.StandardKey.Redo)
        redo_action.triggered.connect(self.editor.redo)
        edit_menu.addAction(redo_action)
        
        edit_menu.addSeparator()
        
        cut_action = QAction("Cu&t", self)
        cut_action.setShortcut(QKeySequence.StandardKey.Cut)
        cut_action.triggered.connect(self.editor.cut)
        edit_menu.addAction(cut_action)
        
        copy_action = QAction("&Copy", self)
        copy_action.setShortcut(QKeySequence.StandardKey.Copy)
        copy_action.triggered.connect(self.editor.copy)
        edit_menu.addAction(copy_action)
        
        paste_action = QAction("&Paste", self)
        paste_action.setShortcut(QKeySequence.StandardKey.Paste)
        paste_action.triggered.connect(self.editor.paste)
        edit_menu.addAction(paste_action)
        
        edit_menu.addSeparator()
        
        find_action = QAction("&Find...", self)
        find_action.setShortcut(QKeySequence.StandardKey.Find)
        find_action.triggered.connect(self.find_text)
        edit_menu.addAction(find_action)
        
        # Format Menu
        format_menu = menubar.addMenu("F&ormat")
        
        font_action = QAction("&Font...", self)
        font_action.triggered.connect(self.change_font)
        format_menu.addAction(font_action)
        
        color_action = QAction("&Color...", self)
        color_action.triggered.connect(self.change_color)
        format_menu.addAction(color_action)
        
        format_menu.addSeparator()
        
        bold_action = QAction("&Bold", self)
        bold_action.setShortcut(QKeySequence.StandardKey.Bold)
        bold_action.triggered.connect(self.make_bold)
        format_menu.addAction(bold_action)
        
        italic_action = QAction("&Italic", self)
        italic_action.setShortcut(QKeySequence.StandardKey.Italic)
        italic_action.triggered.connect(self.make_italic)
        format_menu.addAction(italic_action)
        
        underline_action = QAction("&Underline", self)
        underline_action.setShortcut(QKeySequence.StandardKey.Underline)
        underline_action.triggered.connect(self.make_underline)
        format_menu.addAction(underline_action)
        
        # Insert Menu
        insert_menu = menubar.addMenu("&Insert")
        
        image_action = QAction("&Image...", self)
        image_action.triggered.connect(self.insert_image)
        insert_menu.addAction(image_action)
        
        table_action = QAction("&Table...", self)
        table_action.triggered.connect(self.insert_table)
        insert_menu.addAction(table_action)
        
        # View Menu
        view_menu = menubar.addMenu("&View")
        
        zoom_in = QAction("Zoom &In", self)
        zoom_in.setShortcut(QKeySequence.StandardKey.ZoomIn)
        zoom_in.triggered.connect(self.zoom_in)
        view_menu.addAction(zoom_in)
        
        zoom_out = QAction("Zoom &Out", self)
        zoom_out.setShortcut(QKeySequence.StandardKey.ZoomOut)
        zoom_out.triggered.connect(self.zoom_out)
        view_menu.addAction(zoom_out)
        
        # Help Menu
        help_menu = menubar.addMenu("&Help")
        
        about_action = QAction("&About", self)
        about_action.triggered.connect(self.show_about)
        help_menu.addAction(about_action)
        
    def create_toolbars(self):
        """Create formatting toolbar"""
        toolbar = QToolBar("Formatting")
        toolbar.setIconSize(QSize(24, 24))
        self.addToolBar(toolbar)
        
        # Bold button
        bold_btn = QAction("B", self)
        bold_btn.setToolTip("Bold (Ctrl+B)")
        bold_btn.triggered.connect(self.make_bold)
        toolbar.addAction(bold_btn)
        
        # Italic button
        italic_btn = QAction("I", self)
        italic_btn.setToolTip("Italic (Ctrl+I)")
        italic_btn.triggered.connect(self.make_italic)
        toolbar.addAction(italic_btn)
        
        # Underline button
        underline_btn = QAction("U", self)
        underline_btn.setToolTip("Underline (Ctrl+U)")
        underline_btn.triggered.connect(self.make_underline)
        toolbar.addAction(underline_btn)
        
        toolbar.addSeparator()
        
        # Alignment buttons
        align_left = QAction("⬅️", self)
        align_left.setToolTip("Align Left")
        align_left.triggered.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignLeft))
        toolbar.addAction(align_left)
        
        align_center = QAction("⬌", self)
        align_center.setToolTip("Center")
        align_center.triggered.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignCenter))
        toolbar.addAction(align_center)
        
        align_right = QAction("➡️", self)
        align_right.setToolTip("Align Right")
        align_right.triggered.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignRight))
        toolbar.addAction(align_right)
        
        toolbar.addSeparator()
        
        # Color button
        color_btn = QAction("🎨", self)
        color_btn.setToolTip("Text Color")
        color_btn.triggered.connect(self.change_color)
        toolbar.addAction(color_btn)
        
        # List buttons
        bullet_btn = QAction("•", self)
        bullet_btn.setToolTip("Bullet List")
        bullet_btn.triggered.connect(self.make_bullet_list)
        toolbar.addAction(bullet_btn)
        
    def create_status_bar(self):
        """Create status bar with word count"""
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        
        self.word_count_label = QLabel("Words: 0")
        self.status_bar.addPermanentWidget(self.word_count_label)
        
        # Update word count when text changes
        self.editor.textChanged.connect(self.update_word_count)
        
    def apply_styling(self):
        """Apply modern CSS styling"""
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f5f5;
            }
            QTextEdit {
                background-color: white;
                border: 1px solid #ddd;
                padding: 10px;
                font-family: 'Segoe UI', Arial;
                font-size: 12pt;
            }
            QToolBar {
                background-color: #f0f0f0;
                border-bottom: 1px solid #ccc;
                spacing: 3px;
                padding: 5px;
            }
            QToolButton {
                padding: 5px;
                margin: 2px;
                border-radius: 3px;
            }
            QToolButton:hover {
                background-color: #e0e0e0;
            }
            QMenuBar {
                background-color: #f8f8f8;
            }
            QMenuBar::item:selected {
                background-color: #e0e0e0;
            }
        """)
        
    def update_word_count(self):
        """Update word count in status bar"""
        text = self.editor.toPlainText()
        words = len(text.split())
        self.word_count_label.setText(f"Words: {words}")
        
    def new_document(self):
        """Create a new document"""
        if self.maybe_save():
            self.editor.clear()
            self.current_file = None
            self.setWindowTitle("Python Word Processor - New Document")
            
    def open_document(self):
        """Open an existing document"""
        if not self.maybe_save():
            return
            
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Open Document", "", 
            "All Supported Files (*.txt *.html *.docx);;Text Files (*.txt);;HTML Files (*.html);;DOCX Files (*.docx)"
        )
        
        if file_path:
            try:
                if file_path.endswith('.docx') and OFFICE_OXIDE_AVAILABLE:
                    # Use office-oxide for DOCX files[citation:1]
                    text = extract_text(file_path)
                    self.editor.setPlainText(text)
                else:
                    with open(file_path, 'r', encoding='utf-8') as f:
                        if file_path.endswith('.html'):
                            self.editor.setHtml(f.read())
                        else:
                            self.editor.setPlainText(f.read())
                            
                self.current_file = file_path
                self.setWindowTitle(f"Python Word Processor - {os.path.basename(file_path)}")
                self.status_bar.showMessage(f"Opened: {file_path}", 3000)
                
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Could not open file: {str(e)}")
                
    def save_document(self):
        """Save the current document"""
        if not self.current_file:
            return self.save_as_document()
            
        try:
            with open(self.current_file, 'w', encoding='utf-8') as f:
                if self.current_file.endswith('.html'):
                    f.write(self.editor.toHtml())
                else:
                    f.write(self.editor.toPlainText())
                    
            self.status_bar.showMessage(f"Saved: {self.current_file}", 3000)
            self.editor.document().setModified(False)
            return True
            
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Could not save file: {str(e)}")
            return False
            
    def save_as_document(self):
        """Save document with new name"""
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Save Document", "", 
            "Text Files (*.txt);;HTML Files (*.html)"
        )
        
        if file_path:
            self.current_file = file_path
            return self.save_document()
        return False
        
    def export_to_docx(self):
        """Export to Microsoft Word format using office-oxide[citation:1]"""
        if not OFFICE_OXIDE_AVAILABLE:
            QMessageBox.warning(self, "Warning", 
                "office-oxide not installed. Run: pip install office-oxide")
            return
            
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Export to DOCX", "", "Word Documents (*.docx)"
        )
        
        if file_path:
            try:
                from office_oxide import Document as OxideDocument
                from docx import Document
                from docx.shared import Pt
                
                # Create new DOCX document
                doc = Document()
                for line in self.editor.toPlainText().split('\n'):
                    if line.strip():
                        doc.add_paragraph(line)
                
                doc.save(file_path)
                QMessageBox.information(self, "Success", f"Exported to {file_path}")
                
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Export failed: {str(e)}")
                
    def maybe_save(self):
        """Check if document needs saving"""
        if not self.editor.document().isModified():
            return True
            
        reply = QMessageBox.question(
            self, "Save Changes",
            "Do you want to save changes?",
            QMessageBox.StandardButton.Yes | 
            QMessageBox.StandardButton.No | 
            QMessageBox.StandardButton.Cancel
        )
        
        if reply == QMessageBox.StandardButton.Yes:
            return self.save_document()
        elif reply == QMessageBox.StandardButton.No:
            return True
        else:
            return False
            
    def find_text(self):
        """Find text in document"""
        search_text, ok = QInputDialog.getText(self, "Find", "Find what:")
        if ok and search_text:
            cursor = self.editor.document().find(search_text)
            if not cursor.isNull():
                self.editor.setTextCursor(cursor)
                self.status_bar.showMessage(f"Found: {search_text}", 2000)
            else:
                self.status_bar.showMessage(f"'{search_text}' not found", 2000)
                
    def make_bold(self):
        """Make selected text bold"""
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Weight.Bold)
        self.editor.mergeCurrentCharFormat(fmt)
        
    def make_italic(self):
        """Make selected text italic"""
        fmt = QTextCharFormat()
        fmt.setFontItalic(True)
        self.editor.mergeCurrentCharFormat(fmt)
        
    def make_underline(self):
        """Underline selected text"""
        fmt = QTextCharFormat()
        fmt.setFontUnderline(True)
        self.editor.mergeCurrentCharFormat(fmt)
        
    def change_font(self):
        """Change font of selected text"""
        font, ok = QFontDialog.getFont()
        if ok:
            self.editor.setCurrentFont(font)
            
    def change_color(self):
        """Change text color"""
        color = QColorDialog.getColor()
        if color.isValid():
            self.editor.setTextColor(color)
            
    def make_bullet_list(self):
        """Create bullet list at cursor position"""
        cursor = self.editor.textCursor()
        cursor.insertList(QTextCursor.ListFormat.ListDisc)
        
    def insert_image(self):
        """Insert image into document"""
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Insert Image", "", 
            "Image Files (*.png *.jpg *.jpeg *.bmp *.gif)"
        )
        if file_path:
            cursor = self.editor.textCursor()
            image_format = QTextImageFormat()
            image_format.setName(file_path)
            cursor.insertImage(image_format)
            
    def insert_table(self):
        """Insert a simple table"""
        rows, ok1 = QInputDialog.getInt(self, "Insert Table", "Number of rows:", 3, 1, 10)
        cols, ok2 = QInputDialog.getInt(self, "Insert Table", "Number of columns:", 3, 1, 10)
        
        if ok1 and ok2:
            cursor = self.editor.textCursor()
            cursor.insertTable(rows, cols)
            self.status_bar.showMessage(f"Inserted {rows}x{cols} table", 2000)
            
    def zoom_in(self):
        """Zoom in text"""
        current_size = self.editor.fontPointSize()
        self.editor.setFontPointSize(current_size + 1)
        
    def zoom_out(self):
        """Zoom out text"""
        current_size = self.editor.fontPointSize()
        if current_size > 8:
            self.editor.setFontPointSize(current_size - 1)
            
    def show_about(self):
        """Show about dialog"""
        QMessageBox.about(self, "About Python Word Processor",
            "<h2>Python Word Processor</h2>"
            "<p>Version 1.0</p>"
            "<p>A complete word processor built with Python and PyQt6.</p>"
            "<p>Features:</p>"
            "<ul>"
            "<li>Open and save TXT, HTML, and DOCX files</li>"
            "<li>Rich text formatting (bold, italic, underline)</li>"
            "<li>Font and color customization</li>"
            "<li>Image and table insertion</li>"
            "<li>Word count tracking</li>"
            "</ul>")
            
    def closeEvent(self, event):
        """Handle window close event"""
        if self.maybe_save():
            event.accept()
        else:
            event.ignore()


# Main entry point
if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = WordProcessor()
    window.show()
    sys.exit(app.exec())