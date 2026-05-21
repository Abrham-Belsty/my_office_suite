"""
Complete Spreadsheet - Microsoft Excel Clone
Supports: XLSX, CSV files with formulas and data
"""

import sys
import os
from PyQt6.QtWidgets import (
    QMainWindow, QApplication, QTableWidget, QTableWidgetItem,
    QToolBar, QFileDialog, QMessageBox, QStatusBar, QLabel,
    QVBoxLayout, QWidget, QHeaderView, QLineEdit, QPushButton, QHBoxLayout
)
from PyQt6.QtGui import QAction, QFont, QColor
from PyQt6.QtCore import Qt

# Try to import pandas for Excel support
try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False
    print("pandas not installed. Run: pip install pandas openpyxl")


class Spreadsheet(QMainWindow):
    """Complete Spreadsheet application with Excel file support"""
    
    def __init__(self):
        super().__init__()
        self.current_file = None
        self.data = []  # Store spreadsheet data
        self.init_ui()
        
    def init_ui(self):
        """Initialize the user interface"""
        self.setWindowTitle("Python Spreadsheet")
        self.setGeometry(100, 100, 1200, 700)
        
        # Create central widget with layout
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)
        
        # Formula bar
        formula_layout = QHBoxLayout()
        formula_layout.addWidget(QLabel("fx:"))
        self.formula_bar = QLineEdit()
        self.formula_bar.setPlaceholderText("Enter formula or value...")
        self.formula_bar.returnPressed.connect(self.apply_formula)
        formula_layout.addWidget(self.formula_bar)
        layout.addLayout(formula_layout)
        
        # Table widget
        self.table = QTableWidget(100, 26)  # 100 rows, 26 columns (A-Z)
        self.table.setHorizontalHeaderLabels([chr(65 + i) for i in range(26)])
        self.table.verticalHeader().setDefaultSectionSize(25)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.cellClicked.connect(self.on_cell_clicked)
        self.table.cellChanged.connect(self.on_cell_changed)
        layout.addWidget(self.table)
        
        # Setup menus
        self.create_menus()
        self.create_toolbars()
        self.create_status_bar()
        
        # Apply styling
        self.apply_styling()
        
        # Initialize empty data
        self.clear_data()
        
    def create_menus(self):
        """Create menu bar"""
        menubar = self.menuBar()
        
        # File Menu
        file_menu = menubar.addMenu("&File")
        
        new_action = QAction("&New", self)
        new_action.setShortcut("Ctrl+N")
        new_action.triggered.connect(self.new_spreadsheet)
        file_menu.addAction(new_action)
        
        open_action = QAction("&Open...", self)
        open_action.setShortcut("Ctrl+O")
        open_action.triggered.connect(self.open_file)
        file_menu.addAction(open_action)
        
        file_menu.addSeparator()
        
        save_action = QAction("&Save", self)
        save_action.setShortcut("Ctrl+S")
        save_action.triggered.connect(self.save_file)
        file_menu.addAction(save_action)
        
        save_as_action = QAction("Save &As...", self)
        save_as_action.setShortcut("Ctrl+Shift+S")
        save_as_action.triggered.connect(self.save_as_file)
        file_menu.addAction(save_as_action)
        
        file_menu.addSeparator()
        
        export_excel = QAction("Export as &Excel...", self)
        export_excel.triggered.connect(self.export_to_excel)
        file_menu.addAction(export_excel)
        
        file_menu.addSeparator()
        
        exit_action = QAction("E&xit", self)
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)
        
        # Edit Menu
        edit_menu = menubar.addMenu("&Edit")
        
        clear_action = QAction("&Clear All", self)
        clear_action.triggered.connect(self.clear_all)
        edit_menu.addAction(clear_action)
        
    def create_toolbars(self):
        """Create toolbar with common actions"""
        toolbar = QToolBar("Tools")
        self.addToolBar(toolbar)
        
        # Basic operations
        new_btn = QAction("📄 New", self)
        new_btn.triggered.connect(self.new_spreadsheet)
        toolbar.addAction(new_btn)
        
        open_btn = QAction("📂 Open", self)
        open_btn.triggered.connect(self.open_file)
        toolbar.addAction(open_btn)
        
        save_btn = QAction("💾 Save", self)
        save_btn.triggered.connect(self.save_file)
        toolbar.addAction(save_btn)
        
        toolbar.addSeparator()
        
        # Formatting
        bold_btn = QAction("B", self)
        bold_btn.triggered.connect(self.make_bold)
        toolbar.addAction(bold_btn)
        
    def create_status_bar(self):
        """Create status bar"""
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        
        self.cell_info = QLabel("Cell: ")
        self.status_bar.addPermanentWidget(self.cell_info)
        
    def apply_styling(self):
        """Apply CSS styling"""
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f5f5;
            }
            QTableWidget {
                gridline-color: #ddd;
                font-family: 'Segoe UI', Arial;
                font-size: 11pt;
            }
            QTableWidget::item:selected {
                background-color: #cce8ff;
            }
            QHeaderView::section {
                background-color: #f0f0f0;
                padding: 5px;
                border: 1px solid #ddd;
                font-weight: bold;
            }
            QLineEdit {
                padding: 5px;
                font-family: monospace;
                font-size: 11pt;
                border: 1px solid #ccc;
                border-radius: 3px;
            }
        """)
        
    def clear_data(self):
        """Clear all spreadsheet data"""
        for row in range(self.table.rowCount()):
            for col in range(self.table.columnCount()):
                self.table.setItem(row, col, QTableWidgetItem(""))
                
    def clear_all(self):
        """Clear all cells"""
        reply = QMessageBox.question(self, "Clear All", 
            "Clear all cells? This cannot be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        
        if reply == QMessageBox.StandardButton.Yes:
            self.clear_data()
            self.status_bar.showMessage("Cleared all cells", 2000)
            
    def new_spreadsheet(self):
        """Create new spreadsheet"""
        if self.maybe_save():
            self.clear_data()
            self.current_file = None
            self.setWindowTitle("Python Spreadsheet - New")
            
    def open_file(self):
        """Open CSV or Excel file"""
        if not self.maybe_save():
            return
            
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Open File", "",
            "All Supported (*.csv *.xlsx *.xls);;CSV Files (*.csv);;Excel Files (*.xlsx *.xls)"
        )
        
        if file_path:
            try:
                if file_path.endswith('.csv'):
                    df = pd.read_csv(file_path)
                elif file_path.endswith(('.xlsx', '.xls')):
                    if not PANDAS_AVAILABLE:
                        raise ImportError("pandas not installed")
                    df = pd.read_excel(file_path)
                else:
                    raise ValueError("Unsupported file type")
                    
                # Load data into table
                self.load_dataframe(df)
                self.current_file = file_path
                self.setWindowTitle(f"Python Spreadsheet - {os.path.basename(file_path)}")
                self.status_bar.showMessage(f"Opened: {file_path}", 3000)
                
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Could not open file: {str(e)}")
                
    def load_dataframe(self, df):
        """Load pandas DataFrame into table"""
        self.table.setRowCount(max(len(df), 100))
        self.table.setColumnCount(max(len(df.columns), 26))
        
        # Set headers
        headers = [str(col) for col in df.columns]
        self.table.setHorizontalHeaderLabels(headers)
        
        # Load data
        for row in range(min(len(df), 100)):
            for col in range(min(len(df.columns), 26)):
                value = df.iloc[row, col]
                item = QTableWidgetItem(str(value))
                self.table.setItem(row, col, item)
                
    def save_file(self):
        """Save current file"""
        if not self.current_file:
            return self.save_as_file()
            
        return self.export_to_format(self.current_file)
        
    def save_as_file(self):
        """Save with new name"""
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Save File", "",
            "CSV Files (*.csv);;Excel Files (*.xlsx)"
        )
        
        if file_path:
            self.current_file = file_path
            return self.export_to_format(file_path)
        return False
        
    def export_to_format(self, file_path):
        """Export to specified format"""
        try:
            # Collect data from table
            data = []
            for row in range(self.table.rowCount()):
                row_data = []
                has_data = False
                for col in range(self.table.columnCount()):
                    item = self.table.item(row, col)
                    value = item.text() if item else ""
                    if value:
                        has_data = True
                    row_data.append(value)
                if has_data:
                    data.append(row_data)
                    
            if not data:
                data = [["" for _ in range(self.table.columnCount())]]
                
            # Create DataFrame
            df = pd.DataFrame(data)
            
            # Export based on extension
            if file_path.endswith('.csv'):
                df.to_csv(file_path, index=False, header=False)
            elif file_path.endswith('.xlsx'):
                df.to_excel(file_path, index=False, header=False)
            else:
                df.to_csv(file_path + '.csv', index=False, header=False)
                
            self.status_bar.showMessage(f"Saved: {file_path}", 3000)
            return True
            
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Save failed: {str(e)}")
            return False
            
    def export_to_excel(self):
        """Export to Excel format"""
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Export to Excel", "",
            "Excel Files (*.xlsx)"
        )
        
        if file_path:
            self.export_to_format(file_path)
            
    def maybe_save(self):
        """Check if save is needed"""
        # For simplicity, always return True
        # In production, track modifications
        return True
        
    def on_cell_clicked(self, row, col):
        """Handle cell click - update formula bar"""
        item = self.table.item(row, col)
        value = item.text() if item else ""
        self.formula_bar.setText(value)
        self.cell_info.setText(f"Cell: {chr(65 + col)}{row + 1}")
        
    def on_cell_changed(self, row, col):
        """Handle cell edit"""
        item = self.table.item(row, col)
        if item:
            self.status_bar.showMessage(f"Updated {chr(65 + col)}{row + 1}", 2000)
            
    def apply_formula(self):
        """Apply formula from formula bar to selected cell"""
        current = self.table.currentCell()
        if current:
            row, col = current
            formula = self.formula_bar.text()
            
            # Basic formula evaluation
            if formula.startswith('='):
                try:
                    # Very basic formula support
                    result = eval(formula[1:], {"__builtins__": {}})
                    self.table.setItem(row, col, QTableWidgetItem(str(result)))
                except:
                    self.table.setItem(row, col, QTableWidgetItem(formula))
            else:
                self.table.setItem(row, col, QTableWidgetItem(formula))
                
    def make_bold(self):
        """Make selected cell text bold"""
        current = self.table.currentItem()
        if current:
            font = QFont()
            font.setBold(True)
            current.setFont(font)


# Main entry point
if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = Spreadsheet()
    window.show()
    sys.exit(app.exec())