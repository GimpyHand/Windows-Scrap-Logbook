import os
import pandas as pd
import shutil
import sqlite3
import sys
import threading
import warnings
from PyQt5.QtCore import Qt, QTimer, pyqtSignal, QAbstractTableModel, QModelIndex, QDate
from PyQt5.QtGui import QIcon
from PyQt5.QtWidgets import (QApplication, QWidget, QMainWindow, QVBoxLayout, QHBoxLayout, QGridLayout, QLabel,
                             QLineEdit, QPushButton, QMessageBox, QComboBox, QFrame, QTableView, QCompleter,
                             QProgressBar, QHeaderView, QFileDialog, QDialog, QCheckBox, QDialogButtonBox, QDateEdit)
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from zipfile import BadZipFile
from pathlib import Path
from sqlalchemy.exc import SQLAlchemyError

# Import the database configuration module
import db_config

# Suppress warnings from openpyxl to avoid cluttering the console with non-critical messages
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Define file paths for the application
# These paths point to directories and files used for data storage and logging
# Using Path objects for more robust path handling
from pathlib import Path

# Utility to locate resource files both in development and when bundled by PyInstaller

def resource_path(relative_path: str) -> str:
    """
    Get absolute path to resource, works for dev and for PyInstaller bundles.
    """
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = getattr(sys, '_MEIPASS')  # type: ignore[attr-defined]
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)

# Base network paths
ENGINE_SERVICES_BASE = Path(r'X:\ENGINE SERVICES')
AEROSPACE_BASE = Path(r'X:\AEROSPACE')

# Derived paths
source_dir = ENGINE_SERVICES_BASE / '02 Work Orders'  # Directory to scan for Excel files
destination_dir = ENGINE_SERVICES_BASE / 'Scrap Log Files'  # Directory to copy processed Excel files
log_file_path = ENGINE_SERVICES_BASE / 'Scrap Log Files' / 'processed_directories.log'  # Log file to track processed directories

# Convert Path objects to strings for compatibility with existing code
source_dir = str(source_dir)
destination_dir = str(destination_dir)
log_file_path = str(log_file_path)

# Initialize the database using the configuration module
# This supports both SQLite and MySQL backends
db_engine = db_config.init_db()

# For backward compatibility, get the database file path from the configuration
# This is used by functions that still use direct SQLite connections
db_file_path = db_config.DatabaseConfig.SQLITE_PATH
if not db_file_path:
    db_file_path = str(AEROSPACE_BASE / 'Aerospace YWG Scrap Parts Logbook' / 'scrap_logbook.db')

# Use the thread lock from the db_config module for consistency
db_lock = db_config.db_lock

def enable_wal_mode(db_file_path):
    """
    Enable SQLite Write-Ahead Logging (WAL) mode for the database.
    WAL mode improves performance by allowing concurrent reads and writes.
    """
    with sqlite3.connect(db_file_path) as conn:
        conn.execute('PRAGMA journal_mode=WAL;')

def check_network_paths():
    """
    Check if the network paths are accessible.
    Returns a dictionary with the status of each path.

    This function helps diagnose issues with network connectivity or drive mapping.
    """
    paths_to_check = {
        "ENGINE_SERVICES_BASE": str(ENGINE_SERVICES_BASE),
        "source_dir": source_dir,
        "destination_dir": destination_dir,
        "log_file_path_dir": os.path.dirname(log_file_path),
        "AEROSPACE_BASE": str(AEROSPACE_BASE),
        "db_file_path_dir": os.path.dirname(db_file_path)
    }

    results = {}

    for name, path in paths_to_check.items():
        try:
            exists = os.path.exists(path)
            if exists:
                # If it exists, check if it's a directory and if we can list its contents
                if os.path.isdir(path):
                    try:
                        # Try to list directory contents
                        os.listdir(path)
                        access = "Read access OK"
                    except PermissionError:
                        access = "EXISTS but NO READ ACCESS"
                    except Exception as e:
                        access = f"EXISTS but ERROR: {str(e)}"
                else:
                    access = "EXISTS (file)"
            else:
                access = "DOES NOT EXIST"

            results[name] = {
                "path": path,
                "exists": exists,
                "access": access
            }
        except Exception as e:
            results[name] = {
                "path": path,
                "exists": "ERROR",
                "access": f"ERROR checking path: {str(e)}"
            }

    return results

class ExportDialog(QDialog):
    """
    A dialog window for configuring CSV export options.
    Allows the user to select columns to export and apply filters (e.g., date range, source).
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Export Options")  # Set the title of the dialog
        self.setGeometry(100, 100, 400, 600)  # Set the dialog window size and position
        self.layout = QVBoxLayout(self)  # Create a vertical layout for the dialog

        # Column selection section
        self.column_group = QVBoxLayout()  # Layout to hold column selection checkboxes
        self.layout.addWidget(QLabel("Select Columns to Export:"))  # Label for the section
        self.column_checkboxes = {}  # Dictionary to store checkboxes for each column
        # List of display names for columns in the UI
        columns = ["Date", "Source", "Work Order", "Part Number", "Part Description", "Serial Number", "Initials", "Remarks"]
        # Corresponding database column names
        self.db_columns = ["date", "source", "wo", "part_number", "part_description", "serial_number", "initials", "remarks"]
        # Create a checkbox for each column, default to checked
        for col in columns:
            checkbox = QCheckBox(col, self)
            checkbox.setChecked(True)
            self.column_checkboxes[col] = checkbox
            self.column_group.addWidget(checkbox)
        self.layout.addLayout(self.column_group)

        # Filter options section
        self.filter_group = QGridLayout()  # Grid layout for filter inputs
        self.layout.addWidget(QLabel("Filter Options:"))  # Label for the section

        # Start Date filter
        self.filter_group.addWidget(QLabel("Start Date:"), 0, 0)
        self.start_date = QDateEdit(self)
        self.start_date.setCalendarPopup(True)  # Show a calendar popup for date selection
        self.start_date.setDate(QDate.currentDate().addMonths(-1))  # Default to 1 month ago
        self.filter_group.addWidget(self.start_date, 0, 1)

        # End Date filter
        self.filter_group.addWidget(QLabel("End Date:"), 1, 0)
        self.end_date = QDateEdit(self)
        self.end_date.setCalendarPopup(True)
        self.end_date.setDate(QDate.currentDate())  # Default to today
        self.filter_group.addWidget(self.end_date, 1, 1)

        # Source filter
        self.filter_group.addWidget(QLabel("Source:"), 2, 0)
        self.source_combo = QComboBox(self)
        self.source_combo.addItems(["All", "WPG MRO", "LAF MRO", "WPG ES", "LAF ES"])  # Available source options
        self.filter_group.addWidget(self.source_combo, 2, 1)

        # Part Number filter
        self.filter_group.addWidget(QLabel("Part Number:"), 3, 0)
        self.part_number = QLineEdit(self)
        self.filter_group.addWidget(self.part_number, 3, 1)

        # Serial Number filter
        self.filter_group.addWidget(QLabel("Serial Number:"), 4, 0)
        self.serial_number = QLineEdit(self)
        self.filter_group.addWidget(self.serial_number, 4, 1)

        # Initials filter
        self.filter_group.addWidget(QLabel("Initials:"), 5, 0)
        self.initials = QLineEdit(self)
        self.filter_group.addWidget(self.initials, 5, 1)

        self.layout.addLayout(self.filter_group)

        # Add OK and Cancel buttons to confirm or cancel the dialog
        self.button_box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.button_box.accepted.connect(self.accept)
        self.button_box.rejected.connect(self.reject)
        self.layout.addWidget(self.button_box)

    def get_selected_columns(self):
        """
        Get the list of database column names selected for export.
        Returns a list of column names based on checked checkboxes.
        """
        return [self.db_columns[i] for i, col in enumerate(self.column_checkboxes) if
                self.column_checkboxes[col].isChecked()]

    def get_filters(self):
        """
        Get the filter values entered by the user.
        Returns a dictionary of filter criteria (e.g., start_date, source).
        """
        filters = {}
        start_date = self.start_date.date().toString("yyyy-MM-dd")
        end_date = self.end_date.date().toString("yyyy-MM-dd")
        if start_date:
            filters['start_date'] = start_date
        if end_date:
            filters['end_date'] = end_date
        if self.source_combo.currentText() != "All":
            filters['source'] = self.source_combo.currentText()
        if self.part_number.text().strip():
            filters['part_number'] = self.part_number.text().strip()
        if self.serial_number.text().strip():
            filters['serial_number'] = self.serial_number.text().strip()
        if self.initials.text().strip():
            filters['initials'] = self.initials.text().strip()
        return filters

class ScrapLogbookModel(QAbstractTableModel):
    """
    A custom table model for displaying scrap log data in the QTableView.
    Implements lazy loading of data from the SQLite database in chunks for efficiency.
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        # Define the column headers for the table
        self.headers = ["Date", "Source", "Work Order", "Part Number", "Description", "Serial No.", "Initials", "Remarks"]
        # Corresponding database column names
        self.column_keys = ["date", "source", "wo", "part_number", "part_description", "serial_number", "initials", "remarks"]
        self.data_cache = []  # Cache for loaded data rows
        self.total_records = 0  # Total number of records in the database
        self.chunk_size = 200  # Number of records to load per chunk
        self.filter_source = "All"  # Current source filter
        self.search_text = ""  # Current search text

    def rowCount(self, index=QModelIndex()):
        """
        Return the total number of rows in the table.
        This is the total number of records matching the current filters.
        """
        return self.total_records

    def columnCount(self, index=QModelIndex()):
        """
        Return the number of columns in the table.
        Matches the number of headers defined.
        """
        return len(self.headers)

    def data(self, index, role=Qt.DisplayRole):
        """
        Provide data for a given cell in the table.
        Loads data chunks as needed if the requested row isn't in the cache.
        """
        if not index.isValid():
            return None
        if role == Qt.DisplayRole:
            row = index.row()
            col = index.column()
            self.fetch_data_if_needed(row)  # Load data chunk if necessary
            if row < len(self.data_cache):
                return str(self.data_cache[row][self.column_keys[col]] or "")
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        """
        Provide header data for the table.
        Returns the column header names for horizontal orientation.
        """
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return self.headers[section]
        return super().headerData(section, orientation, role)

    def fetch_data_if_needed(self, row):
        """
        Check if the requested row is in the cache; if not, load the appropriate chunk.
        """
        if row >= len(self.data_cache) and row < self.total_records:
            self.load_data_chunk(row)

    def load_data_chunk(self, start_row):
        """
        Load a chunk of data from the database starting at the specified row.
        Uses the current filter and search criteria to query the database.
        Uses SQLAlchemy for database access with fallback to SQLite.
        """
        offset = (start_row // self.chunk_size) * self.chunk_size

        try:
            # Get a database session
            session = db_config.get_session()

            # Start building the query
            query = session.query(
                db_config.ScrapLogbook.date,
                db_config.ScrapLogbook.source,
                db_config.ScrapLogbook.wo,
                db_config.ScrapLogbook.part_number,
                db_config.ScrapLogbook.part_description,
                db_config.ScrapLogbook.serial_number,
                db_config.ScrapLogbook.initials,
                db_config.ScrapLogbook.remarks
            )

            # Apply filters
            if self.filter_source != "All":
                query = query.filter(db_config.ScrapLogbook.source == self.filter_source)

            if self.search_text:
                # Search across all fields using LIKE for case-insensitive matching
                search_pattern = f"%{self.search_text.lower()}%"
                query = query.filter(
                    db_config.ScrapLogbook.date.ilike(search_pattern) |
                    db_config.ScrapLogbook.wo.ilike(search_pattern) |
                    db_config.ScrapLogbook.part_number.ilike(search_pattern) |
                    db_config.ScrapLogbook.part_description.ilike(search_pattern) |
                    db_config.ScrapLogbook.serial_number.ilike(search_pattern) |
                    db_config.ScrapLogbook.initials.ilike(search_pattern) |
                    db_config.ScrapLogbook.remarks.ilike(search_pattern)
                )

            # Order by date descending and apply pagination
            query = query.order_by(db_config.ScrapLogbook.date.desc())
            query = query.limit(self.chunk_size).offset(offset)

            # Execute the query
            result = query.all()

            # Close the session
            db_config.close_session(session)

            # Convert the result to dictionaries
            new_data = []
            for row in result:
                new_data.append({
                    'date': row.date,
                    'source': row.source,
                    'wo': row.wo,
                    'part_number': row.part_number,
                    'part_description': row.part_description,
                    'serial_number': row.serial_number,
                    'initials': row.initials,
                    'remarks': row.remarks
                })

            if offset + len(new_data) > len(self.data_cache):
                self.data_cache.extend(new_data)

        except SQLAlchemyError as e:
            print(f"Error loading data chunk: {str(e)}")
            # Fallback to SQLite for backward compatibility

            query = '''
                SELECT date, source, wo, part_number, part_description, serial_number, initials, remarks
                FROM scrap_logbook
            '''
            params = []
            conditions = []
            if self.filter_source != "All":
                conditions.append("source = ?")
                params.append(self.filter_source)
            if self.search_text:
                # Search across all fields using LIKE for case-insensitive matching
                conditions.append(
                    "(lower(date) LIKE ? OR lower(wo) LIKE ? OR lower(part_number) LIKE ? OR lower(part_description) LIKE ? OR lower(serial_number) LIKE ? OR lower(initials) LIKE ? OR lower(remarks) LIKE ?)")
                params.extend([f"%{self.search_text}%"] * 7)
            if conditions:
                query += " WHERE " + " AND ".join(conditions)
            query += " ORDER BY date DESC LIMIT ? OFFSET ?"
            params.extend([self.chunk_size, offset])

            with db_lock:
                with sqlite3.connect(db_file_path) as conn:
                    conn.row_factory = sqlite3.Row
                    cursor = conn.cursor()
                    cursor.execute(query, params)
                    new_data = cursor.fetchall()

            if offset + len(new_data) > len(self.data_cache):
                self.data_cache.extend([dict(row) for row in new_data])

    def update_data(self, filter_source="All", search_text=""):
        """
        Update the table data based on the current filter and search criteria.
        Refreshes the total record count and reloads the first chunk of data.
        Uses SQLAlchemy for database access with fallback to SQLite.
        """
        self.filter_source = filter_source
        self.search_text = search_text.lower()

        try:
            # Get a database session
            session = db_config.get_session()

            # Start building the query for counting records
            query = session.query(db_config.ScrapLogbook.id)

            # Apply filters
            if filter_source != "All":
                query = query.filter(db_config.ScrapLogbook.source == filter_source)

            if search_text:
                # Search across all fields using LIKE for case-insensitive matching
                search_pattern = f"%{self.search_text}%"
                query = query.filter(
                    db_config.ScrapLogbook.date.ilike(search_pattern) |
                    db_config.ScrapLogbook.wo.ilike(search_pattern) |
                    db_config.ScrapLogbook.part_number.ilike(search_pattern) |
                    db_config.ScrapLogbook.part_description.ilike(search_pattern) |
                    db_config.ScrapLogbook.serial_number.ilike(search_pattern) |
                    db_config.ScrapLogbook.initials.ilike(search_pattern) |
                    db_config.ScrapLogbook.remarks.ilike(search_pattern)
                )

            # Count the total records
            self.total_records = query.count()

            # Close the session
            db_config.close_session(session)

        except SQLAlchemyError as e:
            print(f"Error counting records: {str(e)}")
            # Fallback to SQLite for backward compatibility

            count_query = 'SELECT COUNT(*) FROM scrap_logbook'
            params = []
            conditions = []
            if filter_source != "All":
                conditions.append("source = ?")
                params.append(filter_source)
            if search_text:
                conditions.append(
                    "(lower(date) LIKE ? OR lower(wo) LIKE ? OR lower(part_number) LIKE ? OR lower(part_description) LIKE ? OR lower(serial_number) LIKE ? OR lower(initials) LIKE ? OR lower(remarks) LIKE ?)")
                params.extend([f"%{self.search_text}%"] * 7)
            if conditions:
                count_query += " WHERE " + " AND ".join(conditions)

            with db_lock:
                with sqlite3.connect(db_file_path) as conn:
                    cursor = conn.cursor()
                    cursor.execute(count_query, params)
                    self.total_records = cursor.fetchone()[0]

        # Clear the cache and reset the model
        self.data_cache.clear()
        self.beginResetModel()
        self.load_data_chunk(0)
        self.endResetModel()

class ScrapLogbook(QMainWindow):
    """
    The main application window for the Cadorath Aerospace Scrap Logbook.
    Provides a UI for entering, viewing, filtering, and exporting scrap log data.
    """
    progress_signal = pyqtSignal(int)  # Signal for updating the progress bar from a background thread

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Cadorath Aerospace Scrap Logbook")  # Set the window title
        self.setGeometry(280, 156, 1360, 768)  # Set the window size and position
        # Prefer .ico for Windows taskbar; fall back to PNG if needed
        icon_path = resource_path('app_icon.ico')
        if not os.path.exists(icon_path):
            icon_path = resource_path('Cadorath-Logo.png')
        self.setWindowIcon(QIcon(icon_path))  # Set the window icon

        # Apply stylesheet for consistent UI styling
        self.setStyleSheet("""
            QMainWindow { background-color: #f5f6f5; }
            QLabel { font-size: 12px; color: #333; }
            QLineEdit, QComboBox, QDateEdit {
                padding: 5px;
                border: 1px solid #ccc;
                border-radius: 4px;
                background-color: #fff;
            }
            QPushButton {
                padding: 5px 10px;
                background-color: #7399b1;
                color: white;
                border: none;
                border-radius: 4px;
            }
            QPushButton:hover { background-color: #005cb9; }
            QTableView {
                border: 1px solid #ddd;
                background-color: #fff;
                selection-background-color: #cce5ff;
            }
            QTableView::item:alternate { background-color: #e8f0fe; }
            QProgressBar {
                border: 1px solid #ccc;
                border-radius: 4px;
                text-align: center;
                color: #fff;
                font-size: 12px;
                font-weight: bold;
                background-color: #939597;
            }
            QProgressBar::chunk {
                background-color: #7399b1;
            }
            QDialog { background-color: #f5f6f5; }
            QCheckBox { color: #333; }
            #comboFilter {
                background-color: #FFFDE0;
            }
            #searchFilter {
                background-color: #FFFDE0;
            }
        """)

        # Set up the main layout for the window
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_layout = QVBoxLayout(self.central_widget)
        self.main_layout.setSpacing(10)

        # Form layout (top section) for user input fields
        self.form_layout = QGridLayout()
        self.form_layout.setSpacing(8)
        self.hbox_form_layout = QHBoxLayout()
        self.hbox_form_layout.addStretch(1)
        self.hbox_form_layout.addLayout(self.form_layout)
        self.hbox_form_layout.addStretch(1)
        self.main_layout.addLayout(self.hbox_form_layout)

        # Table frame (middle section) for displaying data
        self.table_frame = QFrame(self)
        self.table_layout = QVBoxLayout(self.table_frame)
        self.main_layout.addWidget(self.table_frame, stretch=1)

        # Status bar (bottom section) for displaying status information
        self.status_bar = QFrame(self)
        self.status_layout = QHBoxLayout(self.status_bar)
        self.main_layout.addWidget(self.status_bar)

        # Initialize UI components
        self.setup_form_elements()
        self.setup_status_bar()
        self.setup_table()

        # Initialize the database and load initial data
        self.initialize_db()
        self.table_model.update_data()

        # Set up a timer to refresh the data every 30 seconds
        self.timer = QTimer(self)
        self.timer.timeout.connect(self.refresh_data)
        self.timer.start(30000)

        # Ensure the destination directory exists
        self.ensure_destination_directory()

        # Check network path accessibility
        self.check_network_accessibility()

        # Start background processing
        self.start_background_processing()

    def start_background_processing(self):
        """
        Start a background thread to process Excel files from the source directory.
        The thread copies files to the destination directory and extracts data to the database.
        """
        self.progress_signal.connect(self.update_progress_bar)
        thread = threading.Thread(target=self.search_and_copy_files, args=(source_dir, destination_dir, log_file_path))
        thread.daemon = True  # Make the thread a daemon so it exits when the main application exits
        thread.start()

    def setup_form_elements(self):
        """
        Set up the form elements in the top section of the UI.
        Includes input fields, labels, and buttons for data entry and filtering.
        """
        # Date input field (required)
        self.label_date = QLabel("*Date:", self)
        self.label_date.setStyleSheet("color: #FF0000;")  # Red asterisk to indicate required field
        self.label_date.setToolTip("Enter date in YYYY-MM-DD format (required)")
        self.label_date.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_date, 0, 0)

        self.entry_date = QLineEdit(self)
        self.entry_date.setPlaceholderText("YYYY-MM-DD")
        self.form_layout.addWidget(self.entry_date, 0, 1)

        self.btn_date = QPushButton("📅", self)
        self.btn_date.clicked.connect(self.insert_current_date)
        self.btn_date.setToolTip("Insert today's date")
        self.form_layout.addWidget(self.btn_date, 0, 2)

        # Part Number input field (optional, with autocomplete)
        self.label_part_number = QLabel("*Part Number:", self)
        self.label_part_number.setToolTip("Enter part number (required)")
        self.label_part_number.setStyleSheet("color: #FF0000;")
        self.label_part_number.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_part_number, 1, 0)

        self.entry_part_number = QLineEdit(self)
        self.entry_part_number.textChanged.connect(self.update_part_description)
        self.form_layout.addWidget(self.entry_part_number, 1, 1)
        self.part_numbers = self.fetch_part_numbers()
        self.completer = QCompleter(self.part_numbers, self)
        self.entry_part_number.setCompleter(self.completer)

        # Part Description input field (auto-filled based on Part Number)
        self.label_part_description = QLabel("*Part Description:", self)
        self.label_part_description.setToolTip("Description auto-fills if part number exists")
        self.label_part_description.setStyleSheet("color: #FF0000;")
        self.label_part_description.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_part_description, 2, 0)

        self.entry_part_description = QLineEdit(self)
        self.form_layout.addWidget(self.entry_part_description, 2, 1)

        # Serial Number input field (optional)
        self.label_serial_number = QLabel("Serial Number:", self)
        self.label_serial_number.setToolTip("Serial number of the part (optional)")
        self.label_serial_number.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_serial_number, 3, 0)

        self.entry_serial_number = QLineEdit(self)
        self.form_layout.addWidget(self.entry_serial_number, 3, 1)

        # Work Order (W/O) input field (optional)
        self.label_wo = QLabel("W/O:", self)
        self.label_wo.setToolTip("Work Order number (optional)")
        self.label_wo.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_wo, 0, 3)

        self.entry_wo = QLineEdit(self)
        self.form_layout.addWidget(self.entry_wo, 0, 4)

        # Initials input field (required)
        self.label_initials = QLabel("*Initials:", self)
        self.label_initials.setStyleSheet("color: #FF0000;")
        self.label_initials.setToolTip("Your initials (required)")
        self.label_initials.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_initials, 1, 3)

        self.entry_initials = QLineEdit(self)
        self.form_layout.addWidget(self.entry_initials, 1, 4)

        # Source selection (required)
        self.label_source = QLabel("*Source:", self)
        self.label_source.setStyleSheet("color: #FF0000;")
        self.label_source.setToolTip("Select source location (required)")
        self.label_source.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_source, 2, 3)

        self.combo_source = QComboBox(self)
        self.combo_source.addItems(["WPG MRO", "LAF MRO"])
        self.form_layout.addWidget(self.combo_source, 2, 4)

        # Remarks input field (optional)
        self.label_remarks = QLabel("Remarks:", self)
        self.label_remarks.setToolTip("Additional notes (optional)")
        self.label_remarks.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_remarks, 3, 3)

        self.entry_remarks = QLineEdit(self)
        self.form_layout.addWidget(self.entry_remarks, 3, 4)

        # Submit button to save the form data
        self.btn_submit = QPushButton("Submit", self)
        self.btn_submit.clicked.connect(self.submit_data)
        self.btn_submit.setToolTip("Submit entry (Enter key)")
        self.btn_submit.setShortcut("Return")
        self.form_layout.addWidget(self.btn_submit, 5, 1)

        # Clear button to reset the form
        self.btn_clear = QPushButton("Clear", self)
        self.btn_clear.clicked.connect(self.clear_form)
        self.btn_clear.setToolTip("Clear all fields (Ctrl+C)")
        self.btn_clear.setShortcut("Ctrl+C")
        self.form_layout.addWidget(self.btn_clear, 5, 2)

        # Export button to export data to CSV
        self.btn_export = QPushButton("Export to CSV", self)
        self.btn_export.clicked.connect(self.export_data)
        self.btn_export.setToolTip("Export table data to CSV")
        self.form_layout.addWidget(self.btn_export, 5, 3)

        # Filter by Source dropdown
        self.label_filter = QLabel("Filter by Source:", self)
        self.label_filter.setToolTip("Filter table by source")
        self.label_filter.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_filter, 4, 0)

        self.combo_filter = QComboBox(self)
        self.combo_filter.setObjectName("comboFilter")
        self.combo_filter.addItems(["All", "WPG MRO", "LAF MRO", "WPG ES", "LAF ES"])
        self.combo_filter.currentIndexChanged.connect(self.apply_filters)
        self.form_layout.addWidget(self.combo_filter, 4, 1)

        # Search input field
        self.label_search = QLabel("Search:", self)
        self.label_search.setToolTip("Search table by any field")
        self.label_search.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.form_layout.addWidget(self.label_search, 4, 3)

        self.entry_search = QLineEdit(self)
        self.entry_search.setObjectName("searchFilter")
        self.entry_search.textChanged.connect(self.apply_filters)
        self.form_layout.addWidget(self.entry_search, 4, 4)

    def setup_status_bar(self):
        """
        Set up the status bar at the bottom of the UI.
        Displays the total record count, last updated time, data loading progress, and support contact.
        """
        self.lbl_record_count = QLabel("Total records: 0", self)
        self.status_layout.addWidget(self.lbl_record_count)
        self.status_layout.addStretch(1)

        self.lbl_last_updated = QLabel("Last updated: N/A", self)
        self.status_layout.addWidget(self.lbl_last_updated)
        self.lbl_last_updated.setAlignment(Qt.AlignRight | Qt.AlignVCenter)

        self.lbl_loading = QLabel("| Engine Shop Data Loading:", self)
        self.status_layout.addWidget(self.lbl_loading)
        self.lbl_loading.setAlignment(Qt.AlignRight | Qt.AlignVCenter)

        self.progress_bar = QProgressBar(self)
        self.progress_bar.setMaximum(100)
        self.progress_bar.setFixedWidth(150)
        self.status_layout.addWidget(self.progress_bar)

        self.lbl_email_link = QLabel(
            '<a href="mailto:alex.jessup@cadorath.com?subject=Scrap%20Log%20Issue">Contact Support</a>', self)
        self.lbl_email_link.setOpenExternalLinks(True)
        self.status_layout.addWidget(self.lbl_email_link)

    def setup_table(self):
        """
        Set up the table view for displaying scrap log data.
        Configures column widths and enables features like alternating row colors and sorting.
        """
        self.table_model = ScrapLogbookModel(self)
        self.table_view = QTableView(self)
        self.table_view.setModel(self.table_model)
        self.table_view.setAlternatingRowColors(True)  # Alternate row colors for readability
        self.table_view.setSortingEnabled(True)  # Enable sorting by clicking column headers
        self.table_view.horizontalHeader().setSectionResizeMode(QHeaderView.Fixed)
        # Set fixed column widths to match the layout in the UI
        self.table_view.setColumnWidth(0, 80)   # Date
        self.table_view.setColumnWidth(1, 80)   # Source
        self.table_view.setColumnWidth(2, 80)   # Work Order
        self.table_view.setColumnWidth(3, 125)  # Part Number
        self.table_view.setColumnWidth(4, 300)  # Description
        self.table_view.setColumnWidth(5, 120)  # Serial No.
        self.table_view.setColumnWidth(6, 50)   # Initials
        self.table_view.setColumnWidth(7, 430)  # Remarks
        self.table_layout.addWidget(self.table_view)

    def initialize_db(self):
        """
        Initialize the database.
        Tables are created automatically by SQLAlchemy if they don't exist.
        This method is kept for backward compatibility and to ensure the database is properly initialized.
        """
        try:
            # The database is already initialized in the global scope using db_config.init_db()
            # This creates the tables if they don't exist

            # For SQLite databases, we still want to enable WAL mode and optimize performance
            if db_config.DatabaseConfig.DB_TYPE.lower() == 'sqlite':
                with db_lock:
                    with sqlite3.connect(db_file_path) as conn:
                        # Optimize SQLite performance
                        conn.execute('PRAGMA synchronous = NORMAL;')
                        conn.execute('PRAGMA cache_size = -20000;')
                        conn.execute('PRAGMA journal_mode=WAL;')

                        # Create indexes on frequently queried columns for better performance
                        # These are in addition to the indexes created by SQLAlchemy
                        cursor = conn.cursor()
                        cursor.execute('CREATE INDEX IF NOT EXISTS idx_date ON scrap_logbook (date)')
                        cursor.execute('CREATE INDEX IF NOT EXISTS idx_part_number ON scrap_logbook (part_number)')
        except Exception as e:
            print(f"Error initializing database: {str(e)}")
            # Show error message to the user
            QMessageBox.critical(self, "Database Error",
                                f"Failed to initialize database: {str(e)}\n\n"
                                f"Please check your database configuration and try again.")

    def fetch_part_numbers(self):
        """
        Fetch a list of distinct part numbers from the database for autocomplete.
        Limits to 1000 to avoid performance issues with very large datasets.
        Uses SQLAlchemy for database access.
        """
        try:
            # Get a database session
            session = db_config.get_session()

            # Query distinct part numbers using SQLAlchemy
            result = session.query(db_config.ScrapLogbook.part_number).distinct().limit(1000).all()

            # Close the session
            db_config.close_session(session)

            # Return the part numbers as a list
            return [row[0] for row in result if row[0]]
        except SQLAlchemyError as e:
            print(f"Error fetching part numbers: {str(e)}")
            # Fallback to SQLite for backward compatibility
            with db_lock:
                with sqlite3.connect(db_file_path) as conn:
                    cursor = conn.cursor()
                    cursor.execute('SELECT DISTINCT part_number FROM scrap_logbook LIMIT 1000')
                    return [row[0] for row in cursor.fetchall()]

    def fetch_part_description(self, part_number):
        """
        Fetch the part description for a given part number from the database.
        Returns the first matching description or an empty string if none found.
        Uses SQLAlchemy for database access.
        """
        try:
            # Get a database session
            session = db_config.get_session()

            # Query part description using SQLAlchemy
            result = session.query(db_config.ScrapLogbook.part_description)\
                .filter(db_config.ScrapLogbook.part_number == part_number)\
                .limit(1)\
                .first()

            # Close the session
            db_config.close_session(session)

            # Return the part description or an empty string
            return result[0] if result else ""
        except SQLAlchemyError as e:
            print(f"Error fetching part description: {str(e)}")
            # Fallback to SQLite for backward compatibility
            with db_lock:
                with sqlite3.connect(db_file_path) as conn:
                    cursor = conn.cursor()
                    cursor.execute('SELECT part_description FROM scrap_logbook WHERE part_number = ? LIMIT 1',
                                  (part_number,))
                    result = cursor.fetchone()
                    return result[0] if result else ""

    def update_part_description(self):
        """
        Update the Part Description field when the Part Number changes.
        Fetches the description from the database and fills the field.
        """
        part_number = self.entry_part_number.text().strip()
        if part_number:
            part_description = self.fetch_part_description(part_number)
            self.entry_part_description.setText(part_description)

    def submit_data(self):
        """
        Submit the form data to the database.
        Validates required fields and date format before inserting the record.
        Uses SQLAlchemy for database access.
        """
        date = self.entry_date.text().strip()
        initials = self.entry_initials.text().strip().upper()
        serial_number = self.entry_serial_number.text().strip().upper()
        source = self.combo_source.currentText()
        part_number = self.entry_part_number.text().strip()
        part_description = self.entry_part_description.text().strip()

        # Validate required fields
        if not date or not initials or not source or not part_number or not part_description:
            missing_fields = []
            if not date: missing_fields.append("Date")
            if not initials: missing_fields.append("Initials")
            if not source: missing_fields.append("Source")
            if not part_number: missing_fields.append("Part Number")
            if not part_description: missing_fields.append("Part Description")
            QMessageBox.warning(self, "Missing Information", f"Please fill out: {', '.join(missing_fields)}")
            return

        # Validate date format
        try:
            datetime.strptime(date, '%Y-%m-%d')
        except ValueError:
            QMessageBox.warning(self, "Invalid Date", "Please use YYYY-MM-DD format.")
            return

        # Get current timestamp for the record
        date_time = datetime.now().strftime('%Y-%m-%d')
        wo = self.entry_wo.text().strip()
        part_number = self.entry_part_number.text().strip()
        part_description = self.entry_part_description.text().strip()
        remarks = self.entry_remarks.text().strip()

        try:
            # Get a database session
            session = db_config.get_session()

            # Create a new ScrapLogbook object
            new_record = db_config.ScrapLogbook(
                date=date_time,
                wo=wo,
                part_number=part_number,
                part_description=part_description,
                serial_number=serial_number,
                remarks=remarks,
                initials=initials,
                source=source
            )

            # Add the new record to the session
            session.add(new_record)

            # Commit the changes
            session.commit()

            # Close the session
            db_config.close_session(session)

            self.refresh_data()
            QMessageBox.information(self, "Success", "Data submitted successfully.")
            self.clear_form()

        except SQLAlchemyError as e:
            print(f"Error submitting data: {str(e)}")
            QMessageBox.warning(self, "Database Error", f"Failed to submit data: {str(e)}")

            # Fallback to SQLite for backward compatibility
            try:
                with db_lock:
                    with sqlite3.connect(db_file_path) as conn:
                        cursor = conn.cursor()
                        cursor.execute('''
                            INSERT INTO scrap_logbook (date, wo, part_number, part_description, serial_number, remarks, initials, source)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        ''', (date_time, wo, part_number, part_description, serial_number, remarks, initials, source))

                self.refresh_data()
                QMessageBox.information(self, "Success", "Data submitted successfully (using fallback method).")
                self.clear_form()
            except Exception as e2:
                print(f"Error in fallback submission: {str(e2)}")
                QMessageBox.critical(self, "Critical Database Error",
                                    f"Failed to submit data using both primary and fallback methods.\n\n"
                                    f"Error details: {str(e2)}")

    def refresh_data(self):
        """
        Refresh the table data based on the current filters and search text.
        Updates the record count and last updated timestamp.
        """
        self.table_model.update_data(self.combo_filter.currentText(), self.entry_search.text())
        self.update_record_count()
        self.lbl_last_updated.setText(f"Last updated: {datetime.now().strftime('%Y-%m-%d %I:%M %p')}")

    def apply_filters(self):
        """
        Apply the current filters and search text to refresh the table data.
        Triggered when the filter dropdown or search field changes.
        """
        self.refresh_data()

    def update_record_count(self):
        """
        Update the total record count displayed in the status bar.
        """
        self.lbl_record_count.setText(f"Total records: {self.table_model.total_records}")

    def clear_form(self):
        """
        Clear all input fields in the form to reset for a new entry.
        """
        self.entry_date.clear()
        self.entry_wo.clear()
        self.entry_part_number.clear()
        self.entry_part_description.clear()
        self.entry_serial_number.clear()
        self.entry_initials.clear()
        self.entry_remarks.clear()
        self.combo_source.setCurrentIndex(0)

    def insert_current_date(self):
        """
        Insert the current date into the Date field when the calendar button is clicked.
        """
        self.entry_date.setText(datetime.now().strftime('%Y-%m-%d'))

    def export_data(self):
        """
        Export the table data to a CSV file based on user-selected columns and filters.
        Uses pd.concat to combine chunks into a single DataFrame to avoid blank rows in the output.
        """
        export_dialog = ExportDialog(self)
        if export_dialog.exec_() != QDialog.Accepted:
            return  # User cancelled the dialog

        selected_columns = export_dialog.get_selected_columns()
        filters = export_dialog.get_filters()

        # Generate a default filename with the current date
        default_name = f"scrap_logbook_export_{datetime.now().strftime('%Y%m%d')}.csv"
        export_path, _ = QFileDialog.getSaveFileName(self, "Save CSV File",
                                                     os.path.join(Path.home(), "Desktop", default_name),
                                                     "CSV Files (*.csv)")
        if not export_path:
            return  # User cancelled the file dialog

        # Build the SQL query based on selected columns and filters
        query = f"SELECT {', '.join(selected_columns)} FROM scrap_logbook"
        params = []
        conditions = []

        if 'start_date' in filters:
            conditions.append("date >= ?")
            params.append(filters['start_date'] + " 00:00:00")
        if 'end_date' in filters:
            conditions.append("date <= ?")
            params.append(filters['end_date'] + " 23:59:59")
        if 'source' in filters:
            conditions.append("source = ?")
            params.append(filters['source'])
        if 'part_number' in filters:
            conditions.append("part_number LIKE ?")
            params.append(f"%{filters['part_number']}%")
        if 'serial_number' in filters:
            conditions.append("serial_number LIKE ?")
            params.append(f"%{filters['serial_number']}%")
        if 'initials' in filters:
            conditions.append("initials LIKE ?")
            params.append(f"%{filters['initials']}%")

        if conditions:
            query += " WHERE " + " AND ".join(conditions)

        # Fetch data and export to CSV
        with db_lock:
            with sqlite3.connect(db_file_path) as conn:
                # Use chunksize to manage memory for large datasets, but concatenate all chunks
                # into a single DataFrame to avoid blank rows in the CSV
                all_data = pd.concat(pd.read_sql_query(query, conn, params=params, chunksize=1000), ignore_index=True)
                try:
                    all_data.to_csv(export_path, index=False, encoding='utf-8')
                    QMessageBox.information(self, "Export Complete", f"Data exported to {export_path}")
                except Exception as e:
                    QMessageBox.critical(self, "Export Failed", f"Error exporting data: {str(e)}")

    def ensure_destination_directory(self):
        """
        Ensure the destination directory exists for storing processed Excel files.
        Creates the directory if it doesn't exist.
        """
        os.makedirs(destination_dir, exist_ok=True)

    def check_network_accessibility(self):
        """
        Check if all network paths are accessible.
        Displays a warning message if any paths are inaccessible.
        Logs detailed information about path accessibility.
        """
        # Check all network paths
        path_results = check_network_paths()

        # Log the results
        self.log_error("Network Path Accessibility Check:")
        for name, result in path_results.items():
            self.log_error(f"  {name}: {result['path']} - {result['access']}")

        # Check for any inaccessible paths
        inaccessible_paths = []
        for name, result in path_results.items():
            if "DOES NOT EXIST" in result['access'] or "NO READ ACCESS" in result['access'] or "ERROR" in result['access']:
                inaccessible_paths.append(f"{name}: {result['path']} - {result['access']}")

        # If any paths are inaccessible, show a warning message
        if inaccessible_paths:
            warning_message = "Warning: Some network paths are inaccessible:\n\n"
            warning_message += "\n".join(inaccessible_paths)
            warning_message += "\n\nThe application may not function correctly. Please check your network connections and drive mappings."

            QMessageBox.warning(self, "Network Path Warning", warning_message)

            # Log the warning
            self.log_error("WARNING: Inaccessible network paths detected!")

            # Special handling for source directory
            if any(name == "source_dir" for name, result in path_results.items() if "DOES NOT EXIST" in result['access'] or "NO READ ACCESS" in result['access']):
                self.log_error("CRITICAL: Source directory is inaccessible. Engine Services import will not work!")

    def is_complete(self, file_path):
        """
        Check if an Excel file is marked as "complete" in the WO Data sheet.
        Returns True if the file is complete, False otherwise.
        """
        try:
            workbook = load_workbook(file_path, data_only=True, read_only=True)
            if "WO Data" in workbook.sheetnames:
                sheet = workbook["WO Data"]
                return sheet["L2"].value and "complete" in sheet["L2"].value.lower()
        except (InvalidFileException, PermissionError, BadZipFile) as e:
            self.log_error(f"Error reading {file_path}: {e}")
        return False

    def extract_data(self, file_path):
        """
        Extract scrap data from an Excel file.
        Reads specific sheets and ranges to extract work order, part number, description, serial number, and remarks.
        """
        try:
            workbook = load_workbook(file_path, data_only=True, read_only=True)
            sheet_names = ["Scrap Part List", "Unserviceable Part List", "Unservicable Part List"]
            data = []

            for sheet_name in sheet_names:
                if sheet_name in workbook.sheetnames:
                    sheet = workbook[sheet_name]

                    # Get work order number - handle potential None or non-string values
                    wo = sheet["I3"].value
                    if wo is not None:
                        wo = str(wo)
                        wo = ''.join(filter(str.isdigit, wo))

                    # Keep the same ranges as they are specific to the format
                    ranges_to_check = [12, 43, 74]

                    for range_start in ranges_to_check:
                        for row in sheet.iter_rows(min_row=range_start, max_row=range_start + 19, min_col=3, max_col=7):
                            try:
                                # Safely extract cell values with better type handling
                                values = []
                                for cell in row:
                                    if cell.value is None:
                                        values.append("")
                                    else:
                                        # Convert to string and clean up
                                        value = str(cell.value).strip()
                                        values.append(value)

                                part_description, part_number, serial_number, qty, remarks = values

                                # More lenient validation - only require part number and serial number
                                if part_number and serial_number:
                                    # Clean up the data
                                    part_number = part_number.upper()
                                    serial_number = serial_number.upper()

                                    # Handle quantity and remarks
                                    if qty:
                                        qty = qty.strip()
                                    else:
                                        qty = "1"  # Default quantity if not specified

                                    # Format remarks with quantity
                                    if remarks:
                                        formatted_remarks = f"{remarks} (Qty: {qty})"
                                    else:
                                        formatted_remarks = f"Qty: {qty}"

                                    # Add the data tuple
                                    data.append((wo, part_number, part_description, serial_number, formatted_remarks))

                            except Exception as e:
                                # Log the specific row error but continue processing
                                self.log_error(f"Error processing row in {file_path} at range {range_start}: {str(e)}")
                                continue

            if not data:
                self.log_error(f"No valid data found in {file_path}")
            else:
                self.log_error(f"Successfully extracted {len(data)} records from {file_path}")

            return data

        except (InvalidFileException, PermissionError, BadZipFile) as e:
            self.log_error(f"Error reading {file_path}: {str(e)}")
        except Exception as e:
            self.log_error(f"Unexpected error processing {file_path}: {str(e)}")
        return []

    def insert_data_into_db(self, data):
        """
        Insert extracted data from Excel files into the database.
        Processes data in batches to optimize performance.
        """
        current_date = datetime.now().strftime('%Y-%m-%d')
        batch_size = 500
        with db_lock:
            with sqlite3.connect(db_file_path) as conn:
                cursor = conn.cursor()
                for i in range(0, len(data), batch_size):
                    batch = [(current_date, *entry, 'ES', 'WPG ES') for entry in data[i:i + batch_size]]
                    cursor.executemany('''
                        INSERT INTO scrap_logbook (date, wo, part_number, part_description, serial_number, remarks, initials, source)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    ''', batch)

    def search_and_copy_files(self, source_dir, destination_dir, log_file_path):
        """
        Background task to search for Excel files in the source directory, copy them to the destination,
        and extract data to the database. Updates the progress bar during processing.
        """
        # Check if source directory exists and is accessible
        if not os.path.exists(source_dir):
            self.log_error(f"ERROR: Source directory does not exist: {source_dir}")
            self.progress_signal.emit(100)  # Set progress to 100% to indicate completion
            return

        # Check if destination directory exists and is accessible
        if not os.path.exists(destination_dir):
            try:
                os.makedirs(destination_dir, exist_ok=True)
                self.log_error(f"Created destination directory: {destination_dir}")
            except Exception as e:
                self.log_error(f"ERROR: Cannot create destination directory: {destination_dir} - {str(e)}")
                self.progress_signal.emit(100)
                return

        # Check if log file directory exists
        log_dir = os.path.dirname(log_file_path)
        if not os.path.exists(log_dir):
            try:
                os.makedirs(log_dir, exist_ok=True)
                self.log_error(f"Created log directory: {log_dir}")
            except Exception as e:
                self.log_error(f"ERROR: Cannot create log directory: {log_dir} - {str(e)}")
                # Continue without log file

        # Load previously processed directories from the log file
        processed_dirs = set()
        if os.path.exists(log_file_path):
            try:
                with open(log_file_path, 'r') as log_file:
                    processed_dirs = set(log_file.read().splitlines())
            except Exception as e:
                self.log_error(f"ERROR: Cannot read log file: {log_file_path} - {str(e)}")
                # Continue with empty processed_dirs

        self.log_error(f"Starting import from {source_dir}")
        self.log_error(f"Destination directory: {destination_dir}")
        self.log_error(f"Log file: {log_file_path}")

        new_processed_dirs = set()

        try:
            # Count total directories for progress calculation
            total_dirs = sum(1 for _ in os.walk(source_dir))
            self.log_error(f"Found {total_dirs} directories to process")
        except Exception as e:
            self.log_error(f"ERROR: Cannot walk source directory: {source_dir} - {str(e)}")
            total_dirs = 1  # Set to 1 to avoid division by zero

        scanned_dirs = 0

        try:
            for root, _, files in os.walk(source_dir):
                folder_name = os.path.basename(root)
                self.log_error(f"Scanning directory: {folder_name}")

                if folder_name in processed_dirs:
                    self.log_error(f"Skipping previously processed directory: {folder_name}")
                    scanned_dirs += 1
                    progress = int((scanned_dirs / total_dirs) * 100) if total_dirs > 0 else 100
                    self.progress_signal.emit(progress)
                    continue

                try:
                    copied = False
                    excel_files = [f for f in files if f.endswith(('.xlsx', '.xlsm')) and not f.startswith('~$')]
                    self.log_error(f"Found {len(excel_files)} Excel files in {folder_name}")

                    for file in excel_files:
                        file_path = os.path.join(root, file)
                        try:
                            if self.is_complete(file_path):
                                new_file_name = f"{folder_name}_{file}"
                                destination_path = os.path.join(destination_dir, new_file_name)
                                shutil.copy(file_path, destination_path)
                                # Verify the copy succeeded before marking directory as processed
                                if os.path.exists(destination_path):
                                    self.log_error(f"Copied {file} to {destination_path}")
                                    copied = True
                                else:
                                    self.log_error(f"Copy verification failed for {file} to {destination_path}")

                                try:
                                    data = self.extract_data(file_path)
                                    if data:
                                        self.log_error(f"Extracted {len(data)} records from {file}")
                                        self.insert_data_into_db(data)
                                    else:
                                        self.log_error(f"No data extracted from {file}")
                                except Exception as e:
                                    self.log_error(f"Error extracting data from {file}: {str(e)}")
                            else:
                                self.log_error(f"File not marked as complete: {file}")
                        except Exception as e:
                            self.log_error(f"Error processing file {file}: {str(e)}")

                    if copied:
                        new_processed_dirs.add(folder_name)
                        self.log_error(f"Added {folder_name} to processed directories")

                    scanned_dirs += 1
                    progress = int((scanned_dirs / total_dirs) * 100) if total_dirs > 0 else 100
                    self.progress_signal.emit(progress)
                except PermissionError as e:
                    self.log_error(f"PermissionError: {e} - Skipping {folder_name}")
                except Exception as e:
                    self.log_error(f"Error: {e} - Skipping {folder_name}")
        except Exception as e:
            self.log_error(f"Critical error during directory walk: {str(e)}")

        # Update the log file with newly processed directories
        if new_processed_dirs:
            try:
                with open(log_file_path, 'a') as log_file:
                    for dir_name in new_processed_dirs:
                        log_file.write(f"{dir_name}\n")
                self.log_error(f"Updated log file with {len(new_processed_dirs)} new directories")
            except Exception as e:
                self.log_error(f"ERROR: Cannot update log file: {log_file_path} - {str(e)}")
        else:
            self.log_error("No new directories processed")

        self.progress_signal.emit(100)
        self.log_error("Import process completed")

    def update_progress_bar(self, value):
        """
        Update the progress bar value in the status bar.
        Called by the background thread via the progress_signal.
        """
        self.progress_bar.setValue(value)

    def log_error(self, message):
        """
        Log an error message to a file in the destination directory.
        Used for debugging issues during file processing.

        The log includes:
        - Timestamp (YYYY-MM-DD HH:MM:SS)
        - Message
        - For errors, includes the error type and traceback

        If the destination directory is not accessible, falls back to a local log file.
        """
        timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        log_entry = f"{timestamp} - {message}"

        # Try to log to the destination directory
        log_path = os.path.join(destination_dir, "scrap_log_errors.log")
        try:
            with open(log_path, 'a') as log_file:
                log_file.write(f"{log_entry}\n")
        except Exception as e:
            # If that fails, try to log to a local file
            try:
                local_log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scrap_log_errors_local.log")
                with open(local_log_path, 'a') as local_log:
                    # Log the original message
                    local_log.write(f"{log_entry}\n")
                    # Also log the error that prevented writing to the primary log
                    local_log.write(f"{timestamp} - ERROR: Could not write to primary log: {str(e)}\n")
            except Exception:
                # If all logging fails, print to console as a last resort
                print(f"CRITICAL: Logging failed - {log_entry}")

        # Also print to console for immediate feedback during development/debugging
        print(log_entry)

if __name__ == "__main__":
    """
    Entry point of the application.
    Initializes the database, creates the main window, and starts the application event loop.
    """
    enable_wal_mode(db_file_path)  # Enable WAL mode for the database

    # On Windows, set the AppUserModelID so the taskbar shows the correct icon and grouping
    if sys.platform == 'win32':
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('Cadorath.Aerospace.ScrapLogbook')
        except Exception:
            pass

    app = QApplication(sys.argv)  # Create the Qt application

    # Set application icon (prefer .ico). Use resource_path to work in both dev and PyInstaller builds.
    app_icon_path = resource_path('app_icon.ico')
    if not os.path.exists(app_icon_path):
        app_icon_path = resource_path('Cadorath-Logo.png')
    app.setWindowIcon(QIcon(app_icon_path))

    window = ScrapLogbook()  # Create the main window
    window.show()  # Show the main window
    sys.exit(app.exec_())  # Start the application event loop