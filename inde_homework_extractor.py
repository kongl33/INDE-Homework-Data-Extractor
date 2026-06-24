import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from datetime import datetime
import os
import re
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


# ── Color Palette ──────────────────────────────────────────────────────────────
# These color constants are used everywhere in the app to keep the design consistent.
# Naming them here once means we only have to change a color in one place.
COLOR_SIDEBAR          = "#1A2535"   # dark navy — the left sidebar background
COLOR_SIDEBAR_ITEM     = "#243040"   # slightly lighter navy — the file listbox background
COLOR_HEADER           = "#1E3A5F"   # deep navy — the top header and status bar
COLOR_HEADER_SUBTITLE  = "#A8C4E0"   # light blue — the subtitle text in the header
COLOR_BLUE             = "#2E86DE"   # bright blue — primary action buttons
COLOR_BLUE_DARK        = "#1A6BBF"   # darker blue — hover color for blue buttons
COLOR_BLUE_DISABLED    = "#A8C8F0"   # pale blue — disabled blue button tint
COLOR_GREEN            = "#1DB954"   # green — the Extract Data button
COLOR_GREEN_DARK       = "#17A349"   # darker green — hover color for the green button
COLOR_TEAL             = "#0D9E8A"   # teal — the Save as CSV button
COLOR_TEAL_DARK        = "#0B8A78"   # darker teal — hover color for the teal button
COLOR_RED              = "#C0392B"   # red — the Clear All Files button
COLOR_RED_DARK         = "#A93226"   # darker red — hover color for the red button
COLOR_LIGHT            = "#F0F4F8"   # very light gray — the main page background
COLOR_CARD             = "#FFFFFF"   # white — cards and panels
COLOR_ALT_ROW          = "#EBF5FF"   # pale blue — alternating row color in the table
COLOR_TEXT             = "#1A2535"   # dark navy — primary text color
COLOR_TEXT_LIGHT       = "#FFFFFF"   # white — text on dark backgrounds
COLOR_MUTED            = "#6B7C93"   # gray-blue — secondary / less important text
COLOR_BORDER           = "#CDD5E0"   # light gray — borders and dividers
COLOR_BORDER_FOCUS     = "#2E86DE"   # blue — border color when a field is focused

# ── Font Definitions ───────────────────────────────────────────────────────────
# Each font is a tuple of (font family, size, style).
# Using constants means font changes only need to happen in one place.
FONT_TITLE   = ("Segoe UI", 15, "bold")   # large bold title in the header
FONT_HEADING = ("Segoe UI", 9,  "bold")   # bold text for labels and column headers
FONT_BODY    = ("Segoe UI", 9)            # normal text for most content
FONT_SMALL   = ("Segoe UI", 8)            # small text for hints and the status bar
FONT_LABEL   = ("Segoe UI", 8,  "bold")   # small bold text for section labels


class HomeworkExtractorApp:
    """
    The main application class.
    All UI building and data extraction logic lives inside this class.
    """

    def __init__(self, root):
        # Store a reference to the main window so other methods can use it
        self.root = root
        self.root.title("INDE Homework Extractor")
        self.root.geometry("1480x780")
        self.root.configure(bg=COLOR_LIGHT)
        self.root.minsize(1200, 640)

        # These variables hold the app's data between steps
        self.excel_files    = []    # list of file paths the user has uploaded
        self.extracted_data = None  # a pandas DataFrame built after extraction
        self.student_info   = {}    # student info dictionary (filled during extraction)

        # Apply visual styles first, then build the user interface
        self._configure_styles()
        self._build_ui()

    # ── Styles ─────────────────────────────────────────────────────────────────

    def _configure_styles(self):
        """Apply custom colors and fonts to all ttk (themed) widgets."""
        style = ttk.Style()
        style.theme_use("clam")  # "clam" is the most customizable built-in theme

        # Style the column header row of the data table
        style.configure(
            "Treeview.Heading",
            background=COLOR_HEADER,
            foreground=COLOR_TEXT_LIGHT,
            font=FONT_HEADING,
            relief="flat",
            padding=(8, 7),
        )
        style.map("Treeview.Heading",
                  background=[("active", COLOR_BLUE)])  # highlight on hover

        # Style the data rows of the table
        style.configure(
            "Treeview",
            background=COLOR_CARD,
            fieldbackground=COLOR_CARD,
            rowheight=26,
            font=FONT_BODY,
            foreground=COLOR_TEXT,
        )
        style.map("Treeview",
                  background=[("selected", COLOR_BLUE)],
                  foreground=[("selected", COLOR_TEXT_LIGHT)])

        # Style the vertical and horizontal scrollbars
        style.configure("Vertical.TScrollbar",
                        troughcolor=COLOR_LIGHT, background=COLOR_BORDER,
                        arrowcolor=COLOR_MUTED, borderwidth=0)
        style.configure("Horizontal.TScrollbar",
                        troughcolor=COLOR_LIGHT, background=COLOR_BORDER,
                        arrowcolor=COLOR_MUTED, borderwidth=0)

        # Style the green progress bar shown during extraction and saving
        style.configure("Green.Horizontal.TProgressbar",
                        troughcolor=COLOR_BORDER, background=COLOR_GREEN, thickness=6)

        # Style the notebook (the tabbed panel that holds both tabs)
        style.configure("App.TNotebook",
                        background=COLOR_HEADER,
                        borderwidth=0,
                        tabmargins=[0, 0, 0, 0])
        style.configure("App.TNotebook.Tab",
                        background="#162D4A",           # unselected tab color
                        foreground=COLOR_HEADER_SUBTITLE,
                        font=FONT_HEADING,
                        padding=[24, 9],
                        borderwidth=0,
                        focuscolor=COLOR_HEADER)
        style.map("App.TNotebook.Tab",
                  background=[("selected", COLOR_LIGHT), ("active", "#1A3355")],
                  foreground=[("selected", COLOR_TEXT),  ("active", COLOR_TEXT_LIGHT)])

    # ── UI Construction ────────────────────────────────────────────────────────

    def _build_ui(self):
        """Build the entire window layout from top to bottom."""
        self._build_header()      # dark title bar at the very top
        self._build_statusbar()   # status bar at the very bottom (must be packed BEFORE the notebook)
        self._build_tabs()        # tabbed notebook that fills the remaining space

    def _build_tabs(self):
        """Create the two-tab notebook that takes up the main area of the window."""
        notebook = ttk.Notebook(self.root, style="App.TNotebook")
        notebook.pack(fill=tk.BOTH, expand=True)

        # Tab 1 — Instructions (How to Use)
        tab_instructions = tk.Frame(notebook, bg=COLOR_LIGHT)
        notebook.add(tab_instructions, text="   How to Use   ")
        self._build_instructions(tab_instructions)

        # Tab 2 — Extract Data (the actual app)
        tab_app = tk.Frame(notebook, bg=COLOR_LIGHT)
        notebook.add(tab_app, text="   Extract Data   ")
        self._build_app(tab_app)

    def _build_app(self, parent):
        """Build the Extract Data tab: sidebar on the left, main content on the right."""
        body_frame = tk.Frame(parent, bg=COLOR_LIGHT)
        body_frame.pack(fill=tk.BOTH, expand=True)
        self._build_sidebar(body_frame)
        self._build_main(body_frame)

    # ── Instructions Tab ───────────────────────────────────────────────────────

    def _build_instructions(self, parent):
        """Build the How to Use tab with scrollable step cards and a column reference table."""

        # A Canvas widget lets us put content inside a scrollable area
        canvas = tk.Canvas(parent, bg=COLOR_LIGHT, highlightthickness=0)
        vertical_scrollbar = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=canvas.yview)
        canvas.configure(yscrollcommand=vertical_scrollbar.set)
        vertical_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(fill=tk.BOTH, expand=True)

        # Place an ordinary Frame inside the canvas to hold all the visible content
        inner_frame = tk.Frame(canvas, bg=COLOR_LIGHT)
        window_id = canvas.create_window((0, 0), window=inner_frame, anchor="nw")

        # When the canvas width changes, resize the inner frame to match
        def on_canvas_resize(event):
            canvas.itemconfig(window_id, width=event.width)
        canvas.bind("<Configure>", on_canvas_resize)

        # When the inner frame's content grows, update the scrollable region
        inner_frame.bind("<Configure>", lambda _: canvas.configure(
            scrollregion=canvas.bbox("all")))

        # Allow scrolling with the mouse wheel
        def on_mouse_wheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind_all("<MouseWheel>", on_mouse_wheel)

        # ── Page content ──────────────────────────────────────────────────────
        # "padding" is a shorthand dict so we can reuse the same padx on many widgets
        padding = dict(padx=48)

        # Hero banner at the top of the page
        hero_frame = tk.Frame(inner_frame, bg=COLOR_HEADER)
        hero_frame.pack(fill=tk.X, **padding, pady=(28, 0))
        tk.Frame(hero_frame, bg=COLOR_BLUE, width=5).pack(side=tk.LEFT, fill=tk.Y)
        hero_content_frame = tk.Frame(hero_frame, bg=COLOR_HEADER)
        hero_content_frame.pack(side=tk.LEFT, padx=20, pady=18)
        tk.Label(hero_content_frame, text="INDE Homework Extractor  —  User Guide",
                 bg=COLOR_HEADER, fg=COLOR_TEXT_LIGHT,
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(hero_content_frame,
                 text="Extract, review, and export student homework data from Excel files in seconds.",
                 bg=COLOR_HEADER, fg=COLOR_HEADER_SUBTITLE, font=FONT_BODY).pack(anchor="w", pady=(2, 0))

        # Each step is a tuple: (number shown on badge, title, description text)
        steps = [
            ("1", "Upload Files",
             "Click  Upload Files  in the toolbar.\n"
             "Select one or more files (.xlsx / .xls).\n"
             "Uploaded filenames appear in the left panel with a count badge."),
            ("2", "Extract Data",
             "Click  Extract Data  to process every uploaded file.\n"
             "The app scans each sheet for student info, assignment details,\n"
             "question titles, content, answers, scores, and comments automatically."),
            ("3", "Review the Preview Table",
             "All 10 columns are shown in the preview table.\n"
             "Drag any column header edge left or right to resize it.\n"
             "Use the horizontal scrollbar at the bottom to reach off-screen columns.\n"
             "Click a row to highlight it."),
            ("4", "Configure Output Options",
             "Output Filename — enter a custom base name (extension is added automatically).\n"
             "Format as Excel Table — check to save with auto-filters, banded rows,\n"
             "  and a named Excel Table object.\n"
             "Table Name — type an alphanumeric name for the Excel Table (no spaces)."),
            ("5", "Save Your Data",
             "Save as Excel — exports a formatted .xlsx file with column widths applied.\n"
             "Save as CSV   — exports a UTF-8 .csv for use in other tools.\n"
             "Both dialogs open at your chosen filename as the default."),
        ]

        # Create a numbered card for each step
        for step_number, step_title, step_body_text in steps:
            card_frame = tk.Frame(inner_frame, bg=COLOR_CARD,
                                  highlightthickness=1, highlightbackground=COLOR_BORDER)
            card_frame.pack(fill=tk.X, **padding, pady=(14, 0))

            # Blue numbered badge on the left edge of the card
            badge_frame = tk.Frame(card_frame, bg=COLOR_BLUE, width=48)
            badge_frame.pack(side=tk.LEFT, fill=tk.Y)
            badge_frame.pack_propagate(False)
            tk.Label(badge_frame, text=step_number, bg=COLOR_BLUE, fg=COLOR_TEXT_LIGHT,
                     font=("Segoe UI", 16, "bold")).pack(expand=True)

            # Title and description text on the right side of the card
            content_frame = tk.Frame(card_frame, bg=COLOR_CARD)
            content_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=18, pady=14)
            tk.Label(content_frame, text=step_title, bg=COLOR_CARD, fg=COLOR_TEXT,
                     font=("Segoe UI", 10, "bold"), anchor="w").pack(fill=tk.X)
            tk.Label(content_frame, text=step_body_text, bg=COLOR_CARD, fg=COLOR_MUTED,
                     font=FONT_BODY, justify=tk.LEFT, anchor="w",
                     wraplength=900).pack(fill=tk.X, pady=(4, 0))

        # Column reference card: shows all 14 extracted columns and what they mean
        column_card = tk.Frame(inner_frame, bg=COLOR_CARD,
                               highlightthickness=1, highlightbackground=COLOR_BORDER)
        column_card.pack(fill=tk.X, **padding, pady=(20, 0))

        # Dark header row for the column reference card
        column_header_frame = tk.Frame(column_card, bg=COLOR_HEADER)
        column_header_frame.pack(fill=tk.X)
        tk.Label(column_header_frame, text="  Extracted Columns  (10 total)",
                 bg=COLOR_HEADER, fg=COLOR_TEXT_LIGHT, font=FONT_HEADING,
                 anchor="w").pack(side=tk.LEFT, padx=14, pady=8)

        # Each entry is (column name, short description)
        columns_data = [
            ("Student Number",   "Student ID — imported into Student list"),
            ("Course Code",      "Parsed course code (e.g. INDE-210) — must exist in SharePoint"),
            ("Assignment Name",  "Normalized assignment name (e.g. HW3)"),
            ("Category Name",    "Question category / topic group"),
            ("Question Name",    "Descriptive question name (e.g. Injection Molding Q1)"),
            ("Question Content", "Full question text"),
            ("Points",           "Point value for the question"),
            ("Answer Text",      "Student's answer"),
            ("Score",            "Grader-entered score"),
            ("Comments",         "Grader comments"),
        ]

        grid_frame = tk.Frame(column_card, bg=COLOR_CARD)
        grid_frame.pack(fill=tk.X, padx=16, pady=12)

        # Build one row per column, alternating background colors
        for row_index, (column_name, description) in enumerate(columns_data):
            row_background_color = COLOR_CARD if row_index % 2 == 0 else COLOR_ALT_ROW
            row_frame = tk.Frame(grid_frame, bg=row_background_color)
            row_frame.pack(fill=tk.X)
            tk.Label(row_frame, text=column_name, bg=row_background_color, fg=COLOR_TEXT,
                     font=FONT_HEADING, width=22, anchor="w").pack(
                         side=tk.LEFT, padx=(8, 0), pady=4)
            tk.Label(row_frame, text=description, bg=row_background_color, fg=COLOR_MUTED,
                     font=FONT_BODY, anchor="w").pack(side=tk.LEFT, padx=8)

        # Add a blank space below the last card so the content doesn't touch the bottom
        tk.Frame(inner_frame, bg=COLOR_LIGHT, height=32).pack()

    # ── Header ─────────────────────────────────────────────────────────────────

    def _build_header(self):
        """Build the dark title bar at the very top of the window."""
        header_frame = tk.Frame(self.root, bg=COLOR_HEADER, height=68)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)  # prevent the frame from shrinking to fit its children

        # Thin blue accent stripe on the far left
        tk.Frame(header_frame, bg=COLOR_BLUE, width=4).pack(side=tk.LEFT, fill=tk.Y)

        # Frame that holds the app title and subtitle text
        title_frame = tk.Frame(header_frame, bg=COLOR_HEADER)
        title_frame.pack(side=tk.LEFT, padx=(18, 0), pady=0)
        title_frame.pack_propagate(False)

        tk.Label(title_frame, text="INDE Homework Extractor",
                 bg=COLOR_HEADER, fg=COLOR_TEXT_LIGHT, font=FONT_TITLE).pack(anchor="w", pady=(12, 0))
        tk.Label(title_frame, text="INDE 210  —  Batch Homework Data Extraction Tool",
                 bg=COLOR_HEADER, fg=COLOR_HEADER_SUBTITLE, font=FONT_SMALL).pack(anchor="w")

    # ── Sidebar ────────────────────────────────────────────────────────────────

    def _build_sidebar(self, parent):
        """Build the dark left panel that shows uploaded file names."""
        sidebar_frame = tk.Frame(parent, bg=COLOR_SIDEBAR, width=240)
        sidebar_frame.pack(side=tk.LEFT, fill=tk.Y)
        sidebar_frame.pack_propagate(False)

        # Thin blue accent line at the very top of the sidebar
        tk.Frame(sidebar_frame, bg=COLOR_BLUE, height=2).pack(fill=tk.X)

        # Row with the "LOADED FILES" label and the file count badge
        label_row_frame = tk.Frame(sidebar_frame, bg=COLOR_SIDEBAR)
        label_row_frame.pack(fill=tk.X, padx=14, pady=(16, 6))
        tk.Label(label_row_frame, text="LOADED FILES",
                 bg=COLOR_SIDEBAR, fg=COLOR_MUTED, font=FONT_LABEL).pack(side=tk.LEFT)

        # Rounded badge that shows how many files are loaded
        self.file_count_var = tk.StringVar(value="0")
        self.badge_label = tk.Label(
            label_row_frame,
            textvariable=self.file_count_var,
            bg=COLOR_BLUE, fg=COLOR_TEXT_LIGHT,
            font=("Segoe UI", 7, "bold"),
            padx=7, pady=1,
        )
        self.badge_label.pack(side=tk.RIGHT)

        # Thin horizontal divider line
        tk.Frame(sidebar_frame, bg=COLOR_BORDER, height=1).pack(fill=tk.X, padx=14, pady=(0, 6))

        # Scrollable listbox that displays uploaded file names
        listbox_container = tk.Frame(sidebar_frame, bg=COLOR_SIDEBAR)
        listbox_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 6))

        listbox_scrollbar = ttk.Scrollbar(listbox_container, orient=tk.VERTICAL)
        self.file_listbox = tk.Listbox(
            listbox_container,
            bg=COLOR_SIDEBAR_ITEM, fg="#C8D8E8",
            selectbackground=COLOR_BLUE, selectforeground=COLOR_TEXT_LIGHT,
            font=FONT_BODY,
            relief=tk.FLAT, bd=0, highlightthickness=0,
            yscrollcommand=listbox_scrollbar.set,
            activestyle="none",
            cursor="arrow",
        )
        listbox_scrollbar.config(command=self.file_listbox.yview)
        listbox_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_listbox.pack(fill=tk.BOTH, expand=True)

        # Thin horizontal divider above the clear button
        tk.Frame(sidebar_frame, bg=COLOR_BORDER, height=1).pack(fill=tk.X, padx=14, pady=(0, 8))

        # Red button to remove all uploaded files
        self._create_sidebar_button(
            sidebar_frame, "Clear All Files", self._clear_files,
            background_color=COLOR_RED, hover_color=COLOR_RED_DARK,
        )

    def _create_sidebar_button(self, parent, text, command,
                               background_color=COLOR_BLUE, hover_color=COLOR_BLUE_DARK):
        """Helper: create a full-width styled button for the sidebar."""
        button = tk.Button(
            parent, text=text, command=command,
            bg=background_color, fg=COLOR_TEXT_LIGHT,
            font=FONT_HEADING, relief=tk.FLAT, bd=0,
            padx=12, pady=9, cursor="hand2",
            activebackground=hover_color, activeforeground=COLOR_TEXT_LIGHT,
        )
        button.pack(fill=tk.X, padx=10, pady=(0, 12))
        # Highlight the button when the mouse moves over it
        button.bind("<Enter>", lambda _: button.config(bg=hover_color))
        button.bind("<Leave>", lambda _: button.config(bg=background_color))
        return button

    # ── Main Area ──────────────────────────────────────────────────────────────

    def _build_main(self, parent):
        """Build the main content area to the right of the sidebar."""
        main_frame = tk.Frame(parent, bg=COLOR_LIGHT)
        main_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Stack each section vertically inside the main area
        self._build_toolbar(main_frame)
        self._build_info_bar(main_frame)
        self._build_options_card(main_frame)
        self._build_table(main_frame)

    # ── Toolbar ────────────────────────────────────────────────────────────────

    def _build_toolbar(self, parent):
        """Build the white bar with the four action buttons."""
        toolbar_frame = tk.Frame(parent, bg=COLOR_CARD, height=58)
        toolbar_frame.pack(fill=tk.X)
        toolbar_frame.pack_propagate(False)

        # Thin separator line below the toolbar
        tk.Frame(parent, bg=COLOR_BORDER, height=1).pack(fill=tk.X)

        # Each entry: (button label, function to call, button color, hover color, starts enabled?)
        button_configs = [
            ("  Upload Files",  self.upload_files, COLOR_BLUE,  COLOR_BLUE_DARK,  True),
            ("  Extract Data",  self.extract_data, COLOR_GREEN, COLOR_GREEN_DARK, False),
            ("  Save as Excel", self.save_excel,   COLOR_BLUE,  COLOR_BLUE_DARK,  False),
            ("  Save as CSV",   self.save_csv,     COLOR_TEAL,  COLOR_TEAL_DARK,  False),
        ]

        # Store references to buttons and their colors so we can enable/disable them later
        self._toolbar_btns = {}
        self._btn_colors   = {}

        for label, command, background_color, hover_color, always_enabled in button_configs:
            button = tk.Button(
                toolbar_frame,
                text=label,
                command=command,
                bg=background_color if always_enabled else COLOR_BORDER,
                fg=COLOR_TEXT_LIGHT if always_enabled else COLOR_MUTED,
                font=FONT_HEADING,
                relief=tk.FLAT, bd=0,
                padx=20, pady=8,
                cursor="hand2" if always_enabled else "arrow",
                activebackground=hover_color,
                activeforeground=COLOR_TEXT_LIGHT,
                state=tk.NORMAL if always_enabled else tk.DISABLED,
                disabledforeground=COLOR_MUTED,
            )
            button.pack(side=tk.LEFT, padx=(8, 0), pady=9)
            self._toolbar_btns[label.strip()] = button
            self._btn_colors[label.strip()] = (background_color, hover_color)

            # Only add hover effect to buttons that start out enabled
            if always_enabled:
                button.bind("<Enter>", lambda _, b=button, h=hover_color: b.config(bg=h))
                button.bind("<Leave>", lambda _, b=button, c=background_color: b.config(bg=c))

        # Save easy references to each button for use in other methods
        self.upload_btn    = self._toolbar_btns["Upload Files"]
        self.extract_btn   = self._toolbar_btns["Extract Data"]
        self.save_xlsx_btn = self._toolbar_btns["Save as Excel"]
        self.save_csv_btn  = self._toolbar_btns["Save as CSV"]

    def _set_btn_enabled(self, button, label):
        """Re-enable a toolbar button and restore its full color and hover effect."""
        background_color, hover_color = self._btn_colors[label]
        button.config(state=tk.NORMAL, bg=background_color, fg=COLOR_TEXT_LIGHT, cursor="hand2")
        button.bind("<Enter>", lambda _: button.config(bg=hover_color))
        button.bind("<Leave>", lambda _: button.config(bg=background_color))

    def _set_btn_disabled(self, button):
        """Disable a toolbar button and make it appear grey."""
        button.config(state=tk.DISABLED, bg=COLOR_BORDER, fg=COLOR_MUTED, cursor="arrow")
        button.unbind("<Enter>")
        button.unbind("<Leave>")

    # ── Info Bar ───────────────────────────────────────────────────────────────

    def _build_info_bar(self, parent):
        """Build the row of info pills showing file count, question count, and last save name."""
        info_bar_frame = tk.Frame(parent, bg=COLOR_LIGHT)
        info_bar_frame.pack(fill=tk.X, padx=16, pady=(8, 0))

        # StringVars let us update the pill text without rebuilding the widget
        self.stat_files_var = tk.StringVar(value="Files: 0")
        self.stat_rows_var  = tk.StringVar(value="Questions: 0")
        self.stat_saved_var = tk.StringVar(value="Last saved: —")

        # Create one bordered pill for each statistic
        for stat_variable, _ in [
            (self.stat_files_var,  "📁"),
            (self.stat_rows_var,   "📋"),
            (self.stat_saved_var,  "💾"),
        ]:
            pill_frame = tk.Frame(info_bar_frame, bg=COLOR_CARD,
                                  highlightthickness=1, highlightbackground=COLOR_BORDER)
            pill_frame.pack(side=tk.LEFT, padx=(0, 8), ipadx=10, ipady=4)
            tk.Label(pill_frame, textvariable=stat_variable,
                     bg=COLOR_CARD, fg=COLOR_MUTED, font=FONT_BODY).pack(padx=2)

    # ── Options Card ───────────────────────────────────────────────────────────

    def _build_options_card(self, parent):
        """Build the card with the filename field and Excel table options."""
        options_card = tk.Frame(parent, bg=COLOR_CARD,
                                highlightthickness=1, highlightbackground=COLOR_BORDER)
        options_card.pack(fill=tk.X, padx=16, pady=(8, 4))

        # ── Row 1: Output filename ────────────────────────────────────────────
        row1_frame = tk.Frame(options_card, bg=COLOR_CARD)
        row1_frame.pack(fill=tk.X, padx=12, pady=(10, 4))

        tk.Label(row1_frame, text="Output Filename:",
                 bg=COLOR_CARD, fg=COLOR_TEXT, font=FONT_HEADING).pack(side=tk.LEFT, padx=(0, 8))

        # Text entry where the user types the desired filename (no extension needed)
        self.filename_var = tk.StringVar(value=self._default_filename())
        filename_entry = tk.Entry(
            row1_frame, textvariable=self.filename_var,
            font=FONT_BODY, bg=COLOR_LIGHT, fg=COLOR_TEXT,
            relief=tk.FLAT, highlightthickness=1,
            highlightbackground=COLOR_BORDER, highlightcolor=COLOR_BORDER_FOCUS,
            width=44, insertbackground=COLOR_TEXT,
        )
        filename_entry.pack(side=tk.LEFT, ipady=5, padx=(0, 10))

        tk.Label(row1_frame, text="Extension added automatically on save",
                 bg=COLOR_CARD, fg=COLOR_MUTED, font=FONT_SMALL).pack(side=tk.LEFT)

        # Thin horizontal divider between the two rows
        tk.Frame(options_card, bg=COLOR_BORDER, height=1).pack(fill=tk.X, padx=12)

        # ── Row 2: Excel table options ────────────────────────────────────────
        row2_frame = tk.Frame(options_card, bg=COLOR_CARD)
        row2_frame.pack(fill=tk.X, padx=12, pady=(6, 10))

        # Checkbox: always checked — Power Automate requires a named Excel Table
        self.as_table_var = tk.BooleanVar(value=True)
        checkbox = tk.Checkbutton(
            row2_frame, text="Format as Excel Table",
            variable=self.as_table_var,
            bg=COLOR_CARD, fg=COLOR_TEXT,
            activebackground=COLOR_CARD, activeforeground=COLOR_TEXT,
            selectcolor=COLOR_LIGHT,
            font=FONT_BODY, cursor="hand2",
            command=self._toggle_table_name,
            state=tk.DISABLED,  # locked — must always be checked for Power Automate
        )
        checkbox.pack(side=tk.LEFT, padx=(0, 14))

        tk.Label(row2_frame, text="Table Name:",
                 bg=COLOR_CARD, fg=COLOR_TEXT, font=FONT_BODY).pack(side=tk.LEFT, padx=(0, 6))

        # Table name is fixed to HomeworkData — Power Automate Flow reads this name
        self.table_name_var = tk.StringVar(value="HomeworkData")
        self.table_name_entry = tk.Entry(
            row2_frame, textvariable=self.table_name_var,
            font=FONT_BODY, bg=COLOR_LIGHT, fg=COLOR_TEXT,
            relief=tk.FLAT, highlightthickness=1,
            highlightbackground=COLOR_BORDER, highlightcolor=COLOR_BORDER_FOCUS,
            width=20, insertbackground=COLOR_TEXT,
            state=tk.DISABLED,  # locked — name must stay HomeworkData
        )
        self.table_name_entry.pack(side=tk.LEFT, ipady=4)

        tk.Label(row2_frame, text="(required by Power Automate — do not change)",
                 bg=COLOR_CARD, fg=COLOR_MUTED, font=FONT_SMALL).pack(side=tk.LEFT, padx=(8, 0))

    # ── Data Table ─────────────────────────────────────────────────────────────

    def _build_table(self, parent):
        """Build the preview table with both vertical and horizontal scrollbars."""
        # Bordered card that wraps the table
        table_card = tk.Frame(parent, bg=COLOR_CARD,
                              highlightthickness=1, highlightbackground=COLOR_BORDER)
        table_card.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 10))

        vertical_scrollbar   = ttk.Scrollbar(table_card, orient=tk.VERTICAL)
        horizontal_scrollbar = ttk.Scrollbar(table_card, orient=tk.HORIZONTAL)

        # The Treeview is the actual table widget
        self.tree = ttk.Treeview(
            table_card,
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set,
            selectmode="browse",
        )
        vertical_scrollbar.config(command=self.tree.yview)
        horizontal_scrollbar.config(command=self.tree.xview)

        # Scrollbars must be packed before the table so they stay on the edges
        vertical_scrollbar.pack(side=tk.RIGHT,  fill=tk.Y)
        horizontal_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(fill=tk.BOTH, expand=True)

        # Tag even and odd rows with different background colors
        self.tree.tag_configure("odd",  background=COLOR_CARD)
        self.tree.tag_configure("even", background=COLOR_ALT_ROW)

    # ── Status Bar ─────────────────────────────────────────────────────────────

    def _build_statusbar(self):
        """Build the dark status bar at the very bottom of the window."""
        status_bar = tk.Frame(self.root, bg=COLOR_HEADER, height=30)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)

        # Label that displays the current status message
        self.status_var = tk.StringVar(value="Ready — upload Excel files to begin.")
        tk.Label(status_bar, textvariable=self.status_var,
                 bg=COLOR_HEADER, fg=COLOR_HEADER_SUBTITLE, font=FONT_SMALL,
                 anchor="w").pack(side=tk.LEFT, padx=14, fill=tk.Y)

        # Animated progress bar shown while work is happening
        self.progress = ttk.Progressbar(
            status_bar, style="Green.Horizontal.TProgressbar",
            mode="indeterminate", length=140,
        )
        self.progress.pack(side=tk.RIGHT, padx=12, pady=7)

    # ── Helper Methods ─────────────────────────────────────────────────────────

    def _toggle_table_name(self):
        """Enable or disable the Table Name entry box based on the checkbox."""
        new_state = tk.NORMAL if self.as_table_var.get() else tk.DISABLED
        self.table_name_entry.config(state=new_state)

    def _default_filename(self):
        """Generate a default output filename that includes the current date and time."""
        return datetime.now().strftime("Combined_HW_%b_%d_%Y_%H%M%S")

    def _set_status(self, message):
        """Update the status bar text and immediately refresh the screen."""
        self.status_var.set(message)
        self.root.update_idletasks()

    def _start_progress(self):
        """Start the animated progress bar in the status bar."""
        self.progress.start(12)

    def _stop_progress(self):
        """Stop the animated progress bar."""
        self.progress.stop()

    # ── File Management ────────────────────────────────────────────────────────

    def upload_files(self):
        """Open a file picker so the user can select one or more Excel files to process."""
        selected_paths = filedialog.askopenfilenames(
            title="Select Excel Homework File(s)",
            filetypes=[("Excel files", "*.xlsx *.xls")],
        )
        if not selected_paths:
            return  # user closed the dialog without picking anything

        # Store the paths and show the file names in the sidebar
        self.excel_files = list(selected_paths)
        file_count = len(self.excel_files)

        self.file_listbox.delete(0, tk.END)
        for filepath in self.excel_files:
            self.file_listbox.insert(tk.END, "  " + os.path.basename(filepath))

        # Update the badge and the stats pill
        self.file_count_var.set(str(file_count))
        self.stat_files_var.set(f"Files: {file_count}")

        # Enable Extract; disable Save buttons (nothing extracted yet)
        self._set_btn_enabled(self.extract_btn, "Extract Data")
        self._set_btn_disabled(self.save_xlsx_btn)
        self._set_btn_disabled(self.save_csv_btn)

        # Reset any previously extracted data
        self.extracted_data = None
        self.stat_rows_var.set("Questions: 0")

        # Clear the preview table
        for item in self.tree.get_children():
            self.tree.delete(item)

        self._set_status(f"{file_count} file(s) loaded — click Extract Data to process.")

    def _clear_files(self):
        """Remove all uploaded files and reset the app to its initial state."""
        self.excel_files    = []
        self.extracted_data = None
        self.file_listbox.delete(0, tk.END)
        self.file_count_var.set("0")
        self.stat_files_var.set("Files: 0")
        self.stat_rows_var.set("Questions: 0")
        self._set_btn_disabled(self.extract_btn)
        self._set_btn_disabled(self.save_xlsx_btn)
        self._set_btn_disabled(self.save_csv_btn)
        for item in self.tree.get_children():
            self.tree.delete(item)
        self._set_status("Ready — upload Excel files to begin.")

    # ── Text Utilities ─────────────────────────────────────────────────────────

    def clean_text(self, text):
        """Remove bullet characters, invisible characters, and extra whitespace from text."""
        if pd.isna(text) or text is None:
            return ""
        text = str(text)

        # These are garbled bullet symbols that sometimes appear when Excel
        # files are read by Python — remove them all
        bullet_characters = [
            "â¢", "â¦", "âª", "â«", "â", "â", "â ", "â¡", "â", "â",
            "â", "â", "â", "â¢", "â¤", "âº", "â¶",
            "â", "â", "â", "â", "â«", "âª",
            "\u2022", "\u25E6", "\u25AA", "\u25AB", "\u2023",
            "\u2043", "\u204C", "\u204D", "\u2219",
        ]
        for bullet in bullet_characters:
            text = text.replace(bullet, "")

        # Remove zero-width space, non-breaking space, and normalize line endings
        text = text.replace("\u200b", "").replace("\u00a0", " ")
        text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\t", " ")
        # Collapse multiple spaces into one
        text = re.sub(r" {2,}", " ", text)
        # Collect non-empty lines and join them into a single line
        lines = [line.strip() for line in text.split("\n") if line.strip()]
        return " ".join(lines).strip()

    def is_valid_question_number(self, question_num):
        """Return True if the value looks like a question title or number (e.g. 1, 2a, Injection Molding Q1)."""
        if pd.isna(question_num):
            return False
        question_str = str(question_num).strip()
        if not question_str:
            return False

        # If the cell contains any of these words, it is a label/header — not a question row
        invalid_keywords = [
            "criterion", "total", "per row", "system", "purpose",
            "goal", "output", "processes", "subsystem", "type",
            "feedback", "mechanisms", "emergent", "properties",
            "failure", "mode", "cause", "control", "severity",
            "occurrence", "detection", "ratings", "rpn", "calculation",
            "reasonable", "solutions", "reduces", "correct", "component",
            "design", "points", "description",
            # Column header labels that should never be treated as question rows
            "question title", "question content", "question category",
            "question #", "bloom", "taxonomy", "instructions",
        ]
        question_lowercase = question_str.lower()
        if any(keyword in question_lowercase for keyword in invalid_keywords):
            return False

        # A period followed by a space usually means it is a sentence, not a question identifier
        if ". " in question_str:
            return False

        # Accept any non-empty value that passed all the above checks — covers both
        # numeric IDs ("1", "2a", "3.0") and descriptive titles ("Injection Molding Q1")
        return True

    def _normalize_assignment(self, assignment_text):
        """Normalize assignment name to 'HW#' format regardless of source format.
        'INDE 210 Assignment: 3' and 'Assignment: 3' both become 'HW3'."""
        text = str(assignment_text).strip()
        text = text.replace("INDE 210 Assignment: ", "HW")
        text = text.replace("INDE 210 Assignment:", "HW")
        text = text.replace("Assignment: ", "HW")
        text = text.replace("Assignment:", "HW")
        # Handle "Assignment 3" (no colon)
        text = re.sub(r"(?i)assignment\s+(\d+)", r"HW\1", text)
        return text.strip()

    def _normalize_question(self, question_val, category):
        """If question is a bare number or lettered sub-question (1, 2, 8a),
        build a descriptive name like 'Injection Molding Q1'.
        If already descriptive, return as-is."""
        q = str(question_val).strip()
        # Matches: 1, 2, 3, 8a, 8b, 9a, 9b, 9c etc.
        if re.match(r"^\d+[a-zA-Z]?$", q):
            return f"{category} Q{q}" if category else f"Q{q}"
        return q

    def _parse_course_code(self, assignment_text):
        """Extract course code from assignment string.
        'INDE 210 Assignment: 3' → 'INDE-210'
        Falls back to 'INDE-210' if not found."""
        text = str(assignment_text).strip()
        match = re.search(r"(INDE|IE|ENGR)\s*(\d+)", text, re.IGNORECASE)
        if match:
            return f"{match.group(1).upper()}-{match.group(2)}"
        return "INDE-210"


        """Break a long string into multiple lines at a given character width."""
        if not text or pd.isna(text):
            return "", 1
        text = str(text)
        words = text.split()
        lines = []
        current_line = []
        current_length = 0
        for word in words:
            if current_length + len(word) + 1 <= width:
                current_line.append(word)
                current_length += len(word) + 1
            else:
                if current_line:
                    lines.append(" ".join(current_line))
                current_line = [word]
                current_length = len(word)
        if current_line:
            lines.append(" ".join(current_line))
        return "\n".join(lines), len(lines) if lines else 1

    # ── Extraction ─────────────────────────────────────────────────────────────

    def find_header_row(self, dataframe):
        """Scan the first 40 rows to find the row that contains the column headers."""
        for row_index in range(min(40, len(dataframe))):
            row_values = dataframe.iloc[row_index].tolist()
            # Join all cell values in the row into one long lowercase string for easy searching
            row_text = " ".join([str(value).lower() for value in row_values if pd.notna(value)])
            # The header row must contain "question" + "category" + at least one other keyword
            if "question" in row_text and "category" in row_text and (
                "title" in row_text or "content" in row_text or "answer" in row_text
            ):
                return row_index
            # Relaxed fallback: just "question" + "category" is enough
            if "question" in row_text and "category" in row_text:
                return row_index
        return None  # no header found

    def extract_student_info(self, dataframe):
        """Search the first 20 rows for student ID, first name, and last name."""
        info = {"Student ID": "", "First Name": "", "Last Name": ""}
        for row_index in range(min(20, len(dataframe))):
            for column_index in range(len(dataframe.columns)):
                cell_value = dataframe.iloc[row_index, column_index]
                if pd.isna(cell_value):
                    continue
                cell_text      = str(cell_value).strip()
                cell_lowercase = cell_text.lower()

                # Look for "Student ID:" and grab the value nearby
                if "student id" in cell_lowercase and (
                    "enter" in cell_lowercase or "below" in cell_lowercase or ":" in cell_text
                ):
                    found_value = self._get_nearby_value(dataframe, row_index, column_index,
                                                         for_student_id=True)
                    if found_value and not self._is_label(found_value):
                        info["Student ID"] = found_value

                # Look for "First Name:" and grab the value nearby
                elif "first name" in cell_lowercase and ":" in cell_text and "last" not in cell_lowercase:
                    found_value = self._get_nearby_value(dataframe, row_index, column_index)
                    if found_value and not self._is_label(found_value):
                        info["First Name"] = found_value

                # Look for "Last Name:" and grab the value nearby
                elif "last name" in cell_lowercase and ":" in cell_text:
                    found_value = self._get_nearby_value(dataframe, row_index, column_index)
                    if found_value and not self._is_label(found_value):
                        info["Last Name"] = found_value
        return info

    def extract_assignment_info(self, dataframe, header_row_index):
        """Find the assignment name and instructions in rows above the header row."""
        assignment   = ""
        instructions = ""
        for row_index in range(header_row_index):
            row = dataframe.iloc[row_index]
            for column_index, cell_value in enumerate(row):
                if pd.notna(cell_value) and "assignment" in str(cell_value).lower():
                    assignment = self.clean_text(str(cell_value).strip())
                    # The instructions are the longest text found to the right of the assignment label
                    for next_column_index in range(column_index + 1, len(dataframe.columns)):
                        candidate_value = dataframe.iloc[row_index, next_column_index]
                        if pd.notna(candidate_value):
                            candidate_string = self.clean_text(str(candidate_value))
                            if len(candidate_string) > len(instructions):
                                instructions = candidate_string
                    return assignment, instructions
        return assignment, instructions

    def _get_nearby_value(self, dataframe, row_index, column_index, for_student_id=False):
        """Return the first non-label value found in cells adjacent to a label cell."""
        candidates = []
        if for_student_id:
            # For student ID, check several cells to the right (the ID may be offset)
            for offset in range(1, 6):
                if column_index + offset < len(dataframe.columns):
                    cell_value = dataframe.iloc[row_index, column_index + offset]
                    if pd.notna(cell_value) and str(cell_value).strip():
                        candidates.append(str(cell_value).strip())
        else:
            # For names, just check the cell directly to the right
            if column_index + 1 < len(dataframe.columns):
                cell_value = dataframe.iloc[row_index, column_index + 1]
                if pd.notna(cell_value):
                    candidates.append(str(cell_value).strip())

        # Also check the cell directly below the label
        if row_index + 1 < len(dataframe):
            cell_value = dataframe.iloc[row_index + 1, column_index]
            if pd.notna(cell_value):
                candidates.append(str(cell_value).strip())

        # Return the first candidate that doesn't look like another label
        for candidate in candidates:
            if candidate and not self._is_label(candidate):
                return candidate
        return ""

    def _is_label(self, text):
        """Return True if the text looks like a field label rather than actual student data."""
        text_lowercase = text.lower()
        label_keywords = [
            "student id", "first name", "last name", "enter your", "below",
            "instructions", "question", "bloom", "taxonomy", "category", "content",
        ]
        if any(keyword in text_lowercase for keyword in label_keywords):
            return True
        if text.endswith(":"):  # labels usually end with a colon
            return True
        return False

    def extract_data(self):
        """Read each uploaded Excel file and extract all question rows into a DataFrame."""
        if not self.excel_files:
            messagebox.showerror("Error", "Please upload Excel file(s) first.")
            return

        self._start_progress()
        self._set_status("Extracting data…")

        try:
            all_questions = []  # will hold one dictionary per question row
            skipped_info  = []  # collect (filename, sheet, reason) for skipped sheets

            for excel_filepath in self.excel_files:
                # Open the workbook so we can iterate over its sheets
                file_basename = os.path.basename(excel_filepath)
                try:
                    excel_reader = pd.ExcelFile(excel_filepath, engine="openpyxl")
                except Exception as file_err:
                    skipped_info.append((file_basename, "*", f"failed to open: {file_err}"))
                    continue
                file_student_info = {}
                rows_before = len(all_questions)

                for sheet_name in excel_reader.sheet_names:
                  try:
                    # Read the sheet without assuming any row is the header
                    dataframe = excel_reader.parse(sheet_name, header=None)

                    # Extract student info from the first sheet that contains it
                    if not file_student_info:
                        try:
                            file_student_info = self.extract_student_info(dataframe)
                        except Exception:
                            file_student_info = {"Student ID": "", "First Name": "", "Last Name": ""}

                    # Find the row that contains column labels
                    header_row_index = self.find_header_row(dataframe)
                    if header_row_index is None:
                        skipped_info.append((file_basename, sheet_name, "no header row found"))
                        continue  # skip sheets with no recognizable header

                    # Extract assignment name and instructions from above the header
                    try:
                        assignment, instructions = self.extract_assignment_info(dataframe, header_row_index)
                    except Exception:
                        assignment, instructions = "", ""

                    # Question data starts two rows below the header row
                    data_start_row = header_row_index + 2
                    # Capture header_values as a local default arg so the closure
                    # is not affected by the variable being reassigned in future iterations
                    hv = dataframe.iloc[header_row_index].tolist()

                    # Helper: find a column index by searching header cells for keywords
                    def find_column(*keywords, _hv=hv):
                        for column_index, column_value in enumerate(_hv):
                            if column_value is None or pd.isna(column_value):
                                continue
                            column_text = str(column_value).lower()
                            if any(keyword in column_text for keyword in keywords):
                                return column_index
                        return None

                    # Find the index of each expected column in this sheet
                    question_title_column    = find_column("question title")
                    if question_title_column is None:
                        # Fallback: any "question" column that isn't category or content
                        # (handles headers like "Question", "Question #", "Questions", etc.)
                        for column_index, column_value in enumerate(hv):
                            if column_value and "question" in str(column_value).lower() \
                                    and "category" not in str(column_value).lower() \
                                    and "content"  not in str(column_value).lower():
                                question_title_column = column_index
                                break

                    question_category_column = find_column("category")
                    question_content_column  = find_column("question content", "content")
                    points_column            = find_column("points")
                    answer_column            = find_column("answer")
                    score_column             = find_column("score")
                    comments_column          = find_column("comment")

                    # Skip sheets where we cannot find the essential columns
                    if question_title_column is None or question_category_column is None:
                        missing = []
                        if question_title_column is None:
                            missing.append("Question")
                        if question_category_column is None:
                            missing.append("Question Category")
                        skipped_info.append((file_basename, sheet_name,
                                             f"missing columns: {', '.join(missing)}"))
                        continue

                    last_category = None  # carried forward when the category cell is blank

                    for row_index in range(data_start_row, len(dataframe)):
                        row = dataframe.iloc[row_index]

                        # Skip rows that don't have a valid question number
                        question_title = row[question_title_column] if question_title_column is not None else None
                        if not self.is_valid_question_number(question_title):
                            continue

                        # Carry the last non-blank category forward
                        question_category = row[question_category_column] if question_category_column is not None else None
                        if pd.notna(question_category) and str(question_category).strip():
                            last_category = str(question_category).strip()

                        question_content = row[question_content_column] if question_content_column is not None else ""
                        points           = row[points_column]           if points_column           is not None else ""
                        answer           = row[answer_column]           if answer_column           is not None else ""
                        score            = row[score_column]            if score_column            is not None else ""
                        comments         = row[comments_column]         if comments_column         is not None else ""

                        # Normalize assignment name → "HW3" format
                        norm_assignment = self._normalize_assignment(assignment)

                        # Normalize question name → "Category Q#" if numeric
                        norm_question = self._normalize_question(question_title, last_category or "")

                        # Parse course code from assignment string
                        course_code = self._parse_course_code(assignment)

                        # Add this question as a dictionary to our running list
                        all_questions.append({
                            "Student Number":    file_student_info.get("Student ID", ""),
                            "Course Code":       course_code,
                            "Assignment Name":   norm_assignment,
                            "Category Name":     last_category or "",
                            "Question Name":     norm_question,
                            "Question Content":  self.clean_text(question_content),
                            "Points":            points if pd.notna(points) else "",
                            "Answer Text":       self.clean_text(answer),
                            "Score":             score  if pd.notna(score)  else "",
                            "Comments":          self.clean_text(comments),
                        })

                  except Exception as sheet_err:
                    skipped_info.append((file_basename, sheet_name,
                                         f"error during processing: {sheet_err}"))

                # If this file contributed zero rows, record it for diagnostics
                if len(all_questions) == rows_before:
                    skipped_info.append((file_basename, "*", "produced 0 rows (check sheet structure)"))

            self._stop_progress()

            if not all_questions:
                skip_detail = ""
                if skipped_info:
                    skip_detail = "\n\nSkipped sheets:\n" + "\n".join(
                        f"  • {f} / {s}: {r}" for f, s, r in skipped_info
                    )
                messagebox.showwarning("No Data",
                                       f"No questions found in the uploaded file(s).{skip_detail}")
                self._set_status("Extraction complete — no questions found.")
                return

            # Turn the list of dictionaries into a DataFrame for display and export
            self.extracted_data = pd.DataFrame(all_questions)
            self.stat_rows_var.set(f"Questions: {len(all_questions)}")
            self._set_btn_enabled(self.save_xlsx_btn, "Save as Excel")
            self._set_btn_enabled(self.save_csv_btn,  "Save as CSV")

            self._display_data()
            self._set_status(
                f"Extracted {len(all_questions)} question(s) from {len(self.excel_files)} file(s)."
            )

            # Build completion message, noting any skipped sheets
            completion_msg = (
                f"Successfully extracted {len(all_questions)} question(s)\n"
                f"from {len(self.excel_files)} file(s)."
            )
            if skipped_info:
                completion_msg += "\n\nSkipped sheets (no data found):\n" + "\n".join(
                    f"  • {f} / {s}: {r}" for f, s, r in skipped_info
                )
            messagebox.showinfo("Extraction Complete", completion_msg)

        except Exception as error:
            self._stop_progress()
            self._set_status(f"Error: {error}")
            messagebox.showerror("Extraction Error", f"Failed to extract data:\n{error}")

    # ── Display ────────────────────────────────────────────────────────────────

    def _display_data(self):
        """Populate the preview table with the extracted data."""
        # Remove any existing rows from the table
        for item in self.tree.get_children():
            self.tree.delete(item)

        if self.extracted_data is None or self.extracted_data.empty:
            return

        column_names = list(self.extracted_data.columns)
        self.tree["columns"] = column_names
        self.tree["show"]    = "headings"  # hide the default empty first column

        # Default pixel widths for each named column
        column_widths = {
            "Student Number":   100,
            "Course Code":       90,
            "Assignment Name":  110,
            "Category Name":    150,
            "Question Name":    170,
            "Question Content": 160,
            "Points":            55,
            "Answer Text":      160,
            "Score":             55,
            "Comments":         130,
        }

        # Set up each column heading and its initial width
        for column_name in column_names:
            self.tree.heading(column_name, text=column_name)
            self.tree.column(column_name,
                             width=column_widths.get(column_name, 100),
                             minwidth=40,
                             stretch=False)  # stretch=False enables horizontal scrolling

        # Insert each data row with alternating row color tags
        for row_index, (_, row) in enumerate(self.extracted_data.iterrows()):
            values = [str(row[column_name]) if pd.notna(row[column_name]) else ""
                      for column_name in column_names]
            color_tag = "even" if row_index % 2 == 0 else "odd"
            self.tree.insert("", tk.END, values=values, tags=(color_tag,))

    # ── Save ───────────────────────────────────────────────────────────────────

    def _get_save_filename(self, extension):
        """Build a full filename from the user's input plus the given extension."""
        base_name = self.filename_var.get().strip() or self._default_filename()
        # Strip any extension the user may have already typed
        base_name = re.sub(r"\.(xlsx?|csv)$", "", base_name, flags=re.IGNORECASE)
        return base_name + extension

    def save_excel(self):
        """Save the extracted data as a formatted Excel (.xlsx) file."""
        if self.extracted_data is None or self.extracted_data.empty:
            messagebox.showerror("Error", "No data to save.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Save as Excel",
            defaultextension=".xlsx",
            initialfile=self._get_save_filename(".xlsx"),
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not save_path:
            return  # user cancelled

        try:
            self._start_progress()
            self._set_status("Saving Excel file…")

            dataframe = self.extracted_data.copy()
            # Replace "nan" strings in text columns with an empty string
            for column_name in ("Answer", "Comments"):
                if column_name in dataframe.columns:
                    dataframe[column_name] = (
                        dataframe[column_name].astype(str).replace("nan", "").fillna("")
                    )

            # How wide each Excel column should be (in character units, A = column 1)
            column_letter_widths = {
                "A": 16,  # Student Number
                "B": 14,  # Course Code
                "C": 18,  # Assignment Name
                "D": 24,  # Category Name
                "E": 28,  # Question Name
                "F": 55,  # Question Content
                "G": 8,   # Points
                "H": 55,  # Answer Text
                "I": 8,   # Score
                "J": 40,  # Comments
            }

            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                dataframe.to_excel(writer, sheet_name="Questions", index=False)
                worksheet = writer.sheets["Questions"]

                # Apply the column widths to the worksheet
                for column_letter, width in column_letter_widths.items():
                    worksheet.column_dimensions[column_letter].width = width

                # Set all cells to top-aligned with no text wrapping
                top_alignment = Alignment(vertical="top", wrap_text=False)
                for row in worksheet.iter_rows(min_row=1, max_row=worksheet.max_row):
                    for cell in row:
                        cell.alignment = top_alignment

                # Optionally convert the data range to a proper Excel Table
                if self.as_table_var.get():
                    # Excel table names must be alphanumeric (no spaces)
                    table_name = re.sub(
                        r"[^A-Za-z0-9_]", "_",
                        self.table_name_var.get().strip() or "HomeworkData",
                    )
                    last_column_letter = get_column_letter(len(dataframe.columns))
                    last_row_number    = len(dataframe) + 1
                    excel_table = Table(
                        displayName=table_name,
                        ref=f"A1:{last_column_letter}{last_row_number}",
                    )
                    excel_table.tableStyleInfo = TableStyleInfo(
                        name="TableStyleMedium2",
                        showFirstColumn=False, showLastColumn=False,
                        showRowStripes=True,   showColumnStripes=False,
                    )
                    worksheet.add_table(excel_table)

            self._stop_progress()
            self.stat_saved_var.set(f"Last saved: {os.path.basename(save_path)}")
            self._set_status(f"Saved: {save_path}")
            messagebox.showinfo("Saved", f"Excel file saved to:\n{save_path}")

        except Exception as error:
            self._stop_progress()
            self._set_status(f"Save error: {error}")
            messagebox.showerror("Save Error", f"Failed to save Excel file:\n{error}")

    def save_csv(self):
        """Save the extracted data as a CSV file."""
        if self.extracted_data is None or self.extracted_data.empty:
            messagebox.showerror("Error", "No data to save.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Save as CSV",
            defaultextension=".csv",
            initialfile=self._get_save_filename(".csv"),
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        if not save_path:
            return  # user cancelled

        try:
            self._start_progress()
            self._set_status("Saving CSV file…")

            dataframe = self.extracted_data.copy()
            # Replace "nan" strings in text columns with an empty string
            for column_name in ("Answer", "Comments"):
                if column_name in dataframe.columns:
                    dataframe[column_name] = (
                        dataframe[column_name].astype(str).replace("nan", "").fillna("")
                    )

            # utf-8-sig encoding adds a BOM marker so Excel opens the file correctly
            dataframe.to_csv(save_path, index=False, encoding="utf-8-sig")

            self._stop_progress()
            self.stat_saved_var.set(f"Last saved: {os.path.basename(save_path)}")
            self._set_status(f"Saved: {save_path}")
            messagebox.showinfo("Saved", f"CSV file saved to:\n{save_path}")

        except Exception as error:
            self._stop_progress()
            self._set_status(f"Save error: {error}")
            messagebox.showerror("Save Error", f"Failed to save CSV file:\n{error}")


if __name__ == "__main__":
    # Create the main Tkinter window and start the app
    root = tk.Tk()
    app = HomeworkExtractorApp(root)
    root.mainloop()