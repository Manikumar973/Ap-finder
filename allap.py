import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading
import requests
import pandas as pd
import webbrowser
import time
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# AP BUSINESS FINDER
# Premium Light Dashboard
# OpenStreetMap + Overpass API
# ============================================================


# ============================================================
# CONFIGURATION
# ============================================================

OVERPASS_URL = "https://overpass-api.de/api/interpreter"


# Current working AP district list
AP_DISTRICTS = [
    "Alluri Sitharama Raju",
    "Anakapalli",
    "Ananthapuramu",
    "Annamayya",
    "Bapatla",
    "Chittoor",
    "Dr. B.R. Ambedkar Konaseema",
    "East Godavari",
    "Eluru",
    "Guntur",
    "Kakinada",
    "Krishna",
    "Kurnool",
    "Nandyal",
    "NTR",
    "Palnadu",
    "Parvathipuram Manyam",
    "Prakasam",
    "Sri Potti Sriramulu Nellore",
    "Sri Sathya Sai",
    "Srikakulam",
    "Tirupati",
    "Visakhapatnam",
    "Vizianagaram",
    "West Godavari",
    "YSR Kadapa"
]


# ============================================================
# BUSINESS CATEGORIES
# ============================================================

CATEGORIES = {
    "restaurant": [
        ("amenity", "restaurant")
    ],

    "hotel": [
        ("tourism", "hotel"),
        ("tourism", "guest_house")
    ],

    "hospital": [
        ("amenity", "hospital")
    ],

    "pharmacy": [
        ("amenity", "pharmacy")
    ],

    "school": [
        ("amenity", "school")
    ],

    "college": [
        ("amenity", "college")
    ],

    "bank": [
        ("amenity", "bank")
    ],

    "bakery": [
        ("shop", "bakery")
    ],

    "supermarket": [
        ("shop", "supermarket")
    ],

    "clothing": [
        ("shop", "clothes")
    ],

    "electronics": [
        ("shop", "electronics")
    ],

    "jewellery": [
        ("shop", "jewelry")
    ],

    "salon": [
        ("shop", "beauty"),
        ("amenity", "hairdresser")
    ],

    "gym": [
        ("leisure", "fitness_centre")
    ]
}


# ============================================================
# LIGHT PREMIUM COLOR THEME
# ============================================================

BG = "#f5f7fb"
SIDEBAR = "#ffffff"
CARD = "#ffffff"
CARD_HOVER = "#f1f5f9"

ACCENT = "#2563eb"
ACCENT_HOVER = "#1d4ed8"

SUCCESS = "#16a34a"
WARNING = "#d97706"
DANGER = "#dc2626"

TEXT = "#172033"
MUTED = "#64748b"
BORDER = "#e2e8f0"

TABLE_BG = "#ffffff"
TABLE_ALT = "#f8fafc"

HEADER_BG = "#ffffff"
FOOTER_BG = "#ffffff"

TABLE_HEADER = "#e8eef7"
SELECTED_ROW = "#2563eb"


# ============================================================
# APPLICATION
# ============================================================

class BusinessFinderApp:

    def __init__(self, root):

        self.root = root

        self.root.title(
            "AP Business Finder"
        )

        self.root.geometry(
            "1500x850"
        )

        self.root.minsize(
            1150,
            700
        )

        self.root.configure(
            bg=BG
        )

        # Data
        self.all_results = []

        # Search control
        self.stop_event = threading.Event()

        self.search_running = False

        self.start_time = None

        # Build application
        self.setup_style()

        self.build_ui()


    # ========================================================
    # STYLE
    # ========================================================

    def setup_style(self):

        style = ttk.Style()

        try:
            style.theme_use(
                "clam"
            )
        except Exception:
            pass


        # ----------------------------------------------------
        # Treeview
        # ----------------------------------------------------

        style.configure(
            "Treeview",

            background=TABLE_BG,

            foreground=TEXT,

            fieldbackground=TABLE_BG,

            rowheight=36,

            borderwidth=0,

            font=(
                "Segoe UI",
                10
            )
        )


        # ----------------------------------------------------
        # Treeview Heading
        # ----------------------------------------------------

        style.configure(
            "Treeview.Heading",

            background=TABLE_HEADER,

            foreground=TEXT,

            font=(
                "Segoe UI Semibold",
                10
            ),

            relief="flat",

            padding=10
        )


        # ----------------------------------------------------
        # Selected row
        # ----------------------------------------------------

        style.map(
            "Treeview",

            background=[
                (
                    "selected",
                    SELECTED_ROW
                )
            ],

            foreground=[
                (
                    "selected",
                    "#ffffff"
                )
            ]
        )


        # ----------------------------------------------------
        # Combobox
        # ----------------------------------------------------

        style.configure(
            "TCombobox",

            fieldbackground="#ffffff",

            background="#ffffff",

            foreground=TEXT,

            arrowcolor=TEXT,

            bordercolor=BORDER,

            lightcolor=BORDER,

            darkcolor=BORDER,

            padding=8
        )


        style.map(
            "TCombobox",

            fieldbackground=[
                (
                    "readonly",
                    "#ffffff"
                )
            ],

            foreground=[
                (
                    "readonly",
                    TEXT
                )
            ]
        )


        # ----------------------------------------------------
        # Progressbar
        # ----------------------------------------------------

        style.configure(
            "Horizontal.TProgressbar",

            troughcolor="#e2e8f0",

            background=ACCENT,

            bordercolor="#e2e8f0",

            lightcolor=ACCENT,

            darkcolor=ACCENT
        )


    # ========================================================
    # BUILD UI
    # ========================================================

    def build_ui(self):

        # ====================================================
        # MAIN
        # ====================================================

        main = tk.Frame(
            self.root,
            bg=BG
        )

        main.pack(
            fill="both",
            expand=True
        )


        # ====================================================
        # HEADER
        # ====================================================

        header = tk.Frame(
            main,

            bg=HEADER_BG,

            height=78
        )

        header.pack(
            fill="x"
        )

        header.pack_propagate(
            False
        )


        # ----------------------------------------------------
        # Header shadow/border
        # ----------------------------------------------------

        tk.Frame(
            header,

            bg=BORDER,

            height=1
        ).pack(
            side="bottom",
            fill="x"
        )


        # ----------------------------------------------------
        # Logo
        # ----------------------------------------------------

        logo_frame = tk.Frame(
            header,

            bg=HEADER_BG
        )

        logo_frame.pack(
            side="left",

            padx=25
        )


        logo = tk.Label(
            logo_frame,

            text="◆",

            font=(
                "Segoe UI",
                25,
                "bold"
            ),

            fg=ACCENT,

            bg=HEADER_BG
        )

        logo.pack(
            side="left",

            padx=(0, 10)
        )


        # ----------------------------------------------------
        # Title
        # ----------------------------------------------------

        title_frame = tk.Frame(
            logo_frame,

            bg=HEADER_BG
        )

        title_frame.pack(
            side="left"
        )


        tk.Label(
            title_frame,

            text="AP BUSINESS FINDER",

            font=(
                "Segoe UI",
                16,
                "bold"
            ),

            fg=TEXT,

            bg=HEADER_BG
        ).pack(
            anchor="w"
        )


        tk.Label(
            title_frame,

            text="Business Intelligence & Lead Discovery",

            font=(
                "Segoe UI",
                9
            ),

            fg=MUTED,

            bg=HEADER_BG
        ).pack(
            anchor="w"
        )


        # ----------------------------------------------------
        # Header status
        # ----------------------------------------------------

        self.header_status = tk.Label(
            header,

            text="● READY",

            font=(
                "Segoe UI Semibold",
                10
            ),

            fg=SUCCESS,

            bg=HEADER_BG
        )

        self.header_status.pack(
            side="right",

            padx=25
        )


        # ====================================================
        # CONTENT
        # ====================================================

        content = tk.Frame(
            main,

            bg=BG
        )

        content.pack(
            fill="both",

            expand=True
        )


        # ====================================================
        # SIDEBAR
        # ====================================================

        sidebar = tk.Frame(
            content,

            bg=SIDEBAR,

            width=285
        )

        sidebar.pack(
            side="left",

            fill="y"
        )

        sidebar.pack_propagate(
            False
        )


        # Sidebar right border
        tk.Frame(
            sidebar,

            bg=BORDER,

            width=1
        ).pack(
            side="right",

            fill="y"
        )


        # ----------------------------------------------------
        # SEARCH TITLE
        # ----------------------------------------------------

        tk.Label(
            sidebar,

            text="SEARCH",

            font=(
                "Segoe UI Semibold",
                10
            ),

            fg=MUTED,

            bg=SIDEBAR
        ).pack(
            anchor="w",

            padx=22,

            pady=(25, 8)
        )


        # ----------------------------------------------------
        # District
        # ----------------------------------------------------

        tk.Label(
            sidebar,

            text="District",

            font=(
                "Segoe UI",
                9
            ),

            fg=TEXT,

            bg=SIDEBAR
        ).pack(
            anchor="w",

            padx=22,

            pady=(5, 5)
        )


        self.district_var = tk.StringVar(
            value="ALL DISTRICTS"
        )


        self.district_combo = ttk.Combobox(
            sidebar,

            textvariable=self.district_var,

            values=[
                "ALL DISTRICTS"
            ] + AP_DISTRICTS,

            state="readonly",

            font=(
                "Segoe UI",
                10
            )
        )

        self.district_combo.pack(
            fill="x",

            padx=20,

            pady=(0, 15)
        )


        # ----------------------------------------------------
        # Category
        # ----------------------------------------------------

        tk.Label(
            sidebar,

            text="Business Category",

            font=(
                "Segoe UI",
                9
            ),

            fg=TEXT,

            bg=SIDEBAR
        ).pack(
            anchor="w",

            padx=22,

            pady=(5, 5)
        )


        self.category_var = tk.StringVar(
            value="restaurant"
        )


        self.category_combo = ttk.Combobox(
            sidebar,

            textvariable=self.category_var,

            values=list(
                CATEGORIES.keys()
            ),

            state="readonly",

            font=(
                "Segoe UI",
                10
            )
        )

        self.category_combo.pack(
            fill="x",

            padx=20,

            pady=(0, 15)
        )


        # ----------------------------------------------------
        # Website Filter
        # ----------------------------------------------------

        tk.Label(
            sidebar,

            text="Website Filter",

            font=(
                "Segoe UI",
                9
            ),

            fg=TEXT,

            bg=SIDEBAR
        ).pack(
            anchor="w",

            padx=22,

            pady=(5, 5)
        )


        self.website_filter_var = tk.StringVar(
            value="ALL"
        )


        self.website_combo = ttk.Combobox(
            sidebar,

            textvariable=self.website_filter_var,

            values=[
                "ALL",
                "WITH WEBSITE",
                "WITHOUT WEBSITE"
            ],

            state="readonly",

            font=(
                "Segoe UI",
                10
            )
        )

        self.website_combo.pack(
            fill="x",

            padx=20,

            pady=(0, 20)
        )


        self.website_combo.bind(
            "<<ComboboxSelected>>",

            lambda event:
            self.apply_table_filter()
        )


        # ====================================================
        # START BUTTON
        # ====================================================

        self.search_button = tk.Button(
            sidebar,

            text="▶   START SEARCH",

            command=self.start_search,

            bg=ACCENT,

            fg="white",

            activebackground=ACCENT_HOVER,

            activeforeground="white",

            font=(
                "Segoe UI Semibold",
                10
            ),

            relief="flat",

            bd=0,

            cursor="hand2",

            padx=10,

            pady=12
        )

        self.search_button.pack(
            fill="x",

            padx=20,

            pady=(0, 8)
        )


        # ====================================================
        # STOP BUTTON
        # ====================================================

        self.stop_button = tk.Button(
            sidebar,

            text="■   STOP SEARCH",

            command=self.stop_search,

            bg="#f1f5f9",

            fg=MUTED,

            activebackground="#e2e8f0",

            activeforeground=TEXT,

            font=(
                "Segoe UI Semibold",
                10
            ),

            relief="flat",

            bd=0,

            cursor="hand2",

            padx=10,

            pady=10,

            state="disabled"
        )

        self.stop_button.pack(
            fill="x",

            padx=20,

            pady=(0, 20)
        )


        # ====================================================
        # DIVIDER
        # ====================================================

        tk.Frame(
            sidebar,

            bg=BORDER,

            height=1
        ).pack(
            fill="x",

            padx=20,

            pady=5
        )


        # ====================================================
        # ACTIONS
        # ====================================================

        tk.Label(
            sidebar,

            text="ACTIONS",

            font=(
                "Segoe UI Semibold",
                10
            ),

            fg=MUTED,

            bg=SIDEBAR
        ).pack(
            anchor="w",

            padx=22,

            pady=(20, 8)
        )


        self.sidebar_button(
            sidebar,

            "↗   OPEN SELECTED MAP",

            self.open_selected_map
        )


        self.sidebar_button(
            sidebar,

            "↗   OPEN WEBSITE",

            self.open_selected_website
        )


        self.sidebar_button(
            sidebar,

            "↓   EXPORT TO EXCEL",

            self.export_excel
        )


        self.sidebar_button(
            sidebar,

            "×   CLEAR RESULTS",

            self.clear_results
        )


        # ====================================================
        # SIDEBAR FOOTER
        # ====================================================

        tk.Label(
            sidebar,

            text=(
                "Data © OpenStreetMap contributors\n"
                "Powered by Overpass API"
            ),

            font=(
                "Segoe UI",
                8
            ),

            fg="#94a3b8",

            bg=SIDEBAR,

            justify="left"
        ).pack(
            side="bottom",

            anchor="w",

            padx=22,

            pady=20
        )


        # ====================================================
        # RIGHT AREA
        # ====================================================

        right = tk.Frame(
            content,

            bg=BG
        )

        right.pack(
            side="left",

            fill="both",

            expand=True
        )


        # ====================================================
        # KPI CARDS
        # ====================================================

        cards = tk.Frame(
            right,

            bg=BG
        )

        cards.pack(
            fill="x",

            padx=20,

            pady=20
        )


        self.total_card = self.create_card(
            cards,

            "TOTAL BUSINESSES",

            "0",

            ACCENT
        )


        self.website_card = self.create_card(
            cards,

            "WITH WEBSITE",

            "0",

            SUCCESS
        )


        self.no_website_card = self.create_card(
            cards,

            "WITHOUT WEBSITE",

            "0",

            WARNING
        )


        self.district_card = self.create_card(
            cards,

            "DISTRICTS",

            "0",

            "#8b5cf6"
        )


        # ====================================================
        # TOOLBAR
        # ====================================================

        toolbar = tk.Frame(
            right,

            bg=BG
        )

        toolbar.pack(
            fill="x",

            padx=20,

            pady=(0, 10)
        )


        tk.Label(
            toolbar,

            text="Business Results",

            font=(
                "Segoe UI",
                15,
                "bold"
            ),

            fg=TEXT,

            bg=BG
        ).pack(
            side="left"
        )


        # ----------------------------------------------------
        # Table Search
        # ----------------------------------------------------

        search_frame = tk.Frame(
            toolbar,

            bg="#ffffff",

            highlightbackground=BORDER,

            highlightthickness=1
        )

        search_frame.pack(
            side="right",

            padx=(10, 0)
        )


        tk.Label(
            search_frame,

            text="⌕",

            font=(
                "Segoe UI",
                15
            ),

            fg=MUTED,

            bg="#ffffff"
        ).pack(
            side="left",

            padx=(10, 5)
        )


        self.table_search_var = tk.StringVar()


        self.table_search_var.trace_add(
            "write",

            lambda *args:
            self.apply_table_filter()
        )


        self.table_search = tk.Entry(
            search_frame,

            textvariable=self.table_search_var,

            bg="#ffffff",

            fg=TEXT,

            insertbackground=TEXT,

            relief="flat",

            bd=0,

            font=(
                "Segoe UI",
                10
            ),

            width=28
        )

        self.table_search.pack(
            side="left",

            padx=(0, 10),

            pady=9
        )


        # ====================================================
        # TABLE
        # ====================================================

        table_container = tk.Frame(
            right,

            bg=TABLE_BG,

            highlightbackground=BORDER,

            highlightthickness=1
        )

        table_container.pack(
            fill="both",

            expand=True,

            padx=20,

            pady=(0, 10)
        )


        columns = [
            "District",
            "Company Name",
            "Contact Number",
            "Website",
            "Website Status",
            "Location",
            "Latitude",
            "Longitude",
            "Map Link"
        ]


        self.tree = ttk.Treeview(
            table_container,

            columns=columns,

            show="headings",

            selectmode="browse"
        )


        widths = {

            "District": 150,

            "Company Name": 220,

            "Contact Number": 140,

            "Website": 230,

            "Website Status": 140,

            "Location": 250,

            "Latitude": 100,

            "Longitude": 100,

            "Map Link": 250
        }


        for col in columns:

            self.tree.heading(
                col,

                text=col,

                command=lambda c=col:
                self.sort_column(
                    c,
                    False
                )
            )


            self.tree.column(
                col,

                width=widths.get(
                    col,
                    150
                ),

                minwidth=80,

                anchor="w"
            )


        # ----------------------------------------------------
        # Scrollbars
        # ----------------------------------------------------

        scrollbar_y = ttk.Scrollbar(
            table_container,

            orient="vertical",

            command=self.tree.yview
        )


        scrollbar_x = ttk.Scrollbar(
            table_container,

            orient="horizontal",

            command=self.tree.xview
        )


        self.tree.configure(
            yscrollcommand=scrollbar_y.set,

            xscrollcommand=scrollbar_x.set
        )


        self.tree.pack(
            side="left",

            fill="both",

            expand=True
        )


        scrollbar_y.pack(
            side="right",

            fill="y"
        )


        scrollbar_x.pack(
            side="bottom",

            fill="x"
        )


        # ----------------------------------------------------
        # Row styles
        # ----------------------------------------------------

        self.tree.tag_configure(
            "odd",

            background=TABLE_ALT
        )


        self.tree.tag_configure(
            "even",

            background=TABLE_BG
        )


        self.tree.tag_configure(
            "website",

            foreground="#15803d"
        )


        self.tree.tag_configure(
            "nowebsite",

            foreground="#b45309"
        )


        self.tree.bind(
            "<Double-1>",

            self.double_click_row
        )


        # ====================================================
        # PROGRESS STATUS
        # ====================================================

        progress_frame = tk.Frame(
            right,

            bg=BG
        )

        progress_frame.pack(
            fill="x",

            padx=20,

            pady=(0, 5)
        )


        self.status_label = tk.Label(
            progress_frame,

            text="Ready to search",

            font=(
                "Segoe UI",
                9
            ),

            fg=MUTED,

            bg=BG
        )

        self.status_label.pack(
            side="left"
        )


        self.elapsed_label = tk.Label(
            progress_frame,

            text="00:00",

            font=(
                "Segoe UI Semibold",
                9
            ),

            fg=MUTED,

            bg=BG
        )

        self.elapsed_label.pack(
            side="right"
        )


        self.progress = ttk.Progressbar(
            right,

            style="Horizontal.TProgressbar",

            orient="horizontal",

            mode="determinate"
        )

        self.progress.pack(
            fill="x",

            padx=20,

            pady=(0, 10)
        )


        # ====================================================
        # FOOTER
        # ====================================================

        footer = tk.Frame(
            right,

            bg=FOOTER_BG,

            height=32
        )

        footer.pack(
            fill="x"
        )

        footer.pack_propagate(
            False
        )


        tk.Frame(
            footer,

            bg=BORDER,

            height=1
        ).pack(
            side="top",

            fill="x"
        )


        tk.Label(
            footer,

            text=(
                "AP Business Finder  •  "
                "Overpass API  •  "
                "OpenStreetMap"
            ),

            font=(
                "Segoe UI",
                8
            ),

            fg="#64748b",

            bg=FOOTER_BG
        ).pack(
            side="left",

            padx=20
        )


    # ========================================================
    # SIDEBAR BUTTON
    # ========================================================

    def sidebar_button(
        self,
        parent,
        text,
        command
    ):

        button = tk.Button(
            parent,

            text=text,

            command=command,

            bg=SIDEBAR,

            fg=MUTED,

            activebackground=CARD_HOVER,

            activeforeground=TEXT,

            font=(
                "Segoe UI",
                9
            ),

            relief="flat",

            bd=0,

            anchor="w",

            cursor="hand2",

            padx=22,

            pady=9
        )

        button.pack(
            fill="x",

            padx=2
        )

        return button


    # ========================================================
    # KPI CARD
    # ========================================================

    def create_card(
        self,
        parent,
        title,
        value,
        accent
    ):

        frame = tk.Frame(
            parent,

            bg=CARD,

            highlightbackground=BORDER,

            highlightthickness=1
        )

        frame.pack(
            side="left",

            fill="both",

            expand=True,

            padx=5
        )


        # Accent line
        accent_line = tk.Frame(
            frame,

            bg=accent,

            width=4
        )

        accent_line.pack(
            side="left",

            fill="y"
        )


        inside = tk.Frame(
            frame,

            bg=CARD
        )

        inside.pack(
            fill="both",

            expand=True,

            padx=18,

            pady=12
        )


        tk.Label(
            inside,

            text=title,

            font=(
                "Segoe UI Semibold",
                8
            ),

            fg=MUTED,

            bg=CARD
        ).pack(
            anchor="w"
        )


        value_label = tk.Label(
            inside,

            text=value,

            font=(
                "Segoe UI",
                22,
                "bold"
            ),

            fg=TEXT,

            bg=CARD
        )

        value_label.pack(
            anchor="w",

            pady=(3, 0)
        )


        return value_label


    # ========================================================
    # BUILD OVERPASS QUERY
    # ========================================================

    def build_query(
        self,
        district,
        category
    ):

        filters = CATEGORIES[
            category
        ]


        statements = []


        for key, value in filters:

            statements.append(
                f'nwr["{key}"="{value}"](area.searchArea);'
            )


        body = "\n".join(
            statements
        )


        query = f"""
[out:json][timeout:90];

area["name"="{district}"]["boundary"="administrative"]["admin_level"="5"]->.searchArea;

(
{body}
);

out center tags;
"""


        return query


    # ========================================================
    # QUERY OVERPASS
    # ========================================================

    def query_overpass(
        self,
        district,
        category
    ):

        query = self.build_query(
            district,
            category
        )


        response = requests.post(
            OVERPASS_URL,

            data=query,

            timeout=120,

            headers={
                "User-Agent":
                "AP-Business-Finder/1.0"
            }
        )


        response.raise_for_status()


        return response.json()


    # ========================================================
    # EXTRACT BUSINESS
    # ========================================================

    def extract_business(
        self,
        element,
        district
    ):

        tags = element.get(
            "tags",
            {}
        )


        # ----------------------------------------------------
        # Name
        # ----------------------------------------------------

        name = (
            tags.get("name")
            or tags.get("official_name")
            or "Unnamed Business"
        )


        # ----------------------------------------------------
        # Phone
        # ----------------------------------------------------

        phone = (
            tags.get("phone")
            or tags.get("contact:phone")
            or tags.get("mobile")
            or ""
        )


        # ----------------------------------------------------
        # Website
        # ----------------------------------------------------

        website = (
            tags.get("website")
            or tags.get("contact:website")
            or ""
        )


        # ----------------------------------------------------
        # Address
        # ----------------------------------------------------

        street = tags.get(
            "addr:street",
            ""
        )

        city = tags.get(
            "addr:city",
            ""
        )

        postcode = tags.get(
            "addr:postcode",
            ""
        )


        location_parts = [
            x
            for x in [
                street,
                city,
                district,
                postcode
            ]
            if x
        ]


        location = ", ".join(
            dict.fromkeys(
                location_parts
            )
        )


        # ----------------------------------------------------
        # Coordinates
        # ----------------------------------------------------

        lat = None
        lon = None


        if element.get(
            "type"
        ) == "node":

            lat = element.get(
                "lat"
            )

            lon = element.get(
                "lon"
            )

        else:

            center = element.get(
                "center",
                {}
            )

            lat = center.get(
                "lat"
            )

            lon = center.get(
                "lon"
            )


        # ----------------------------------------------------
        # Map link
        # ----------------------------------------------------

        if (
            lat is not None
            and
            lon is not None
        ):

            map_link = (
                "https://www.google.com/maps/search/"
                "?api=1&query="
                f"{lat},{lon}"
            )

        else:

            map_link = ""


        # ----------------------------------------------------
        # Website status
        # ----------------------------------------------------

        if website:

            website_status = (
                "WITH WEBSITE"
            )

        else:

            website_status = (
                "WITHOUT WEBSITE"
            )


        return {

            "District":
            district,

            "Company Name":
            name,

            "Contact Number":
            phone,

            "Website":
            website,

            "Website Status":
            website_status,

            "Location":
            location,

            "Latitude":
            lat
            if lat is not None
            else "",

            "Longitude":
            lon
            if lon is not None
            else "",

            "Map Link":
            map_link
        }


    # ========================================================
    # START SEARCH
    # ========================================================

    def start_search(
        self
    ):

        if self.search_running:
            return


        district = (
            self.district_var.get()
        )


        category = (
            self.category_var.get()
        )


        if not category:

            messagebox.showwarning(
                "Category Required",

                "Please select a business category."
            )

            return


        # ----------------------------------------------------
        # District selection
        # ----------------------------------------------------

        if district == "ALL DISTRICTS":

            districts = (
                AP_DISTRICTS.copy()
            )

        else:

            districts = [
                district
            ]


        # ----------------------------------------------------
        # Reset
        # ----------------------------------------------------

        self.all_results = []

        self.stop_event.clear()

        self.search_running = True

        self.start_time = (
            time.perf_counter()
        )


        self.clear_tree_only()


        self.progress["value"] = 0

        self.progress["maximum"] = (
            len(districts)
        )


        # ----------------------------------------------------
        # Buttons
        # ----------------------------------------------------

        self.search_button.config(
            state="disabled",

            bg="#93c5fd"
        )


        self.stop_button.config(
            state="normal",

            fg=DANGER,

            bg="#fef2f2"
        )


        # ----------------------------------------------------
        # Status
        # ----------------------------------------------------

        self.header_status.config(
            text="● SEARCHING",

            fg=WARNING
        )


        self.status_label.config(
            text=(
                f"Starting search • "
                f"{category}"
            )
        )


        # ----------------------------------------------------
        # Worker thread
        # ----------------------------------------------------

        thread = threading.Thread(
            target=self.search_worker,

            args=(
                districts,
                category
            ),

            daemon=True
        )


        thread.start()


        self.update_elapsed()


    # ========================================================
    # SEARCH WORKER
    # ========================================================

    def search_worker(
        self,
        districts,
        category
    ):

        total_districts = len(
            districts
        )


        for index, district in enumerate(
            districts,
            start=1
        ):

            # Stop requested
            if self.stop_event.is_set():
                break


            # Update UI
            self.root.after(
                0,

                self.update_progress,

                index - 1,

                total_districts,

                district
            )


            try:

                data = self.query_overpass(
                    district,
                    category
                )


                district_results = []

                seen = set()


                for element in data.get(
                    "elements",
                    []
                ):

                    if self.stop_event.is_set():
                        break


                    result = (
                        self.extract_business(
                            element,
                            district
                        )
                    )


                    # ------------------------------------------------
                    # Duplicate protection
                    # ------------------------------------------------

                    key = (
                        result[
                            "Company Name"
                        ].strip().lower(),

                        str(
                            result[
                                "Latitude"
                            ]
                        ),

                        str(
                            result[
                                "Longitude"
                            ]
                        )
                    )


                    if key in seen:
                        continue


                    seen.add(
                        key
                    )


                    district_results.append(
                        result
                    )


                self.all_results.extend(
                    district_results
                )


                # Add to table
                self.root.after(
                    0,

                    self.add_results_to_tree,

                    district_results
                )


                # Update progress
                self.root.after(
                    0,

                    self.update_progress,

                    index,

                    total_districts,

                    district
                )


            except requests.exceptions.Timeout:

                self.root.after(
                    0,

                    self.set_status,

                    f"Timeout: {district}"
                )


            except requests.exceptions.RequestException as e:

                self.root.after(
                    0,

                    self.set_status,

                    f"Network error: {district}"
                )


            except Exception as e:

                self.root.after(
                    0,

                    self.set_status,

                    f"Error in {district}: "
                    f"{str(e)[:80]}"
                )


        # Finish
        self.root.after(
            0,

            self.search_finished
        )


    # ========================================================
    # UPDATE PROGRESS
    # ========================================================

    def update_progress(
        self,
        completed,
        total,
        district
    ):

        self.progress[
            "maximum"
        ] = total


        self.progress[
            "value"
        ] = completed


        self.status_label.config(
            text=(
                f"{completed}/{total} districts • "
                f"{district}"
            )
        )


        self.update_statistics()


    # ========================================================
    # STATUS
    # ========================================================

    def set_status(
        self,
        text
    ):

        self.status_label.config(
            text=text
        )


    # ========================================================
    # ADD RESULTS
    # ========================================================

    def add_results_to_tree(
        self,
        results
    ):

        for result in results:

            values = [

                result[
                    "District"
                ],

                result[
                    "Company Name"
                ],

                result[
                    "Contact Number"
                ],

                result[
                    "Website"
                ],

                result[
                    "Website Status"
                ],

                result[
                    "Location"
                ],

                result[
                    "Latitude"
                ],

                result[
                    "Longitude"
                ],

                result[
                    "Map Link"
                ]
            ]


            index = len(
                self.tree.get_children()
            )


            # Website color
            if result[
                "Website"
            ]:

                tag = "website"

            else:

                tag = "nowebsite"


            # Alternating rows
            if index % 2 == 0:

                row_tag = "even"

            else:

                row_tag = "odd"


            self.tree.insert(
                "",

                "end",

                values=values,

                tags=(
                    tag,
                    row_tag
                )
            )


        self.update_statistics()


    # ========================================================
    # STATISTICS
    # ========================================================

    def update_statistics(
        self
    ):

        total = len(
            self.all_results
        )


        with_website = sum(

            1

            for x in self.all_results

            if x[
                "Website"
            ]
        )


        without_website = (
            total
            -
            with_website
        )


        districts = len(
            set(

                x[
                    "District"
                ]

                for x in self.all_results
            )
        )


        self.total_card.config(
            text=f"{total:,}"
        )


        self.website_card.config(
            text=f"{with_website:,}"
        )


        self.no_website_card.config(
            text=f"{without_website:,}"
        )


        self.district_card.config(
            text=str(
                districts
            )
        )


    # ========================================================
    # SEARCH FINISHED
    # ========================================================

    def search_finished(
        self
    ):

        self.search_running = False


        self.search_button.config(
            state="normal",

            bg=ACCENT
        )


        self.stop_button.config(
            state="disabled",

            fg=MUTED,

            bg="#f1f5f9"
        )


        elapsed = 0


        if self.start_time:

            elapsed = (
                time.perf_counter()
                -
                self.start_time
            )


        minutes = int(
            elapsed // 60
        )

        seconds = int(
            elapsed % 60
        )


        if self.stop_event.is_set():

            self.header_status.config(
                text="● STOPPED",

                fg=WARNING
            )


            self.status_label.config(
                text=(
                    f"Search stopped • "
                    f"{len(self.all_results):,} "
                    f"results"
                )
            )

        else:

            self.header_status.config(
                text="● COMPLETE",

                fg=SUCCESS
            )


            self.status_label.config(
                text=(
                    f"Search completed • "
                    f"{len(self.all_results):,} "
                    f"businesses"
                )
            )


        self.elapsed_label.config(
            text=(
                f"{minutes:02d}:"
                f"{seconds:02d}"
            )
        )


        self.update_statistics()


    # ========================================================
    # STOP SEARCH
    # ========================================================

    def stop_search(
        self
    ):

        if not self.search_running:
            return


        self.stop_event.set()


        self.header_status.config(
            text="● STOPPING",

            fg=WARNING
        )


        self.status_label.config(
            text="Stopping search..."
        )


    # ========================================================
    # ELAPSED TIMER
    # ========================================================

    def update_elapsed(
        self
    ):

        if not self.search_running:
            return


        if self.start_time:

            elapsed = (
                time.perf_counter()
                -
                self.start_time
            )


            minutes = int(
                elapsed // 60
            )


            seconds = int(
                elapsed % 60
            )


            self.elapsed_label.config(
                text=(
                    f"{minutes:02d}:"
                    f"{seconds:02d}"
                )
            )


        self.root.after(
            500,

            self.update_elapsed
        )


    # ========================================================
    # FILTER TABLE
    # ========================================================

    def apply_table_filter(
        self
    ):

        search_text = (
            self.table_search_var
            .get()
            .strip()
            .lower()
        )


        website_filter = (
            self.website_filter_var.get()
        )


        self.clear_tree_only()


        for result in self.all_results:

            searchable = " ".join(

                str(value)

                for value
                in result.values()
            ).lower()


            # Text filter
            if search_text not in searchable:
                continue


            # Website filter
            if (
                website_filter
                ==
                "WITH WEBSITE"

                and

                not result[
                    "Website"
                ]
            ):

                continue


            if (
                website_filter
                ==
                "WITHOUT WEBSITE"

                and

                result[
                    "Website"
                ]
            ):

                continue


            values = [

                result[
                    "District"
                ],

                result[
                    "Company Name"
                ],

                result[
                    "Contact Number"
                ],

                result[
                    "Website"
                ],

                result[
                    "Website Status"
                ],

                result[
                    "Location"
                ],

                result[
                    "Latitude"
                ],

                result[
                    "Longitude"
                ],

                result[
                    "Map Link"
                ]
            ]


            index = len(
                self.tree.get_children()
            )


            if result[
                "Website"
            ]:

                tag = "website"

            else:

                tag = "nowebsite"


            row_tag = (
                "even"
                if index % 2 == 0
                else "odd"
            )


            self.tree.insert(
                "",

                "end",

                values=values,

                tags=(
                    tag,
                    row_tag
                )
            )


    # ========================================================
    # CLEAR TREE
    # ========================================================

    def clear_tree_only(
        self
    ):

        for item in self.tree.get_children():

            self.tree.delete(
                item
            )


    # ========================================================
    # CLEAR RESULTS
    # ========================================================

    def clear_results(
        self
    ):

        if self.search_running:

            messagebox.showwarning(
                "Search Running",

                "Please stop the current search first."
            )

            return


        self.all_results = []


        self.clear_tree_only()


        self.table_search_var.set(
            ""
        )


        self.website_filter_var.set(
            "ALL"
        )


        self.progress[
            "value"
        ] = 0


        self.status_label.config(
            text="Ready to search"
        )


        self.elapsed_label.config(
            text="00:00"
        )


        self.header_status.config(
            text="● READY",

            fg=SUCCESS
        )


        self.update_statistics()


    # ========================================================
    # OPEN SELECTED MAP
    # ========================================================

    def open_selected_map(
        self
    ):

        selected = (
            self.tree.selection()
        )


        if not selected:

            messagebox.showinfo(
                "Select Business",

                "Please select a business first."
            )

            return


        values = self.tree.item(
            selected[0],

            "values"
        )


        map_link = values[8]


        if map_link:

            webbrowser.open(
                map_link
            )

        else:

            messagebox.showwarning(
                "Map Unavailable",

                "No coordinates are available."
            )


    # ========================================================
    # OPEN WEBSITE
    # ========================================================

    def open_selected_website(
        self
    ):

        selected = (
            self.tree.selection()
        )


        if not selected:

            messagebox.showinfo(
                "Select Business",

                "Please select a business first."
            )

            return


        values = self.tree.item(
            selected[0],

            "values"
        )


        website = values[3]


        if not website:

            messagebox.showinfo(
                "No Website",

                "This business does not have a website listed."
            )

            return


        if not re.match(
            r"^https?://",

            website,

            re.IGNORECASE
        ):

            website = (
                "https://"
                +
                website
            )


        webbrowser.open(
            website
        )


    # ========================================================
    # DOUBLE CLICK ROW
    # ========================================================

    def double_click_row(
        self,
        event
    ):

        selected = (
            self.tree.selection()
        )


        if not selected:
            return


        values = self.tree.item(
            selected[0],

            "values"
        )


        website = values[3]

        map_link = values[8]


        if website:

            if not re.match(
                r"^https?://",

                website,

                re.IGNORECASE
            ):

                website = (
                    "https://"
                    +
                    website
                )


            webbrowser.open(
                website
            )


        elif map_link:

            webbrowser.open(
                map_link
            )


    # ========================================================
    # SORT TABLE
    # ========================================================

    def sort_column(
        self,
        column,
        reverse
    ):

        data = [

            (
                self.tree.set(
                    child,
                    column
                ),

                child
            )

            for child
            in self.tree.get_children("")
        ]


        try:

            data.sort(

                key=lambda x:
                float(x[0])
                if x[0]
                else 0,

                reverse=reverse
            )


        except ValueError:

            data.sort(

                key=lambda x:
                x[0].lower(),

                reverse=reverse
            )


        for index, (_, child) in enumerate(
            data
        ):

            self.tree.move(
                child,

                "",

                index
            )


        self.tree.heading(

            column,

            command=lambda:
            self.sort_column(
                column,

                not reverse
            )
        )


    # ========================================================
    # EXPORT EXCEL
    # ========================================================

    def export_excel(
        self
    ):

        if not self.all_results:

            messagebox.showinfo(
                "No Data",

                "There are no results to export."
            )

            return


        file_path = (
            filedialog
            .asksaveasfilename(
                title="Save Business Report",

                defaultextension=".xlsx",

                filetypes=[
                    (
                        "Excel Workbook",
                        "*.xlsx"
                    )
                ]
            )
        )


        if not file_path:
            return


        try:

            df = pd.DataFrame(
                self.all_results
            )


            with pd.ExcelWriter(
                file_path,

                engine="openpyxl"
            ) as writer:


                # --------------------------------------------
                # All businesses
                # --------------------------------------------

                df.to_excel(
                    writer,

                    sheet_name="All Businesses",

                    index=False
                )


                # --------------------------------------------
                # With website
                # --------------------------------------------

                with_website = df[
                    df[
                        "Website"
                    ]
                    .astype(str)
                    .str.strip()
                    != ""
                ]


                with_website.to_excel(
                    writer,

                    sheet_name="With Website",

                    index=False
                )


                # --------------------------------------------
                # Without website
                # --------------------------------------------

                without_website = df[
                    df[
                        "Website"
                    ]
                    .astype(str)
                    .str.strip()
                    == ""
                ]


                without_website.to_excel(
                    writer,

                    sheet_name="Without Website",

                    index=False
                )


                # --------------------------------------------
                # District sheets
                # --------------------------------------------

                for district in sorted(

                    df[
                        "District"
                    ]
                    .dropna()
                    .unique()
                ):

                    district_df = df[
                        df[
                            "District"
                        ]
                        ==
                        district
                    ]


                    sheet_name = (
                        self.safe_sheet_name(
                            district
                        )
                    )


                    district_df.to_excel(
                        writer,

                        sheet_name=sheet_name,

                        index=False
                    )


            # Format Excel
            self.format_excel(
                file_path
            )


            messagebox.showinfo(
                "Export Complete",

                (
                    "Excel report created successfully.\n\n"

                    f"Businesses: "
                    f"{len(df):,}\n\n"

                    f"File:\n"
                    f"{file_path}"
                )
            )


        except Exception as e:

            messagebox.showerror(
                "Export Error",

                str(e)
            )


    # ========================================================
    # SAFE SHEET NAME
    # ========================================================

    def safe_sheet_name(
        self,
        name
    ):

        name = re.sub(

            r'[\[\]\:\*\?\/\\]',

            '',

            name
        )


        name = name[:31]


        return (
            name
            or
            "District"
        )


    # ========================================================
    # FORMAT EXCEL
    # ========================================================

    def format_excel(
        self,
        file_path
    ):

        workbook = load_workbook(
            file_path
        )


        header_fill = PatternFill(

            fill_type="solid",

            fgColor="2563EB"
        )


        header_font = Font(

            bold=True,

            color="FFFFFF"
        )


        for sheet in workbook.worksheets:

            # Freeze header
            sheet.freeze_panes = "A2"


            # Filter
            sheet.auto_filter.ref = (
                sheet.dimensions
            )


            # Header formatting
            for cell in sheet[1]:

                cell.fill = (
                    header_fill
                )

                cell.font = (
                    header_font
                )

                cell.alignment = (
                    Alignment(
                        horizontal="center",
                        vertical="center"
                    )
                )


            # Column widths
            for column_cells in sheet.columns:

                max_length = 0


                for cell in column_cells:

                    try:

                        length = len(
                            str(
                                cell.value
                            )
                        )


                        if length > max_length:

                            max_length = (
                                length
                            )

                    except Exception:

                        pass


                width = min(

                    max(
                        max_length + 2,

                        12
                    ),

                    45
                )


                column_letter = (
                    get_column_letter(
                        column_cells[0].column
                    )
                )


                sheet.column_dimensions[
                    column_letter
                ].width = width


        workbook.save(
            file_path
        )


# ============================================================
# APPLICATION START
# ============================================================

if __name__ == "__main__":

    root = tk.Tk()

    app = BusinessFinderApp(
        root
    )

    root.mainloop()