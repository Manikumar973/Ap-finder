
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import requests
import threading
import pandas as pd
import webbrowser
import re


# ============================================================
# CONFIGURATION
# ============================================================

OVERPASS_URL = "https://overpass-api.de/api/interpreter"

USER_AGENT = "APBusinessFinder/1.0"

# Current Andhra Pradesh districts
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
# BUSINESS FINDER
# ============================================================

class BusinessFinderApp:

    def __init__(self, root):

        self.root = root

        self.root.title(
            "Andhra Pradesh Business Finder - OpenStreetMap"
        )

        self.root.geometry(
            "1500x800"
        )

        self.results = []

        # ----------------------------------------------------
        # TITLE
        # ----------------------------------------------------

        title = tk.Label(
            root,
            text="Andhra Pradesh Business Finder",
            font=("Arial", 22, "bold")
        )

        title.pack(
            pady=10
        )

        # ----------------------------------------------------
        # SEARCH FRAME
        # ----------------------------------------------------

        search_frame = tk.Frame(
            root
        )

        search_frame.pack(
            pady=10
        )

        # ----------------------------------------------------
        # DISTRICT
        # ----------------------------------------------------

        tk.Label(
            search_frame,
            text="District:",
            font=("Arial", 11)
        ).grid(
            row=0,
            column=0,
            padx=5
        )

        self.district_combo = ttk.Combobox(
            search_frame,
            values=["ALL DISTRICTS"] + AP_DISTRICTS,
            state="readonly",
            width=30
        )

        self.district_combo.current(0)

        self.district_combo.grid(
            row=0,
            column=1,
            padx=5
        )

        # ----------------------------------------------------
        # CATEGORY
        # ----------------------------------------------------

        tk.Label(
            search_frame,
            text="Category:",
            font=("Arial", 11)
        ).grid(
            row=0,
            column=2,
            padx=5
        )

        self.category_combo = ttk.Combobox(
            search_frame,
            values=[
                "restaurant",
                "hotel",
                "hospital",
                "pharmacy",
                "school",
                "college",
                "bank",
                "bakery",
                "supermarket",
                "clothing",
                "electronics",
                "jewellery",
                "salon",
                "gym"
            ],
            state="readonly",
            width=25
        )

        self.category_combo.current(0)

        self.category_combo.grid(
            row=0,
            column=3,
            padx=5
        )

        # ----------------------------------------------------
        # SEARCH BUTTON
        # ----------------------------------------------------

        self.search_button = tk.Button(
            search_frame,
            text="Search Businesses",
            command=self.start_search,
            width=20
        )

        self.search_button.grid(
            row=0,
            column=4,
            padx=10
        )

        # ----------------------------------------------------
        # WEBSITE FILTER
        # ----------------------------------------------------

        filter_frame = tk.Frame(
            root
        )

        filter_frame.pack(
            pady=5
        )

        tk.Label(
            filter_frame,
            text="Website Filter:"
        ).pack(
            side=tk.LEFT,
            padx=5
        )

        self.website_filter = ttk.Combobox(
            filter_frame,
            values=[
                "ALL",
                "WITH WEBSITE",
                "WITHOUT WEBSITE"
            ],
            state="readonly",
            width=20
        )

        self.website_filter.current(0)

        self.website_filter.pack(
            side=tk.LEFT,
            padx=5
        )

        self.website_filter.bind(
            "<<ComboboxSelected>>",
            self.apply_filter
        )

        # ----------------------------------------------------
        # STATUS
        # ----------------------------------------------------

        self.status_label = tk.Label(
            root,
            text="Select district and category.",
            font=("Arial", 11)
        )

        self.status_label.pack(
            pady=5
        )

        # ----------------------------------------------------
        # PROGRESS
        # ----------------------------------------------------

        self.progress = ttk.Progressbar(
            root,
            orient="horizontal",
            length=600,
            mode="determinate"
        )

        self.progress.pack(
            pady=5
        )

        # ----------------------------------------------------
        # COUNT
        # ----------------------------------------------------

        self.count_label = tk.Label(
            root,
            text="Total: 0 | With Website: 0 | Without Website: 0",
            font=("Arial", 11, "bold")
        )

        self.count_label.pack(
            pady=5
        )

        # ----------------------------------------------------
        # TABLE
        # ----------------------------------------------------

        table_frame = tk.Frame(
            root
        )

        table_frame.pack(
            fill=tk.BOTH,
            expand=True,
            padx=10,
            pady=10
        )

        columns = (
            "District",
            "Company Name",
            "Contact Number",
            "Website",
            "Website Status",
            "Location",
            "Latitude",
            "Longitude",
            "Map Link"
        )

        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings"
        )

        for column in columns:

            self.tree.heading(
                column,
                text=column
            )

        self.tree.column(
            "District",
            width=180
        )

        self.tree.column(
            "Company Name",
            width=220
        )

        self.tree.column(
            "Contact Number",
            width=140
        )

        self.tree.column(
            "Website",
            width=250
        )

        self.tree.column(
            "Website Status",
            width=150
        )

        self.tree.column(
            "Location",
            width=300
        )

        self.tree.column(
            "Latitude",
            width=100
        )

        self.tree.column(
            "Longitude",
            width=100
        )

        self.tree.column(
            "Map Link",
            width=250
        )

        vertical_scroll = ttk.Scrollbar(
            table_frame,
            orient=tk.VERTICAL,
            command=self.tree.yview
        )

        horizontal_scroll = ttk.Scrollbar(
            table_frame,
            orient=tk.HORIZONTAL,
            command=self.tree.xview
        )

        self.tree.configure(
            yscrollcommand=vertical_scroll.set,
            xscrollcommand=horizontal_scroll.set
        )

        vertical_scroll.pack(
            side=tk.RIGHT,
            fill=tk.Y
        )

        horizontal_scroll.pack(
            side=tk.BOTTOM,
            fill=tk.X
        )

        self.tree.pack(
            fill=tk.BOTH,
            expand=True
        )

        # ----------------------------------------------------
        # BUTTONS
        # ----------------------------------------------------

        button_frame = tk.Frame(
            root
        )

        button_frame.pack(
            pady=10
        )

        tk.Button(
            button_frame,
            text="Open Selected Map",
            command=self.open_selected_map,
            width=20
        ).pack(
            side=tk.LEFT,
            padx=5
        )

        tk.Button(
            button_frame,
            text="Export to Excel",
            command=self.export_excel,
            width=20
        ).pack(
            side=tk.LEFT,
            padx=5
        )

        tk.Button(
            button_frame,
            text="Clear Results",
            command=self.clear_results,
            width=20
        ).pack(
            side=tk.LEFT,
            padx=5
        )


    # ========================================================
    # START SEARCH
    # ========================================================

    def start_search(self):

        district = self.district_combo.get()

        category = self.category_combo.get()

        if not district:

            messagebox.showwarning(
                "District",
                "Please select a district."
            )

            return

        if not category:

            messagebox.showwarning(
                "Category",
                "Please select a category."
            )

            return

        self.search_button.config(
            state=tk.DISABLED
        )

        self.results = []

        self.clear_table()

        self.website_filter.current(0)

        self.progress["value"] = 0

        if district == "ALL DISTRICTS":

            districts = AP_DISTRICTS.copy()

        else:

            districts = [district]

        thread = threading.Thread(
            target=self.search_districts,
            args=(districts, category),
            daemon=True
        )

        thread.start()


    # ========================================================
    # SEARCH DISTRICTS ONE BY ONE
    # ========================================================

    def search_districts(
        self,
        districts,
        category
    ):

        all_results = []

        total_districts = len(
            districts
        )

        for index, district in enumerate(
            districts,
            start=1
        ):

            self.root.after(
                0,
                lambda d=district, i=index:
                self.update_progress(
                    d,
                    i,
                    total_districts
                )
            )

            district_results = self.search_one_district(
                district,
                category
            )

            all_results.extend(
                district_results
            )

        # ----------------------------------------------------
        # REMOVE DUPLICATES
        # ----------------------------------------------------

        unique = {}

        for item in all_results:

            name = item.get(
                "Company Name",
                ""
            )

            latitude = item.get(
                "Latitude"
            )

            longitude = item.get(
                "Longitude"
            )

            key = (
                name.strip().lower(),
                str(latitude),
                str(longitude)
            )

            unique[key] = item

        all_results = list(
            unique.values()
        )

        self.root.after(
            0,
            lambda: self.search_completed(
                all_results
            )
        )


    # ========================================================
    # SEARCH ONE DISTRICT
    # ========================================================

    def search_one_district(
        self,
        district,
        category
    ):

        category_map = {

            "restaurant": [
                ("amenity", "restaurant")
            ],

            "hotel": [
                ("tourism", "hotel")
            ],

            "hospital": [
                ("amenity", "hospital"),
                ("healthcare", "hospital")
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
                ("shop", "hairdresser")
            ],

            "gym": [
                ("leisure", "fitness_centre")
            ]
        }

        category_lower = category.lower()

        queries = []

        for key, value in category_map[
            category_lower
        ]:

            queries.append(
                f'nwr["{key}"="{value}"](area.searchArea);'
            )

        category_query = "\n".join(
            queries
        )

        # ----------------------------------------------------
        # DISTRICT AREA QUERY
        # ----------------------------------------------------

        query = f"""
[out:json][timeout:180];

area
["name"="{district}"]
["boundary"="administrative"]
["admin_level"="5"]
->.searchArea;

(
    {category_query}
);

out center;
"""

        try:

            response = requests.post(
                OVERPASS_URL,
                data=query,
                headers={
                    "User-Agent": USER_AGENT
                },
                timeout=220
            )

            response.raise_for_status()

            data = response.json()

            elements = data.get(
                "elements",
                []
            )

            results = []

            for element in elements:

                tags = element.get(
                    "tags",
                    {}
                )

                name = tags.get(
                    "name"
                )

                if not name:

                    continue

                # ------------------------------------------------
                # COORDINATES
                # ------------------------------------------------

                if element.get(
                    "type"
                ) == "node":

                    latitude = element.get(
                        "lat"
                    )

                    longitude = element.get(
                        "lon"
                    )

                else:

                    center = element.get(
                        "center",
                        {}
                    )

                    latitude = center.get(
                        "lat"
                    )

                    longitude = center.get(
                        "lon"
                    )

                # ------------------------------------------------
                # PHONE
                # ------------------------------------------------

                phone = (

                    tags.get("phone")

                    or tags.get("contact:phone")

                    or tags.get("telephone")

                    or tags.get("contact:mobile")

                    or "Not Available"
                )

                # ------------------------------------------------
                # WEBSITE
                # ------------------------------------------------

                website = (

                    tags.get("website")

                    or tags.get("contact:website")

                    or tags.get("url")
                )

                if website:

                    website_status = (
                        "WITH WEBSITE"
                    )

                else:

                    website = (
                        "Not Available"
                    )

                    website_status = (
                        "WITHOUT WEBSITE"
                    )

                # ------------------------------------------------
                # ADDRESS
                # ------------------------------------------------

                address_parts = [

                    tags.get(
                        "addr:housenumber"
                    ),

                    tags.get(
                        "addr:street"
                    ),

                    tags.get(
                        "addr:place"
                    ),

                    tags.get(
                        "addr:suburb"
                    ),

                    tags.get(
                        "addr:neighbourhood"
                    ),

                    tags.get(
                        "addr:city"
                    ),

                    tags.get(
                        "addr:district"
                    ),

                    tags.get(
                        "addr:state"
                    ),

                    tags.get(
                        "addr:postcode"
                    )
                ]

                address = ", ".join(

                    str(part)

                    for part in address_parts

                    if part
                )

                if not address:

                    address = (
                        f"{district}, "
                        "Andhra Pradesh, India"
                    )

                # ------------------------------------------------
                # MAP LINK
                # ------------------------------------------------

                osm_id = element.get(
                    "id"
                )

                element_type = element.get(
                    "type"
                )

                if element_type == "node":

                    map_link = (
                        "https://www.openstreetmap.org/"
                        f"node/{osm_id}"
                    )

                elif element_type == "way":

                    map_link = (
                        "https://www.openstreetmap.org/"
                        f"way/{osm_id}"
                    )

                elif element_type == "relation":

                    map_link = (
                        "https://www.openstreetmap.org/"
                        f"relation/{osm_id}"
                    )

                else:

                    map_link = (
                        "Not Available"
                    )

                # ------------------------------------------------
                # RESULT
                # ------------------------------------------------

                results.append({

                    "District": district,

                    "Company Name": name,

                    "Contact Number": phone,

                    "Website": website,

                    "Website Status": website_status,

                    "Location": address,

                    "Latitude": latitude,

                    "Longitude": longitude,

                    "Map Link": map_link
                })

            return results

        except Exception as error:

            print(
                f"Error searching {district}: {error}"
            )

            return []


    # ========================================================
    # PROGRESS
    # ========================================================

    def update_progress(
        self,
        district,
        current,
        total
    ):

        percentage = (
            current / total
        ) * 100

        self.progress["maximum"] = 100

        self.progress["value"] = (
            percentage
        )

        self.status_label.config(

            text=(
                f"Searching district "
                f"{current}/{total}: "
                f"{district}"
            )
        )


    # ========================================================
    # SEARCH COMPLETED
    # ========================================================

    def search_completed(
        self,
        results
    ):

        self.results = results

        self.search_button.config(
            state=tk.NORMAL
        )

        self.progress["value"] = 100

        self.status_label.config(

            text=(
                f"Completed. "
                f"Found {len(results)} businesses."
            )
        )

        self.update_counts()

        self.display_results(
            results
        )


    # ========================================================
    # DISPLAY RESULTS
    # ========================================================

    def display_results(
        self,
        results
    ):

        self.clear_table()

        for item in results:

            self.tree.insert(

                "",

                tk.END,

                values=(

                    item.get(
                        "District",
                        ""
                    ),

                    item.get(
                        "Company Name",
                        ""
                    ),

                    item.get(
                        "Contact Number",
                        ""
                    ),

                    item.get(
                        "Website",
                        ""
                    ),

                    item.get(
                        "Website Status",
                        ""
                    ),

                    item.get(
                        "Location",
                        ""
                    ),

                    item.get(
                        "Latitude",
                        ""
                    ),

                    item.get(
                        "Longitude",
                        ""
                    ),

                    item.get(
                        "Map Link",
                        ""
                    )
                )
            )


    # ========================================================
    # WEBSITE FILTER
    # ========================================================

    def apply_filter(
        self,
        event=None
    ):

        selected = (
            self.website_filter.get()
        )

        if selected == "ALL":

            filtered = self.results

        elif selected == "WITH WEBSITE":

            filtered = [

                item

                for item in self.results

                if item[
                    "Website Status"
                ] == "WITH WEBSITE"
            ]

        else:

            filtered = [

                item

                for item in self.results

                if item[
                    "Website Status"
                ] == "WITHOUT WEBSITE"
            ]

        self.display_results(
            filtered
        )


    # ========================================================
    # COUNTS
    # ========================================================

    def update_counts(self):

        total = len(
            self.results
        )

        with_website = sum(

            1

            for item in self.results

            if item[
                "Website Status"
            ] == "WITH WEBSITE"
        )

        without_website = sum(

            1

            for item in self.results

            if item[
                "Website Status"
            ] == "WITHOUT WEBSITE"
        )

        self.count_label.config(

            text=(
                f"Total: {total} | "
                f"With Website: {with_website} | "
                f"Without Website: {without_website}"
            )
        )


    # ========================================================
    # CLEAR TABLE
    # ========================================================

    def clear_table(self):

        for item in self.tree.get_children():

            self.tree.delete(
                item
            )


    # ========================================================
    # CLEAR RESULTS
    # ========================================================

    def clear_results(self):

        self.results = []

        self.clear_table()

        self.progress["value"] = 0

        self.update_counts()

        self.status_label.config(
            text="Results cleared."
        )


    # ========================================================
    # OPEN MAP
    # ========================================================

    def open_selected_map(self):

        selected = self.tree.selection()

        if not selected:

            messagebox.showwarning(
                "No Selection",
                "Please select a business first."
            )

            return

        values = self.tree.item(
            selected[0]
        ).get(
            "values",
            []
        )

        if len(values) < 9:

            return

        map_link = values[8]

        if map_link == "Not Available":

            messagebox.showwarning(
                "Map",
                "Map link is not available."
            )

            return

        webbrowser.open(
            map_link
        )


    # ========================================================
    # EXCEL EXPORT
    # ========================================================

    def export_excel(self):

        if not self.results:

            messagebox.showwarning(
                "No Data",
                "There are no results to export."
            )

            return

        filename = filedialog.asksaveasfilename(

            title="Save Excel File",

            defaultextension=".xlsx",

            filetypes=[
                (
                    "Excel files",
                    "*.xlsx"
                )
            ]
        )

        if not filename:

            return

        try:

            all_data = pd.DataFrame(
                self.results
            )

            with_data = all_data[
                all_data[
                    "Website Status"
                ] == "WITH WEBSITE"
            ]

            without_data = all_data[
                all_data[
                    "Website Status"
                ] == "WITHOUT WEBSITE"
            ]

            with pd.ExcelWriter(
                filename,
                engine="openpyxl"
            ) as writer:

                # --------------------------------------------
                # ALL BUSINESSES
                # --------------------------------------------

                all_data.to_excel(

                    writer,

                    sheet_name="All Businesses",

                    index=False
                )

                # --------------------------------------------
                # WITH WEBSITE
                # --------------------------------------------

                with_data.to_excel(

                    writer,

                    sheet_name="With Website",

                    index=False
                )

                # --------------------------------------------
                # WITHOUT WEBSITE
                # --------------------------------------------

                without_data.to_excel(

                    writer,

                    sheet_name="Without Website",

                    index=False
                )

                # --------------------------------------------
                # DISTRICT-WISE SHEETS
                # --------------------------------------------

                for district in AP_DISTRICTS:

                    district_data = all_data[
                        all_data[
                            "District"
                        ] == district
                    ]

                    if district_data.empty:

                        continue

                    # Excel sheet names have a
                    # maximum of 31 characters.

                    sheet_name = re.sub(
                        r"[\[\]\:\*\?\/\\]",
                        "",
                        district
                    )[:31]

                    district_data.to_excel(

                        writer,

                        sheet_name=sheet_name,

                        index=False
                    )

            messagebox.showinfo(

                "Export Successful",

                "Excel file created successfully.\n\n"
                f"{filename}"
            )

        except Exception as error:

            messagebox.showerror(

                "Export Error",

                str(error)
            )


# ============================================================
# START APPLICATION
# ============================================================

if __name__ == "__main__":

    root = tk.Tk()

    app = BusinessFinderApp(
        root
    )

    root.mainloop()
