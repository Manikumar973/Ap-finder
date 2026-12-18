
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import requests
import threading
import pandas as pd
import webbrowser


# ============================================================
# CONFIGURATION
# ============================================================

OVERPASS_URL = "https://overpass-api.de/api/interpreter"

USER_AGENT = "BusinessFinder/1.0"


# ============================================================
# BUSINESS FINDER APPLICATION
# ============================================================

class BusinessFinderApp:

    def __init__(self, root):

        self.root = root

        self.root.title("Business Finder - OpenStreetMap")

        self.root.geometry("1400x750")

        self.results = []

        # ----------------------------------------------------
        # TITLE
        # ----------------------------------------------------

        title = tk.Label(
            root,
            text="Business Finder",
            font=("Arial", 22, "bold")
        )

        title.pack(pady=10)

        # ----------------------------------------------------
        # SEARCH FRAME
        # ----------------------------------------------------

        search_frame = tk.Frame(root)

        search_frame.pack(pady=10)

        # District

        tk.Label(
            search_frame,
            text="District:"
        ).grid(
            row=0,
            column=0,
            padx=5
        )

        self.district_entry = tk.Entry(
            search_frame,
            width=25
        )

        self.district_entry.grid(
            row=0,
            column=1,
            padx=5
        )

        self.district_entry.insert(
            0,
            "Guntur"
        )

        # Category

        tk.Label(
            search_frame,
            text="Category:"
        ).grid(
            row=0,
            column=2,
            padx=5
        )

        self.category_entry = tk.Entry(
            search_frame,
            width=25
        )

        self.category_entry.grid(
            row=0,
            column=3,
            padx=5
        )

        self.category_entry.insert(
            0,
            "restaurant"
        )

        # Search button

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

        filter_frame = tk.Frame(root)

        filter_frame.pack(pady=5)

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
            text="Enter district and category, then click Search.",
            font=("Arial", 11)
        )

        self.status_label.pack(
            pady=5
        )

        # ----------------------------------------------------
        # COUNTS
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
        # TABLE FRAME
        # ----------------------------------------------------

        table_frame = tk.Frame(root)

        table_frame.pack(
            fill=tk.BOTH,
            expand=True,
            padx=10,
            pady=10
        )

        columns = (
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

        # Headings

        for column in columns:

            self.tree.heading(
                column,
                text=column
            )

        # Column widths

        self.tree.column(
            "Company Name",
            width=200
        )

        self.tree.column(
            "Contact Number",
            width=130
        )

        self.tree.column(
            "Website",
            width=220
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

        # Scrollbars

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
        # BUTTON FRAME
        # ----------------------------------------------------

        button_frame = tk.Frame(root)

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

        district = self.district_entry.get().strip()

        category = self.category_entry.get().strip()

        if not district:

            messagebox.showwarning(
                "Missing District",
                "Please enter a district."
            )

            return

        if not category:

            messagebox.showwarning(
                "Missing Category",
                "Please enter a business category."
            )

            return

        self.search_button.config(
            state=tk.DISABLED
        )

        self.status_label.config(
            text=f"Searching {category} businesses in {district}..."
        )

        self.clear_table()

        thread = threading.Thread(
            target=self.search_businesses,
            args=(district, category),
            daemon=True
        )

        thread.start()


    # ========================================================
    # SEARCH BUSINESSES USING OVERPASS
    # ========================================================

    def search_businesses(self, district, category):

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

        category_lower = category.strip().lower()

        # ----------------------------------------------------
        # CHECK CATEGORY
        # ----------------------------------------------------

        if category_lower not in category_map:

            self.root.after(
                0,
                lambda: self.search_failed(
                    "Category not supported yet.\n\n"
                    "Supported categories:\n"
                    "restaurant\n"
                    "hotel\n"
                    "hospital\n"
                    "pharmacy\n"
                    "school\n"
                    "college\n"
                    "bank\n"
                    "bakery\n"
                    "supermarket\n"
                    "clothing\n"
                    "electronics\n"
                    "jewellery\n"
                    "salon\n"
                    "gym"
                )
            )

            return

        # ----------------------------------------------------
        # BUILD CATEGORY QUERY
        # ----------------------------------------------------

        queries = []

        for key, value in category_map[category_lower]:

            queries.append(
                f'nwr["{key}"="{value}"](area.searchArea);'
            )

        category_query = "\n".join(
            queries
        )

        # ----------------------------------------------------
        # OVERPASS QUERY
        # ----------------------------------------------------

        query = f"""
[out:json][timeout:120];

area["name"="{district}"]["boundary"="administrative"]->.searchArea;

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
                timeout=150
            )

            response.raise_for_status()

            data = response.json()

            elements = data.get(
                "elements",
                []
            )

            results = []

            # ------------------------------------------------
            # PROCESS RESULTS
            # ------------------------------------------------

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

                # --------------------------------------------
                # COORDINATES
                # --------------------------------------------

                if element.get("type") == "node":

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

                # --------------------------------------------
                # PHONE
                # --------------------------------------------

                phone = (

                    tags.get("phone")

                    or tags.get("contact:phone")

                    or tags.get("telephone")

                    or tags.get("contact:mobile")

                    or "Not Available"

                )

                # --------------------------------------------
                # WEBSITE
                # --------------------------------------------

                website = (

                    tags.get("website")

                    or tags.get("contact:website")

                    or tags.get("url")

                )

                if website:

                    website_status = "WITH WEBSITE"

                else:

                    website = "Not Available"

                    website_status = "WITHOUT WEBSITE"

                # --------------------------------------------
                # ADDRESS
                # --------------------------------------------

                address_parts = [

                    tags.get("addr:housenumber"),

                    tags.get("addr:street"),

                    tags.get("addr:place"),

                    tags.get("addr:suburb"),

                    tags.get("addr:neighbourhood"),

                    tags.get("addr:city"),

                    tags.get("addr:district"),

                    tags.get("addr:state"),

                    tags.get("addr:postcode")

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

                # --------------------------------------------
                # OSM MAP LINK
                # --------------------------------------------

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

                    map_link = "Not Available"

                # --------------------------------------------
                # ADD RESULT
                # --------------------------------------------

                results.append({

                    "Company Name": name,

                    "Contact Number": phone,

                    "Website": website,

                    "Website Status": website_status,

                    "Location": address,

                    "Latitude": latitude,

                    "Longitude": longitude,

                    "Map Link": map_link

                })

            # ------------------------------------------------
            # REMOVE DUPLICATES
            # ------------------------------------------------

            unique = {}

            for item in results:

                key = (

                    item["Company Name"].lower(),

                    str(item["Latitude"]),

                    str(item["Longitude"])

                )

                unique[key] = item

            results = list(
                unique.values()
            )

            # ------------------------------------------------
            # SEND RESULTS TO UI
            # ------------------------------------------------

            self.root.after(
                0,
                lambda: self.search_completed(
                    results
                )
            )

        except Exception as error:

            self.root.after(
                0,
                lambda: self.search_failed(
                    str(error)
                )
            )


    # ========================================================
    # SEARCH COMPLETED
    # ========================================================

    def search_completed(self, results):

        self.results = results

        self.search_button.config(
            state=tk.NORMAL
        )

        self.status_label.config(
            text=f"Search completed. Found {len(results)} businesses."
        )

        self.update_counts()

        self.display_results(
            results
        )


    # ========================================================
    # SEARCH FAILED
    # ========================================================

    def search_failed(self, error):

        self.search_button.config(
            state=tk.NORMAL
        )

        self.status_label.config(
            text="Search failed."

        )

        messagebox.showerror(
            "Search Error",
            str(error)
        )


    # ========================================================
    # DISPLAY RESULTS
    # ========================================================

    def display_results(self, results):

        self.clear_table()

        for item in results:

            self.tree.insert(
                "",
                tk.END,
                values=(

                    item["Company Name"],

                    item["Contact Number"],

                    item["Website"],

                    item["Website Status"],

                    item["Location"],

                    item["Latitude"],

                    item["Longitude"],

                    item["Map Link"]

                )
            )


    # ========================================================
    # APPLY WEBSITE FILTER
    # ========================================================

    def apply_filter(self, event=None):

        selected = self.website_filter.get()

        if selected == "ALL":

            filtered = self.results

        elif selected == "WITH WEBSITE":

            filtered = [

                item

                for item in self.results

                if item["Website Status"] == "WITH WEBSITE"

            ]

        else:

            filtered = [

                item

                for item in self.results

                if item["Website Status"] == "WITHOUT WEBSITE"

            ]

        self.display_results(
            filtered
        )


    # ========================================================
    # UPDATE COUNTS
    # ========================================================

    def update_counts(self):

        total = len(
            self.results
        )

        with_website = sum(

            1

            for item in self.results

            if item["Website Status"] == "WITH WEBSITE"

        )

        without_website = sum(

            1

            for item in self.results

            if item["Website Status"] == "WITHOUT WEBSITE"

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

        self.update_counts()

        self.status_label.config(
            text="Results cleared."
        )


    # ========================================================
    # OPEN SELECTED MAP
    # ========================================================

    def open_selected_map(self):

        selected = self.tree.selection()

        if not selected:

            messagebox.showwarning(
                "No Selection",
                "Please select a business first."
            )

            return

        item = self.tree.item(
            selected[0]
        )

        values = item.get(
            "values",
            []
        )

        if len(values) < 8:

            return

        map_link = values[7]

        if map_link == "Not Available":

            messagebox.showwarning(
                "Map Unavailable",
                "Map link is not available."
            )

            return

        webbrowser.open(
            map_link
        )


    # ========================================================
    # EXPORT TO EXCEL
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
                all_data["Website Status"]
                == "WITH WEBSITE"
            ]

            without_data = all_data[
                all_data["Website Status"]
                == "WITHOUT WEBSITE"
            ]

            with pd.ExcelWriter(
                filename,
                engine="openpyxl"
            ) as writer:

                all_data.to_excel(

                    writer,

                    sheet_name="All Businesses",

                    index=False

                )

                with_data.to_excel(

                    writer,

                    sheet_name="With Website",

                    index=False

                )

                without_data.to_excel(

                    writer,

                    sheet_name="Without Website",

                    index=False

                )

            messagebox.showinfo(

                "Export Successful",

                f"Excel file created successfully.\n\n"
                f"{filename}"

            )

        except Exception as error:

            messagebox.showerror(

                "Export Error",

                str(error)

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
