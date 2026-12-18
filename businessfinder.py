import tkinter as tk
from tkinter import ttk, messagebox
import requests
import pandas as pd
import threading
import webbrowser


OVERPASS_URL = "https://overpass-api.de/api/interpreter"

USER_AGENT = "BusinessFinder/1.0"


class BusinessFinderApp:

    def __init__(self, root):

        self.root = root
        self.root.title("Business Finder")
        self.root.geometry("1200x700")

        self.results = []
        self.filtered_results = []

        self.create_ui()

    # ==========================================================
    # UI
    # ==========================================================

    def create_ui(self):

        # ---------------- HEADER ----------------

        title = tk.Label(
            self.root,
            text="Business Finder",
            font=("Arial", 22, "bold")
        )

        title.pack(pady=15)

        # ---------------- SEARCH FRAME ----------------

        search_frame = tk.Frame(self.root)

        search_frame.pack(pady=5)

        tk.Label(
            search_frame,
            text="District:"
        ).grid(row=0, column=0, padx=5)

        self.district_entry = tk.Entry(
            search_frame,
            width=25
        )

        self.district_entry.grid(
            row=0,
            column=1,
            padx=5
        )

        tk.Label(
            search_frame,
            text="Business Category:"
        ).grid(row=0, column=2, padx=5)

        self.category_entry = tk.Entry(
            search_frame,
            width=25
        )

        self.category_entry.grid(
            row=0,
            column=3,
            padx=5
        )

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

        # ---------------- FILTER ----------------

        filter_frame = tk.Frame(self.root)

        filter_frame.pack(pady=10)

        tk.Label(
            filter_frame,
            text="Website Filter:"
        ).pack(side=tk.LEFT, padx=5)

        self.filter_var = tk.StringVar()

        self.filter_combo = ttk.Combobox(
            filter_frame,
            textvariable=self.filter_var,
            values=[
                "ALL",
                "WITH WEBSITE",
                "WITHOUT WEBSITE"
            ],
            state="readonly",
            width=20
        )

        self.filter_combo.current(0)

        self.filter_combo.pack(
            side=tk.LEFT,
            padx=5
        )

        self.filter_combo.bind(
            "<<ComboboxSelected>>",
            self.apply_filter
        )

        # ---------------- COUNTS ----------------

        count_frame = tk.Frame(self.root)

        count_frame.pack(pady=5)

        self.total_label = tk.Label(
            count_frame,
            text="Total: 0",
            font=("Arial", 11, "bold")
        )

        self.total_label.pack(
            side=tk.LEFT,
            padx=20
        )

        self.website_label = tk.Label(
            count_frame,
            text="With Website: 0",
            font=("Arial", 11, "bold")
        )

        self.website_label.pack(
            side=tk.LEFT,
            padx=20
        )

        self.no_website_label = tk.Label(
            count_frame,
            text="Without Website: 0",
            font=("Arial", 11, "bold")
        )

        self.no_website_label.pack(
            side=tk.LEFT,
            padx=20
        )

        # ---------------- STATUS ----------------

        self.status_label = tk.Label(
            self.root,
            text="Ready",
            font=("Arial", 10)
        )

        self.status_label.pack(pady=5)

        # ---------------- TABLE ----------------

        table_frame = tk.Frame(self.root)

        table_frame.pack(
            fill=tk.BOTH,
            expand=True,
            padx=10,
            pady=5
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

        for column in columns:

            self.tree.heading(
                column,
                text=column
            )

            self.tree.column(
                column,
                width=150
            )

        self.tree.column(
            "Company Name",
            width=180
        )

        self.tree.column(
            "Contact Number",
            width=130
        )

        self.tree.column(
            "Website",
            width=200
        )

        self.tree.column(
            "Location",
            width=250
        )

        self.tree.column(
            "Map Link",
            width=250
        )

        # Scrollbars

        vertical_scrollbar = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=self.tree.yview
        )

        horizontal_scrollbar = ttk.Scrollbar(
            table_frame,
            orient="horizontal",
            command=self.tree.xview
        )

        self.tree.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set
        )

        self.tree.pack(
            side=tk.TOP,
            fill=tk.BOTH,
            expand=True
        )

        horizontal_scrollbar.pack(
            side=tk.BOTTOM,
            fill=tk.X
        )

        vertical_scrollbar.pack(
            side=tk.RIGHT,
            fill=tk.Y
        )

        # ---------------- BUTTONS ----------------

        button_frame = tk.Frame(self.root)

        button_frame.pack(pady=10)

        self.export_button = tk.Button(
            button_frame,
            text="Export to Excel",
            command=self.export_excel,
            width=20
        )

        self.export_button.pack(
            side=tk.LEFT,
            padx=10
        )

        self.open_map_button = tk.Button(
            button_frame,
            text="Open Selected Map",
            command=self.open_selected_map,
            width=20
        )

        self.open_map_button.pack(
            side=tk.LEFT,
            padx=10
        )

    # ==========================================================
    # SEARCH
    # ==========================================================

    def start_search(self):

        district = self.district_entry.get().strip()

        category = self.category_entry.get().strip()

        if not district:

            messagebox.showwarning(
                "Missing Information",
                "Please enter district."
            )

            return

        if not category:

            messagebox.showwarning(
                "Missing Information",
                "Please enter business category."
            )

            return

        self.search_button.config(
            state=tk.DISABLED
        )

        self.status_label.config(
            text="Searching businesses..."
        )

        # Run API in background

        thread = threading.Thread(
            target=self.search_businesses,
            args=(district, category),
            daemon=True
        )

        thread.start()

    # ==========================================================
    # API SEARCH
    # ==========================================================

    def search_businesses(
        self,
        district,
        category
    ):

        query = f"""
        [out:json][timeout:180];

        area["name"="{district}"]["boundary"="administrative"]->.searchArea;

        (
          nwr["name"]["shop"](area.searchArea);
          nwr["name"]["amenity"](area.searchArea);
          nwr["name"]["office"](area.searchArea);
          nwr["name"]["tourism"](area.searchArea);
          nwr["name"]["craft"](area.searchArea);
          nwr["name"]["healthcare"](area.searchArea);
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
                timeout=240
            )

            response.raise_for_status()

            data = response.json()

            elements = data.get(
                "elements",
                []
            )

            results = []

            category_lower = category.lower()

            for element in elements:

                tags = element.get(
                    "tags",
                    {}
                )

                name = tags.get("name")

                if not name:
                    continue

                osm_category = (

                    tags.get("shop")
                    or tags.get("amenity")
                    or tags.get("office")
                    or tags.get("tourism")
                    or tags.get("craft")
                    or tags.get("healthcare")
                    or ""

                )

                searchable_text = (
                    name + " " + str(osm_category)
                ).lower()

                category_words = (
                    category_lower.split()
                )

                if category_lower not in searchable_text:

                    if not any(
                        word in searchable_text
                        for word in category_words
                    ):

                        continue

                # Coordinates

                if element["type"] == "node":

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

                # Phone

                phone = (

                    tags.get("phone")
                    or tags.get("contact:phone")
                    or tags.get("telephone")
                    or tags.get("contact:mobile")
                    or "Not Available"

                )

                # Website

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

                # Address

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
                        district
                        + ", Andhra Pradesh, India"
                    )

                # Map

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

            # Remove duplicates

            unique = {}

            for item in results:

                key = (

                    item["Company Name"]
                    .lower(),

                    str(item["Latitude"]),
                    str(item["Longitude"])

                )

                unique[key] = item

            results = list(
                unique.values()
            )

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

    # ==========================================================
    # SEARCH COMPLETED
    # ==========================================================

    def search_completed(
        self,
        results
    ):

        self.results = results

        self.search_button.config(
            state=tk.NORMAL
        )

        total = len(results)

        with_website = len([

            x for x in results
            if x["Website Status"]
            == "WITH WEBSITE"

        ])

        without_website = len([

            x for x in results
            if x["Website Status"]
            == "WITHOUT WEBSITE"

        ])

        self.total_label.config(
            text=f"Total: {total}"
        )

        self.website_label.config(
            text=f"With Website: {with_website}"
        )

        self.no_website_label.config(
            text=f"Without Website: {without_website}"
        )

        self.status_label.config(
            text="Search completed"
        )

        self.apply_filter()

    # ==========================================================
    # SEARCH FAILED
    # ==========================================================

    def search_failed(
        self,
        error
    ):

        self.search_button.config(
            state=tk.NORMAL
        )

        self.status_label.config(
            text="Search failed"
        )

        messagebox.showerror(
            "Search Error",
            error
        )

    # ==========================================================
    # FILTER
    # ==========================================================

    def apply_filter(
        self,
        event=None
    ):

        selected = (
            self.filter_var.get()
        )

        if selected == "ALL":

            self.filtered_results = (
                self.results
            )

        elif selected == "WITH WEBSITE":

            self.filtered_results = [

                x for x in self.results

                if x["Website Status"]
                == "WITH WEBSITE"

            ]

        elif selected == "WITHOUT WEBSITE":

            self.filtered_results = [

                x for x in self.results

                if x["Website Status"]
                == "WITHOUT WEBSITE"

            ]

        self.refresh_table()

    # ==========================================================
    # TABLE
    # ==========================================================

    def refresh_table(self):

        for item in self.tree.get_children():

            self.tree.delete(item)

        for business in self.filtered_results:

            self.tree.insert(
                "",
                "end",
                values=(

                    business["Company Name"],

                    business["Contact Number"],

                    business["Website"],

                    business["Website Status"],

                    business["Location"],

                    business["Latitude"],

                    business["Longitude"],

                    business["Map Link"]

                )
            )

    # ==========================================================
    # EXPORT EXCEL
    # ==========================================================

    def export_excel(self):

        if not self.results:

            messagebox.showwarning(
                "No Data",
                "Please search businesses first."
            )

            return

        df = pd.DataFrame(
            self.results
        )

        with_website = df[
            df["Website Status"]
            == "WITH WEBSITE"
        ]

        without_website = df[
            df["Website Status"]
            == "WITHOUT WEBSITE"
        ]

        district = (
            self.district_entry
            .get()
            .strip()
            .replace(" ", "_")
        )

        category = (
            self.category_entry
            .get()
            .strip()
            .replace(" ", "_")
        )

        filename = (
            f"{district}_{category}_"
            "businesses.xlsx"
        )

        try:

            with pd.ExcelWriter(
                filename,
                engine="openpyxl"
            ) as writer:

                df.to_excel(
                    writer,
                    sheet_name="All Businesses",
                    index=False
                )

                with_website.to_excel(
                    writer,
                    sheet_name="With Website",
                    index=False
                )

                without_website.to_excel(
                    writer,
                    sheet_name="Without Website",
                    index=False
                )

            messagebox.showinfo(
                "Export Complete",
                f"Excel saved successfully:\n\n{filename}"
            )

        except Exception as error:

            messagebox.showerror(
                "Excel Error",
                str(error)
            )

    # ==========================================================
    # OPEN MAP
    # ==========================================================

    def open_selected_map(self):

        selected = (
            self.tree.selection()
        )

        if not selected:

            messagebox.showwarning(
                "Select Business",
                "Please select a business first."
            )

            return

        values = self.tree.item(
            selected[0],
            "values"
        )

        map_link = values[7]

        if map_link != "Not Available":

            webbrowser.open(
                map_link
            )


# ==========================================================
# START APP
# ==========================================================

if __name__ == "__main__":

    root = tk.Tk()

    app = BusinessFinderApp(
        root
    )

    root.mainloop()