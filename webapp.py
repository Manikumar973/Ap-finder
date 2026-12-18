
import streamlit as st
import pandas as pd
import requests
import allap
import io
import time

# ==================================================
# PAGE CONFIGURATION
# ==================================================

st.set_page_config(
    page_title="AP Business Finder",
    page_icon="🏢",
    layout="wide"
)

st.title("🏢 Andhra Pradesh Business Finder")
st.caption(
    "Discover businesses across Andhra Pradesh "
    "using OpenStreetMap data."
)

# ==================================================
# INITIALIZE EXISTING BUSINESS FINDER ENGINE
# ==================================================

engine = allap.BusinessFinderApp.__new__(
    allap.BusinessFinderApp
)

# ==================================================
# OVERPASS API SERVERS
# ==================================================

OVERPASS_SERVERS = [
    "https://overpass-api.de/api/interpreter",
    "https://overpass.private.coffee/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter"
]

HEADERS = {
    "User-Agent": "AP-Business-Finder/1.0",
    "Accept": "application/json"
}

MAX_ATTEMPTS = 2


# ==================================================
# SESSION STATE
# ==================================================

if "business_results" not in st.session_state:
    st.session_state.business_results = []

if "search_errors" not in st.session_state:
    st.session_state.search_errors = []

if "search_completed" not in st.session_state:
    st.session_state.search_completed = False


# ==================================================
# OVERPASS API REQUEST
# ==================================================

def get_overpass_data(district, category):

    query = engine.build_query(district, category)

    errors = []

    for server in OVERPASS_SERVERS:

        for attempt in range(1, MAX_ATTEMPTS + 1):

            try:

                response = requests.post(
                    server,
                    data={"data": query},
                    headers=HEADERS,
                    timeout=(30, 180)
                )

                # Check HTTP status
                if response.status_code != 200:

                    raise Exception(
                        f"HTTP {response.status_code}: "
                        f"{response.text[:250]}"
                    )

                # Check empty response
                if not response.text.strip():

                    raise Exception(
                        "Server returned an empty response"
                    )

                # Check whether response is valid JSON
                try:

                    result = response.json()

                except ValueError:

                    raise Exception(
                        "Invalid JSON response. Server returned: "
                        + response.text[:250]
                    )

                # Validate response structure
                if not isinstance(result, dict):

                    raise Exception(
                        "Unexpected API response format"
                    )

                if "elements" not in result:

                    raise Exception(
                        "API response does not contain elements"
                    )

                return result

            except requests.exceptions.Timeout:

                error_message = "Request timed out"

            except requests.exceptions.ConnectionError:

                error_message = "Connection failed"

            except requests.exceptions.RequestException as error:

                error_message = str(error)

            except Exception as error:

                error_message = str(error)

            errors.append(
                f"{server} | Attempt {attempt}: {error_message}"
            )

            # Wait briefly before retrying
            if attempt < MAX_ATTEMPTS:
                time.sleep(3)

    raise Exception(
        "All Overpass servers failed:\n"
        + "\n".join(errors)
    )


# ==================================================
# BUSINESS SEARCH
# ==================================================

def search_businesses(districts, category):

    all_results = []
    failed_districts = []

    progress = st.progress(0)
    status = st.empty()

    total = len(districts)

    for index, district in enumerate(districts):

        status.info(
            f"Searching {district} "
            f"({index + 1} of {total})..."
        )

        try:

            data = get_overpass_data(
                district,
                category
            )

            elements = data.get("elements", [])

            district_count = 0

            for element in elements:

                try:

                    business = engine.extract_business(
                        element,
                        district
                    )

                    if business:

                        all_results.append(business)
                        district_count += 1

                except Exception:
                    continue

            status.success(
                f"{district}: Found {district_count} businesses."
            )

        except Exception as error:

            failed_districts.append(
                f"{district}: {str(error)}"
            )

        progress.progress(
            (index + 1) / total
        )

        # Avoid sending requests too quickly
        if index < total - 1:
            time.sleep(2)

    progress.empty()
    status.empty()

    return all_results, failed_districts


# ==================================================
# SIDEBAR
# ==================================================

st.sidebar.header("🔎 Search Settings")

district_options = (
    ["All Districts"]
    + list(allap.AP_DISTRICTS)
)

selected_district = st.sidebar.selectbox(
    "Select District",
    district_options
)

category_options = list(
    allap.CATEGORIES.keys()
)

selected_category = st.sidebar.selectbox(
    "Select Business Category",
    category_options
)

search_button = st.sidebar.button(
    "🔍 Search Businesses",
    use_container_width=True,
    type="primary"
)

st.sidebar.divider()

st.sidebar.info(
    "Source: OpenStreetMap / Overpass API"
)


# ==================================================
# SEARCH ACTION
# ==================================================

if search_button:

    if selected_district == "All Districts":

        districts_to_search = list(
            allap.AP_DISTRICTS
        )

    else:

        districts_to_search = [
            selected_district
        ]

    st.session_state.business_results = []
    st.session_state.search_errors = []
    st.session_state.search_completed = False

    with st.spinner(
        "Searching business information..."
    ):

        results, errors = search_businesses(
            districts_to_search,
            selected_category
        )

    st.session_state.business_results = results
    st.session_state.search_errors = errors
    st.session_state.search_completed = True


# ==================================================
# DISPLAY RESULTS
# ==================================================

if st.session_state.search_completed:

    results = st.session_state.business_results
    errors = st.session_state.search_errors

    st.subheader("📊 Search Results")

    if results:

        df = pd.DataFrame(results)

        # ------------------------------------------
        # STATISTICS
        # ------------------------------------------

        col1, col2, col3 = st.columns(3)

        with col1:

            st.metric(
                "Total Businesses",
                len(df)
            )

        with col2:

            if "District" in df.columns:

                st.metric(
                    "Districts Found",
                    df["District"].nunique()
                )

            else:

                st.metric(
                    "Districts Found",
                    0
                )

        with col3:

            if "Website" in df.columns:

                website_count = (
                    df["Website"]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .ne("")
                    .sum()
                )

            else:

                website_count = 0

            st.metric(
                "Businesses With Websites",
                int(website_count)
            )

        # ------------------------------------------
        # SEARCH FILTER
        # ------------------------------------------

        st.subheader("🔍 Filter Businesses")

        search_text = st.text_input(
            "Search company name, district or contact number"
        )

        website_filter = st.selectbox(
            "Website Filter",
            [
                "All Businesses",
                "With Website",
                "Without Website"
            ]
        )

        filtered_df = df.copy()

        if search_text:

            search_mask = filtered_df.astype(str).apply(
                lambda column: column.str.contains(
                    search_text,
                    case=False,
                    na=False,
                    regex=False
                )
            ).any(axis=1)

            filtered_df = filtered_df[
                search_mask
            ]

        if "Website" in filtered_df.columns:

            website_values = (
                filtered_df["Website"]
                .fillna("")
                .astype(str)
                .str.strip()
            )

            if website_filter == "With Website":

                filtered_df = filtered_df[
                    website_values != ""
                ]

            elif website_filter == "Without Website":

                filtered_df = filtered_df[
                    website_values == ""
                ]

        st.write(
            f"Showing {len(filtered_df)} businesses"
        )

        # ------------------------------------------
        # RESULTS TABLE
        # ------------------------------------------

        st.dataframe(
            filtered_df,
            use_container_width=True,
            hide_index=True
        )

        # ------------------------------------------
        # EXCEL EXPORT
        # ------------------------------------------

        output = io.BytesIO()

        with pd.ExcelWriter(
            output,
            engine="openpyxl"
        ) as writer:

            filtered_df.to_excel(
                writer,
                index=False,
                sheet_name="AP Businesses"
            )

            worksheet = writer.sheets[
                "AP Businesses"
            ]

            for column_cells in worksheet.columns:

                max_length = 0

                column_letter = (
                    column_cells[0].column_letter
                )

                for cell in column_cells:

                    if cell.value is not None:

                        max_length = max(
                            max_length,
                            len(str(cell.value))
                        )

                worksheet.column_dimensions[
                    column_letter
                ].width = min(
                    max_length + 3,
                    45
                )

        st.download_button(
            label="📥 Download Excel",
            data=output.getvalue(),
            file_name="AP_Business_Finder.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            )
        )

    else:

        if errors:

            st.error(
                "Business search could not retrieve data. "
                "Please check the server issues below."
            )

        else:

            st.info(
                "Search completed successfully, "
                "but no matching businesses were found."
            )

    # ------------------------------------------
    # SERVER ERRORS
    # ------------------------------------------

    if errors:

        with st.expander(
            f"⚠️ Server Issues ({len(errors)})",
            expanded=True
        ):

            for error in errors:

                st.warning(error)


# ==================================================
# INITIAL SCREEN
# ==================================================

else:

    st.info(
        "Select a district and business category, "
        "then click Search Businesses to begin."
    )


# ==================================================
# FOOTER
# ==================================================

st.divider()

st.caption(
    "AP Business Finder | OpenStreetMap Data | "
    "Business availability depends on map coverage "
    "and external API availability."
)
