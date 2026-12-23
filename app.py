import streamlit as st
import io
import base64
import os
import re
import posixpath
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# ==========================================
# PAGE CONFIGURATION
# ==========================================
st.set_page_config(
    page_title="Excel Duplicate Checker",
    page_icon="📊",
    layout="wide"
)

# ==========================================
# CUSTOM CSS
# ==========================================

st.markdown("""
<style>

.stApp { background: #f7faf8; }
header[data-testid="stHeader"] { background: transparent; }
.block-container { max-width: 1250px; padding-top: 1.5rem; padding-bottom: 2rem; }
.header-box {
    background: linear-gradient(110deg, #047ab5, #aaedfa);      
    padding: 26px 40px; border-radius: 17px; color: white;
    margin-bottom: 22px; display: flex; align-items: center;
    justify-content: space-between; gap: 20px;
}

.header-left { display: flex; align-items: center; gap: 22px; }
.header-divider { border-left: 2px solid rgba(255,255,255,0.4); padding-left: 22px; }
.header-title { font-size: 34px; font-weight: 750; color: white; margin: 0; padding: 0; line-height: 1.15; }
.header-subtitle { color: black; font-size: 17px; margin-top: 4px; }

.header-badge {
    background: #02acd1; color: white; padding: 12px 20px;
    border-radius: 30px; font-size: 14px; font-weight: 600;
    white-space: nowrap; display: flex; align-items: center; gap: 8px;
}   

div[data-testid="stVerticalBlockBorderWrapper"] {
    background: white; border-radius: 16px; border: 1px solid #eef2ef;
    box-shadow: 0 2px 10px rgba(16, 24, 40, 0.04); padding: 12px 22px;
}

.step-row { display: flex; align-items: center; gap: 18px; }
.step-number {
    background: #088bcc; color: white; min-width: 42px; width: 42px;
    height: 42px; border-radius: 50%; display: flex; justify-content: center;
    align-items: center; font-size: 20px; font-weight: bold;
}

.step-title { font-size: 21px; font-weight: 700; color: #045080; line-height: 1.25; }

.step-description { font-size: 15px; color: #5d6878; margin-top: 3px; }

div[data-testid="stFileUploader"] section {
    border: 1px solid #045080; border-radius: 10px; background: #f1f5f4;
    padding: 8px 10px 8px 16px; min-height: 62px; align-items: center;
}

div[data-testid="stFileUploaderDropzoneInstructions"] svg { display: none; }

div[data-testid="stFileUploaderDropzoneInstructions"] span,

div[data-testid="stFileUploaderDropzoneInstructions"] small { color: #045080; }

div[data-testid="stFileUploader"] button {
    border: 1px solid #045080; color: #0797f2; border-radius: 10px;
    background: white; font-weight: 600; min-height: 46px; padding: 0 22px;
}

div[data-testid="stFileUploader"] button:hover { border-color: black; background: #addfff; color: #027fcf; }

div[data-baseweb="select"] > div {
    border-radius: 10px; min-height: 48px; background: white; border: 1px solid #d5ded9;
}
div[data-testid="stTextInput"] input {
    border-radius: 10px; min-height: 50px; background: #f1f5f4; border: 1px solid #d5ded9;
}

div[data-testid="stAlert"] { border-radius: 10px; }

div.stButton > button, div.stDownloadButton > button {
    background: #03588f; color: white; border: none; border-radius: 35px;
    font-size: 17px; font-weight: 700; padding: 12px 28px; min-height: 54px;
    transition: 0.2s; box-shadow: 0 5px 10px rgba(6, 72, 117, 0.22);
}

div.stButton > button:hover, div.stDownloadButton > button:hover {
    background: #82cfff; color: black; border: none;
}

.status-bar {
    background: #a4d1ed; color: #075b8f; border-radius: 10px;
    padding: 16px 22px; font-size: 16px; display: flex;
    align-items: center; gap: 16px; margin-top: 10px;
}

.footer-wrap {
    display: flex; justify-content: center; align-items: center;
    margin-top: 10px; padding: 18px 0 8px 0; border-top: 1px solid #e3e9e5;
}

.footer-item {
    display: flex; align-items: center; justify-content: center;
    gap: 14px; color: #344054; font-size: 18px; padding: 6px 38px;
}

.footer-item + .footer-item { border-left: 1px solid #c3dce3; }
@media (max-width: 700px) {
    .header-box { flex-direction: column; align-items: flex-start; padding: 25px; }
    .header-title { font-size: 24px; }
    .header-badge { white-space: normal; }
    .footer-wrap { flex-direction: column; align-items: flex-start; }
    .footer-item + .footer-item { border-left: none; }
}

</style>
""", unsafe_allow_html=True)


# ==========================================
# HELPER FUNCTIONS
# ==========================================
def show_step(number, title, description):
    st.markdown(
        f"""
        <div class="step-row">
            <div class="step-number">{number}</div>
            <div>
                <div class="step-title">{title}</div>
                <div class="step-description">{description}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )


def show_status(message):
    st.markdown(
        f"""
        <div class="status-bar">
            <svg width="30" height="30" viewBox="0 0 24 24">
                <circle cx="12" cy="12" r="12" fill="#ffffff"/>
                <path d="M7 12.5l3.2 3.2L17 9" stroke="#0756A3"
                      stroke-width="2.4" fill="none"
                      stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
            <span>{message}</span>
        </div>
        """,
        unsafe_allow_html=True
    )


def clean_match_value(value):
    """Normalize a cell value for matching without changing the original cell."""
    if value is None:
        return ""
    value = str(value).strip()
    if value.casefold() in {"", "nan", "none", "nat"}:
        return ""
    if value.endswith(".0") and value[:-2].isdigit():
        value = value[:-2]
    return value.casefold()



def safe_max_column(ws):
    """Return a safe worksheet column count, including for empty sheets."""
    return int(ws.max_column or 0)


def safe_max_row(ws):
    """Return a safe worksheet row count, including for empty sheets."""
    return int(ws.max_row or 0)


def get_column_options(ws):
    """Return every existing column, including columns with blank headers."""
    options = []
    for col_idx in range(1, safe_max_column(ws) + 1):
        header = ws.cell(row=1, column=col_idx).value
        letter = get_column_letter(col_idx)
        label = str(header).strip() if header is not None and str(header).strip() else "(blank header)"
        options.append({"index": col_idx, "label": f"{letter} — {label}", "header": header})
    return options


def suggested_column_index(options):
    """Choose a likely invoice-description/number column, otherwise first column."""
    preferred = ["bill description", "invoice number", "invoice no", "document number", "document type"]
    for wanted in preferred:
        for option in options:
            header = str(option["header"] or "").strip().casefold()
            if header == wanted:
                return option["index"]
    for option in options:
        header = str(option["header"] or "").strip().casefold()
        if "invoice" in header or "bill description" in header or "document number" in header:
            return option["index"]
    return options[0]["index"] if options else None


def find_found_in_columns(ws):
    """Find previously generated Found in columns at the right edge."""
    found_columns = []

    for col_idx in range(safe_max_column(ws), 0, -1):
        header = ws.cell(row=1, column=col_idx).value

        if isinstance(header, str) and header.strip().casefold() == "found in":
            found_columns.insert(0, col_idx)
        else:
            break

    return found_columns


def run_duplicate_check(file_bytes, target_sheet, comparison_sheets,
                        selected_columns, output_name):

    """
    Find duplicates across selected worksheets and within the target sheet.

    Each duplicate gets its own Found in cell with an internal
    hyperlink pointing to the exact matching worksheet and cell.

    Only the Found in columns of the target worksheet are modified.
    """

    # ==========================================
    # 1. READ WORKBOOK
    # ==========================================
    workbook = load_workbook(
        io.BytesIO(file_bytes),
        data_only=False
    )

    target_ws = workbook[target_sheet]
    target_col_idx = selected_columns[target_sheet]

    # ==========================================
    # 2. FIND EXISTING FOUND IN COLUMNS
    # ==========================================
    found_col_indices = find_found_in_columns(target_ws)

    if found_col_indices:
        found_start_col = found_col_indices[0]
    else:
        found_start_col = safe_max_column(target_ws) + 1

        # Create the first Found in column.
        found_col_indices = [found_start_col]

    # ==========================================
    # 3. COLLECT VALUES FROM COMPARISON SHEETS
    # ==========================================
    matches_by_value = defaultdict(list)

    sheets_to_search = list(comparison_sheets)

    # Include the target worksheet to detect duplicates within itself.
    sheets_to_search.append(target_sheet)

    for sheet_name in sheets_to_search:

        ws = workbook[sheet_name]
        col_idx = selected_columns[sheet_name] if sheet_name != target_sheet else target_col_idx

        for row_idx in range(2, safe_max_row(ws) + 1):

            normalized = clean_match_value(
                ws.cell(row=row_idx, column=col_idx).value
            )

            if normalized:
                matches_by_value[normalized].append(
                    (sheet_name, row_idx, col_idx)
                )

    # ==========================================
    # 4. IDENTIFY MATCHES FOR EACH TARGET ROW
    # ==========================================
    found_values = {}

    duplicate_rows = 0
    duplicate_values = set()
    maximum_matches = 0

    for row_idx in range(2, safe_max_row(target_ws) + 1):

        normalized = clean_match_value(
            target_ws.cell(
                row=row_idx,
                column=target_col_idx
            ).value
        )

        matching_locations = []

        if normalized:

            for sheet_name, match_row, match_col in matches_by_value.get(normalized, []):

                # Exclude the current cell itself.
                if sheet_name == target_sheet and match_row == row_idx:
                    continue

                matching_locations.append(
                    (sheet_name, match_row, match_col)
                )

        found_values[row_idx] = matching_locations

        if matching_locations:
            duplicate_rows += 1
            duplicate_values.add(normalized)

        maximum_matches = max(
            maximum_matches,
            len(matching_locations)
        )

    # ==========================================
    # 5. CREATE ADDITIONAL FOUND IN COLUMNS
    # ==========================================
    required_columns = max(1, maximum_matches)

    while len(found_col_indices) < required_columns:

        new_col = found_start_col + len(found_col_indices)

        found_col_indices.append(new_col)

    workbook.close()

    # ==========================================
    # 6. PREPARE WORKSHEET XML
    # ==========================================
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    office_rel_ns = (
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    )

    package_rel_ns = (
        "http://schemas.openxmlformats.org/package/2006/relationships"
    )

    ET.register_namespace("", main_ns)
    ET.register_namespace("r", office_rel_ns)

    with zipfile.ZipFile(io.BytesIO(file_bytes), "r") as source_zip:

        workbook_root = ET.fromstring(
            source_zip.read("xl/workbook.xml")
        )

        rels_root = ET.fromstring(
            source_zip.read("xl/_rels/workbook.xml.rels")
        )

        # Find the target worksheet relationship.
        sheet_rel_id = None

        for sheet in workbook_root.findall(
            f".//{{{main_ns}}}sheet"
        ):

            if sheet.attrib.get("name") == target_sheet:

                sheet_rel_id = sheet.attrib.get(
                    f"{{{office_rel_ns}}}id"
                )

                break

        if not sheet_rel_id:
            raise ValueError(
                f"Could not locate worksheet: {target_sheet}"
            )

        sheet_target = None

        for rel in rels_root.findall(
            f"{{{package_rel_ns}}}Relationship"
        ):

            if rel.attrib.get("Id") == sheet_rel_id:
                sheet_target = rel.attrib.get("Target")
                break

        if not sheet_target:
            raise ValueError(
                f"Could not locate worksheet XML for: {target_sheet}"
            )

        if sheet_target.startswith("/"):
            sheet_xml_path = sheet_target.lstrip("/")
        else:
            sheet_xml_path = posixpath.normpath(
                posixpath.join("xl", sheet_target)
            )

        sheet_root = ET.fromstring(
            source_zip.read(sheet_xml_path)
        )

        sheet_data = sheet_root.find(
            f"{{{main_ns}}}sheetData"
        )

        if sheet_data is None:
            raise ValueError(
                "The target worksheet has no sheet data section."
            )

        # ==========================================
        # 7. HELPER FUNCTIONS FOR XML CELLS
        # ==========================================
        def cell_ref_col(cell_ref):

            match = re.match(r"([A-Z]+)", cell_ref or "")

            if not match:
                return None

            col_num = 0

            for char in match.group(1):
                col_num = col_num * 26 + ord(char) - 64

            return col_num

        rows_by_number = {}

        for row in sheet_data.findall(
            f"{{{main_ns}}}row"
        ):

            try:
                rows_by_number[int(row.attrib["r"])] = row

            except (KeyError, ValueError):
                continue

        def set_inline_string(row_number, col_idx, value):

            row = rows_by_number.get(row_number)

            if row is None:

                row = ET.Element(
                    f"{{{main_ns}}}row",
                    {"r": str(row_number)}
                )

                rows_by_number[row_number] = row

                existing_rows = list(sheet_data)

                insert_at = next(
                    (
                        i for i, item in enumerate(existing_rows)
                        if int(item.attrib.get("r", "0")) > row_number
                    ),
                    len(existing_rows)
                )

                sheet_data.insert(insert_at, row)

            col_letter = get_column_letter(col_idx)
            cell_ref = f"{col_letter}{row_number}"

            cell = None

            for candidate in row.findall(
                f"{{{main_ns}}}c"
            ):

                if candidate.attrib.get("r") == cell_ref:
                    cell = candidate
                    break

            if cell is None:

                cell = ET.Element(
                    f"{{{main_ns}}}c",
                    {"r": cell_ref}
                )

                cells = list(row.findall(
                    f"{{{main_ns}}}c"
                ))

                insert_at = next(
                    (
                        i for i, item in enumerate(cells)
                        if cell_ref_col(item.attrib.get("r")) is not None
                        and cell_ref_col(item.attrib.get("r")) > col_idx
                    ),
                    len(cells)
                )

                row.insert(insert_at, cell)

            # Preserve existing cell attributes, including style.
            for child in list(cell):
                cell.remove(child)

            cell.attrib["t"] = "inlineStr"

            inline = ET.SubElement(
                cell,
                f"{{{main_ns}}}is"
            )

            text_node = ET.SubElement(
                inline,
                f"{{{main_ns}}}t"
            )

            text_node.text = value

        # ==========================================
        # 8. CREATE FOUND IN HEADERS
        # ==========================================
        for col_idx in found_col_indices:

            set_inline_string(
                1,
                col_idx,
                "Found in"
            )

        # ==========================================
        # 9. REMOVE OLD FOUND IN HYPERLINKS
        # ==========================================
        hyperlinks = sheet_root.find(
            f"{{{main_ns}}}hyperlinks"
        )

        if hyperlinks is not None:

            for hyperlink in list(hyperlinks):

                ref = hyperlink.attrib.get("ref", "")

                match = re.fullmatch(
                    r"([A-Z]+)(\d+)",
                    ref
                )

                if match:

                    col_idx = cell_ref_col(ref)

                    if col_idx in found_col_indices:
                        hyperlinks.remove(hyperlink)

        # ==========================================
        # 10. WRITE RESULTS AND CREATE HYPERLINKS
        # ==========================================
        new_hyperlinks = []

        def quote_sheet_name(sheet_name):

            return "'" + sheet_name.replace("'", "''") + "'"

        for row_number, locations in found_values.items():

            # Clear old results and write new results.
            for position, col_idx in enumerate(found_col_indices):

                if position < len(locations):

                    sheet_name, match_row, match_col = locations[position]

                    set_inline_string(
                        row_number,
                        col_idx,
                        sheet_name
                    )

                    # Exact cell location in the matching worksheet.
                    match_cell = (
                        f"{get_column_letter(match_col)}{match_row}"
                    )

                    location = (
                        f"{quote_sheet_name(sheet_name)}!{match_cell}"
                    )

                    hyperlink = ET.Element(
                        f"{{{main_ns}}}hyperlink",
                        {
                            "ref": f"{get_column_letter(col_idx)}{row_number}",
                            "location": location,
                            "display": sheet_name
                        }
                    )

                    new_hyperlinks.append(hyperlink)

                else:

                    # Clear stale results from previous runs.
                    set_inline_string(
                        row_number,
                        col_idx,
                        ""
                    )

        # ==========================================
        # 11. ADD INTERNAL EXCEL HYPERLINKS
        # ==========================================
        if new_hyperlinks:

            if hyperlinks is None:

                hyperlinks = ET.Element(
                    f"{{{main_ns}}}hyperlinks"
                )

                # Insert hyperlinks in the correct worksheet XML position.
                later_elements = {
                    "printOptions",
                    "pageMargins",
                    "pageSetup",
                    "headerFooter",
                    "rowBreaks",
                    "colBreaks",
                    "customProperties",
                    "cellWatches",
                    "ignoredErrors",
                    "smartTags",
                    "drawing",
                    "legacyDrawing",
                    "legacyDrawingHF",
                    "picture",
                    "oleObjects",
                    "controls",
                    "webPublishItems",
                    "extLst"
                }

                insert_at = next(
                    (
                        i for i, child in enumerate(list(sheet_root))
                        if child.tag.split("}")[-1] in later_elements
                    ),
                    len(sheet_root)
                )

                sheet_root.insert(insert_at, hyperlinks)

            for hyperlink in new_hyperlinks:
                hyperlinks.append(hyperlink)

        # Remove an empty hyperlink container.
        if hyperlinks is not None and len(hyperlinks) == 0:
            sheet_root.remove(hyperlinks)

        # ==========================================
        # 12. SAVE UPDATED WORKSHEET XML
        # ==========================================
        updated_sheet_xml = ET.tostring(
            sheet_root,
            encoding="utf-8",
            xml_declaration=True
        )

        # Preserve every other XLSX package file.
        output = io.BytesIO()

        with zipfile.ZipFile(
            output,
            "w",
            zipfile.ZIP_DEFLATED
        ) as destination_zip:

            for item in source_zip.infolist():

                data = source_zip.read(item.filename)

                if item.filename == sheet_xml_path:
                    data = updated_sheet_xml

                destination_zip.writestr(item, data)

    output.seek(0)

    final_name = output_name.strip()

    if not final_name.lower().endswith(".xlsx"):
        final_name += ".xlsx"

    return (
        output.getvalue(),
        duplicate_rows,
        len(duplicate_values),
        final_name,
        found_col_indices
    )


# ==========================================
# HEADER
# ==========================================
logo_path = "logo.webp"
if os.path.exists(logo_path):
    with open(logo_path, "rb") as logo_file:
        logo_base64 = base64.b64encode(logo_file.read()).decode()
    logo_html = f'<img src="data:image/webp;base64,{logo_base64}" style="width:86px;height:86px;object-fit:contain;">'
else:
    logo_html = '<div class="header-icon">📊</div>'

st.markdown(f"""
<div class="header-box">
    <div class="header-left">
        <div>{logo_html}</div>
        <div class="header-divider">
            <h1 class="header-title">Excel Duplicate Checker</h1>
            <div class="header-subtitle">Find duplicate bill descriptions across worksheets in one workbook</div>
        </div>
    </div>
    <div class="header-badge">✓ &nbsp; Fast &bull; Simple &bull; Reliable</div>
</div>
""", unsafe_allow_html=True)


# ==========================================
# MAIN APPLICATION
# ==========================================
with st.container(border=True):
    left, right = st.columns([1, 1.45], vertical_alignment="center")
    with left:
        show_step(1, "Upload Excel Workbook", "Choose the original workbook containing your monthly worksheets.")
    with right:
        uploaded_file = st.file_uploader(
            "Upload Excel Workbook",
            type=["xlsx"],
            label_visibility="collapsed",
            key="workbook_upload"
        )

    workbook_bytes = uploaded_file.getvalue() if uploaded_file is not None else None
    workbook_sheet_names = []
    if workbook_bytes:
        try:
            preview_wb = load_workbook(io.BytesIO(workbook_bytes), read_only=False, data_only=False)
            workbook_sheet_names = preview_wb.sheetnames
            st.success(f"Workbook loaded successfully: {len(workbook_sheet_names)} worksheet(s) found.")
        except Exception as error:
            st.error(f"Unable to read the workbook: {error}")
            workbook_sheet_names = []

    st.write("")

    left, right = st.columns([1, 1.45], vertical_alignment="center")
    with left:
        show_step(2, "Choose Worksheet to Update", "Only this worksheet's Found in column will be changed.")
    with right:
        if workbook_sheet_names:
            default_target_index = workbook_sheet_names.index("DEC") if "DEC" in workbook_sheet_names else 0
            target_sheet = st.selectbox(
                "Worksheet to update",
                options=workbook_sheet_names,
                index=default_target_index,
                key="target_sheet"
            )
        else:
            target_sheet = None
            st.info("Upload a workbook to choose the worksheet to update.")

    st.write("")

    left, right = st.columns([1, 1.45], vertical_alignment="center")
    with left:
        show_step(3, "Choose Worksheets to Compare", "Select the other worksheets where the same bill description may appear.")
    with right:
        if workbook_sheet_names and target_sheet:
            other_sheets = [name for name in workbook_sheet_names if name != target_sheet]
            # Default to the other sheets, but leave obviously unrelated item/SKU tabs unchecked.
            # Prefer tabs that look like invoice/monthly records. This avoids
            # automatically selecting unrelated product or SKU worksheets.
            candidate_headers = {
                "bill description", "invoice number", "invoice no",
                "document number", "document type"
            }
            default_compare = []
            compare_wb = load_workbook(io.BytesIO(workbook_bytes), read_only=False, data_only=True)
            for name in other_sheets:
                check_ws = compare_wb[name]
                column_count = safe_max_column(check_ws)
                if column_count == 0:
                    # Empty worksheets remain in the workbook but are not
                    # preselected as comparison sheets.
                    continue
                headers = [str(check_ws.cell(1, col).value or "").strip().casefold()
                           for col in range(1, column_count + 1)]
                has_invoice_header = any(header in candidate_headers for header in headers)
                first_header_is_blank = not headers or not headers[0]
                first_data = str(check_ws.cell(2, 1).value or "").strip().casefold()
                looks_like_invoice_rows = first_data.startswith("invoice ") and first_header_is_blank
                if has_invoice_header or looks_like_invoice_rows:
                    default_compare.append(name)
            compare_wb.close()
            comparison_sheets = st.multiselect(
                "Compare against",
                options=other_sheets,
                default=default_compare,
                help="Only the selected comparison worksheets are searched. They will not be modified."
            )
        else:
            comparison_sheets = []
            st.info("Choose the worksheet to update first.")

    st.write("")

    left, right = st.columns([1, 1.45], vertical_alignment="center")
    with left:
        show_step(4, "Select Matching Columns", "Choose the Bill Description or invoice-reference column in each worksheet.")
    with right:
        selected_columns = {}
        if workbook_bytes and target_sheet and comparison_sheets:
            # Do not use read_only=True here: some Excel files omit worksheet
            # dimension metadata, causing read-only worksheets to report
            # max_row/max_column as None even when cells contain data.
            config_wb = load_workbook(io.BytesIO(workbook_bytes), read_only=False, data_only=True)
            sheets_to_configure = [target_sheet] + comparison_sheets
            st.caption("The suggested column is selected automatically when a familiar header is found. You can change it for each worksheet.")
            for sheet_name in sheets_to_configure:
                ws = config_wb[sheet_name]
                options = get_column_options(ws)
                if not options:
                    st.warning(f"{sheet_name} has no columns to check.")
                    continue
                suggested_idx = suggested_column_index(options)
                labels = [item["label"] for item in options]
                default_index = next((i for i, item in enumerate(options) if item["index"] == suggested_idx), 0)
                with st.expander(f"{sheet_name} — choose matching column", expanded=(len(sheets_to_configure) <= 3)):
                    selected_label = st.selectbox(
                        f"Matching column in {sheet_name}",
                        options=labels,
                        index=default_index,
                        key=f"match_col_{sheet_name}"
                    )
                    selected_columns[sheet_name] = options[labels.index(selected_label)]["index"]
            config_wb.close()
        else:
            st.info("Select at least one comparison worksheet to configure the matching columns.")

    st.write("")

    left, right = st.columns([1, 1.45], vertical_alignment="center")
    with left:
        show_step(5, "Choose Output File Name", "Save a checked copy of your original workbook.")
    with right:
        output_name = st.text_input(
            "Output File Name",
            value="Invoice_Duplicate_Check.xlsx",
            label_visibility="collapsed"
        )

    st.write("")
    st.info(
        "The checker compares the selected matching-column values. It preserves the original workbook, "
        "including blank columns and formatting, and updates only the Found in column on the worksheet you choose."
    )

    _, button_col, _ = st.columns([1, 1.1, 1])
    with button_col:
        run_check = st.button("▶  Check for Duplicate Invoices", use_container_width=True)

    if run_check:
        for result_key in [
        "duplicate_file",
        "duplicate_row_count",
        "duplicate_invoice_count",
        "duplicate_output_name",
        "duplicate_target_sheet",
        "duplicate_found_cols"
]:
         st.session_state.pop(result_key, None)

        if not workbook_bytes or not workbook_sheet_names:
            st.error("Please upload one Excel workbook.")
        elif not target_sheet:
            st.error("Please choose the worksheet to update.")
        elif not comparison_sheets:
            st.error("Please select at least one worksheet to compare against.")
        elif len(selected_columns) != len(comparison_sheets) + 1:
            st.error("Please select a matching column for the target worksheet and every comparison worksheet.")
        elif not output_name.strip():
            st.error("Please enter an output file name.")
        else:
            try:
                result = run_duplicate_check(
                    workbook_bytes,
                    target_sheet,
                    comparison_sheets,
                    selected_columns,
                    output_name
                )
                (st.session_state["duplicate_file"],
                st.session_state["duplicate_row_count"],
                st.session_state["duplicate_invoice_count"],
                st.session_state["duplicate_output_name"],
                st.session_state["duplicate_found_cols"]) = result
                st.session_state["duplicate_target_sheet"] = target_sheet
                st.success(f"Duplicate check completed! Only the Found in column on '{target_sheet}' was updated.")
            except Exception as error:
                st.error(f"Duplicate check failed: {error}")

    if "duplicate_file" in st.session_state:
        show_status("Your checked workbook is ready. The Found in column lists all matching worksheet names.")
    elif workbook_bytes and workbook_sheet_names:
        show_status("Workbook loaded. Choose the worksheet to update, select comparison sheets, and configure the matching columns.")
    else:
        show_status("Ready to help! Upload one Excel workbook to begin.")


# ==========================================
# RESULTS AND DOWNLOAD
# ==========================================
# note: does not preview the field.

#if "duplicate_file" in st.session_state:
#    st.markdown("## Duplicate Check Results")
#    metric1, metric2 = st.columns(2)
#    with metric1:
#        st.metric("Rows with Duplicates", st.session_state["duplicate_row_count"])
#    with metric2:
#        st.metric("Unique Descriptions Duplicated", st.session_state["duplicate_invoice_count"])

#    st.caption(
#        f"The original workbook has been preserved. Only the Found in column on "
#        f"'{st.session_state['duplicate_target_sheet']}' was updated. "
#        "All matching worksheet names are displayed in the same Found in cell, separated by semicolons. No hyperlinks are added."
#    )
#    st.download_button(
#        label="⬇ Download Checked Excel Workbook",
#        data=st.session_state["duplicate_file"],
#        file_name=st.session_state["duplicate_output_name"],
#        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#        use_container_width=True
#    )


# ==========================================
# RESULTS AND DOWNLOAD
# ==========================================
# Note: has a preview field before downloading.

if "duplicate_file" in st.session_state:
    st.markdown("## Duplicate Check Results")

    metric1, metric2 = st.columns(2)

    with metric1:
        st.metric("Rows with Duplicates", st.session_state["duplicate_row_count"])

    with metric2:
        st.metric("Unique Descriptions Duplicated", st.session_state["duplicate_invoice_count"])

    st.caption(
        f"The original workbook has been preserved. Only the Found in column on "
        f"'{st.session_state['duplicate_target_sheet']}' was updated. "
        "All matching worksheet names are displayed in the same Found in cell, separated by semicolons. No hyperlinks are added."
    )

    # ==========================================
    # DUPLICATE ROWS PREVIEW
    # ==========================================
    st.markdown("### Duplicate Rows Preview")

    preview_wb = load_workbook(
        io.BytesIO(st.session_state["duplicate_file"]),
        data_only=False
    )

    preview_ws = preview_wb[st.session_state["duplicate_target_sheet"]]
    found_col_indices = st.session_state["duplicate_found_cols"]

    preview_headers = []

    for col_idx in range(1, preview_ws.max_column + 1):
        header_value = preview_ws.cell(row=1, column=col_idx).value
        header_text = str(header_value).strip() if header_value is not None else ""

        if not header_text:
            header_text = "(blank header)"

        preview_headers.append(
            f"{get_column_letter(col_idx)} — {header_text}"
        )

    preview_data = {header: [] for header in preview_headers}
    duplicate_preview_count = 0

    for row_idx in range(2, preview_ws.max_row + 1):

    # Check all Found in columns.
        has_duplicate = any(
        preview_ws.cell(row=row_idx, column=col_idx).value
        for col_idx in found_col_indices
    )

        if not has_duplicate:
         continue

        duplicate_preview_count += 1

        for col_idx, header in enumerate(preview_headers, start=1):
            preview_data[header].append(
                preview_ws.cell(row=row_idx, column=col_idx).value
            )

    preview_wb.close()

    if duplicate_preview_count:
        st.caption(
            f"Showing {duplicate_preview_count} row(s) with duplicates from "
            f"'{st.session_state['duplicate_target_sheet']}'."
        )

        st.dataframe(
            preview_data,
            use_container_width=True,
            hide_index=True
        )

    else:
        st.info("No duplicate rows were found to preview.")

    # ==========================================
    # DOWNLOAD
    # ==========================================
    st.download_button(
        label="⬇ Download Checked Excel Workbook",
        data=st.session_state["duplicate_file"],
        file_name=st.session_state["duplicate_output_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )



# ==========================================
# FOOTER
# ==========================================
#st.markdown("""
#<div class="footer-wrap">
#    <div class="footer-item">⚡ &nbsp; Quick Results</div>
#    <div class="footer-item">🛡️ &nbsp; Data Safe &amp; Secure</div>
 #   <div class="footer-item">📈 &nbsp; Export Your Results</div>
#</div>
#""", unsafe_allow_html=True)
