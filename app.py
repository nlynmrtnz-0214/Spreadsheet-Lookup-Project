
import streamlit as st
import io
import base64
import os
from collections import defaultdict

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink


# ==========================================
# PAGE CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="Spreadsheet Lookup Project",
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
    padding: 26px 40px;
    border-radius: 17px;
    color: white;
    margin-bottom: 22px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 20px;
}

.header-left { display: flex; align-items: center; gap: 22px; }
.header-divider { border-left: 2px solid rgba(255,255,255,0.4); padding-left: 22px; }
.header-title { font-size: 34px; font-weight: 750; color: white; margin: 0; padding: 0; line-height: 1.15; }
.header-subtitle { color: black; font-size: 17px; margin-top: 4px; }

#.header-badge {
#    background: #02acd1;
#    color: white;
#    padding: 12px 20px;
#    border-radius: 30px;
#    font-size: 14px;
#    font-weight: 600;
#    white-space: nowrap;
#    display: flex;
#    align-items: center;
#    gap: 8px;
#}

div[data-testid="stVerticalBlockBorderWrapper"] {
    background: white;
    border-radius: 16px;
    border: 1px solid #eef2ef;
    box-shadow: 0 2px 10px rgba(16, 24, 40, 0.04);
    padding: 12px 22px;
}

.step-row { display: flex; align-items: center; gap: 18px; }

.step-number {
    background: #088bcc;
    color: white;
    min-width: 42px;
    width: 42px;
    height: 42px;
    border-radius: 50%;
    display: flex;
    justify-content: center;
    align-items: center;
    font-size: 20px;
    font-weight: bold;
}

.step-title { font-size: 21px; font-weight: 700; color: #045080; line-height: 1.25; }
.step-description { font-size: 15px; color: #5d6878; margin-top: 3px; }

div[data-testid="stFileUploader"] section {
    border: 1px solid #045080;
    border-radius: 10px;
    background: #f1f5f4;
    padding: 8px 10px 8px 16px;
    min-height: 62px;
    align-items: center;
}

div[data-testid="stFileUploaderDropzoneInstructions"] svg { display: none; }

div[data-testid="stFileUploaderDropzoneInstructions"] span,
div[data-testid="stFileUploaderDropzoneInstructions"] small { color: #045080; }

div[data-testid="stFileUploader"] button {
    border: 1px solid #045080;
    color: #0797f2;
    border-radius: 10px;
    background: white;
    font-weight: 600;
    min-height: 46px;
    padding: 0 22px;
}

div[data-testid="stFileUploader"] button:hover {
    border-color: black;
    background: #addfff;
    color: #027fcf;
}

div[data-baseweb="select"] > div {
    border-radius: 10px;
    min-height: 48px;
    background: white;
    border: 1px solid #d5ded9;
}

div[data-testid="stTextInput"] input {
    border-radius: 10px;
    min-height: 50px;
    background: #f1f5f4;
    border: 1px solid #d5ded9;
}

div[data-testid="stAlert"] { border-radius: 10px; }

div.stButton > button, div.stDownloadButton > button {
    background: #03588f;
    color: white;
    border: none;
    border-radius: 35px;
    font-size: 17px;
    font-weight: 700;
    padding: 12px 28px;
    min-height: 54px;
    transition: 0.2s;
    box-shadow: 0 5px 10px rgba(6, 72, 117, 0.22);
}

div.stButton > button:hover, div.stDownloadButton > button:hover {
    background: #82cfff;
    color: black;
    border: none;
}

.status-bar {
    background: #a4d1ed;
    color: #075b8f;
    border-radius: 10px;
    padding: 16px 22px;
    font-size: 16px;
    display: flex;
    align-items: center;
    gap: 16px;
    margin-top: 10px;
}

.footer-wrap {
    display: flex;
    justify-content: center;
    align-items: center;
    margin-top: 10px;
    padding: 18px 0 8px 0;
    border-top: 1px solid #e3e9e5;
}

.footer-item {
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 14px;
    color: #344054;
    font-size: 18px;
    padding: 6px 38px;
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
                <path d="M7 12.5l3.2 3.2L17 9"
                      stroke="#0756A3"
                      stroke-width="2.4"
                      fill="none"
                      stroke-linecap="round"
                      stroke-linejoin="round"/>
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
    """Return a safe worksheet column count."""

    return int(ws.max_column or 0)


def safe_max_row(ws):
    """Return a safe worksheet row count."""

    return int(ws.max_row or 0)


def get_column_options(ws):
    """Return every existing column, including columns with blank headers."""

    options = []

    for col_idx in range(1, safe_max_column(ws) + 1):

        header = ws.cell(row=1, column=col_idx).value
        letter = get_column_letter(col_idx)

        label = (
            str(header).strip()
            if header is not None and str(header).strip()
            else "(blank header)"
        )

        options.append({
            "index": col_idx,
            "label": f"{letter} — {label}",
            "header": header
        })

    return options


def suggested_column_index(options):
    """Choose a likely invoice-description/number column."""

    preferred = [
        "bill description",
        "invoice number",
        "invoice no",
        "document number",
        "document type"
    ]

    for wanted in preferred:

        for option in options:

            header = str(option["header"] or "").strip().casefold()

            if header == wanted:
                return option["index"]

    for option in options:

        header = str(option["header"] or "").strip().casefold()

        if (
            "invoice" in header
            or "bill description" in header
            or "document number" in header
        ):
            return option["index"]

    return options[0]["index"] if options else None


def find_found_in_columns(ws):
    """Find the Found in column and its consecutive additional result columns."""

    for col_idx in range(1, safe_max_column(ws) + 1):

        header = ws.cell(row=1, column=col_idx).value

        if (
            isinstance(header, str)
            and header.strip().casefold() == "found in"
        ):

            found_columns = [col_idx]
            next_number = 2

            while True:

                next_col = col_idx + len(found_columns)

                if next_col > safe_max_column(ws):
                    break

                next_header = ws.cell(row=1, column=next_col).value

                if (
                    str(next_header or "").strip().casefold()
                    == f"found in {next_number}".casefold()
                ):

                    found_columns.append(next_col)
                    next_number += 1

                else:
                    break

            return found_columns

    return []


# ==========================================
# DUPLICATE CHECKING FUNCTION
# ==========================================

def run_duplicate_check(
    workbook_bytes,
    target_sheet,
    comparison_sheets,
    selected_columns,
    output_name
):

    # Load the original workbook.
    workbook = load_workbook(
        io.BytesIO(workbook_bytes),
        data_only=False
    )

    try:

        target_ws = workbook[target_sheet]

        # Never compare the target worksheet against itself.
        comparison_sheets = [
            sheet for sheet in comparison_sheets
            if sheet != target_sheet
        ]

        # ==========================================
        # 1. FIND MATCHES IN COMPARISON SHEETS
        # ==========================================

        matches_by_value = defaultdict(list)

        for sheet_name in comparison_sheets:

            ws = workbook[sheet_name]
            col_idx = selected_columns[sheet_name]

            # Prevent repeated worksheet names for the same value.
            seen_values = set()

            for row_idx in range(2, safe_max_row(ws) + 1):

                normalized = clean_match_value(
                    ws.cell(row=row_idx, column=col_idx).value
                )

                if normalized and normalized not in seen_values:

                    matches_by_value[normalized].append(
                        (sheet_name, row_idx)
                    )

                    seen_values.add(normalized)

        # ==========================================
        # 2. LOCATE THE FOUND IN COLUMNS
        # ==========================================

        target_col_idx = selected_columns[target_sheet]

        existing_found_cols = find_found_in_columns(target_ws)

        if existing_found_cols:

            found_col_idx = existing_found_cols[0]
            existing_result_columns = len(existing_found_cols)

        else:

            found_col_idx = safe_max_column(target_ws) + 1
            existing_result_columns = 0

        # ==========================================
        # 3. IDENTIFY MATCHES IN THE TARGET SHEET
        # ==========================================

        found_values = {}
        duplicate_rows = 0
        duplicate_values = set()
        max_matches = 1

        for row_idx in range(2, safe_max_row(target_ws) + 1):

            normalized = clean_match_value(
                target_ws.cell(
                    row=row_idx,
                    column=target_col_idx
                ).value
            )

            matching_sheets = (
                matches_by_value.get(normalized, [])
                if normalized else []
            )

            found_values[row_idx] = matching_sheets

            if matching_sheets:

                duplicate_rows += 1
                duplicate_values.add(normalized)

                max_matches = max(
                    max_matches,
                    len(matching_sheets)
                )

        # ==========================================
        # 4. CREATE ADDITIONAL RESULT COLUMNS
        # ==========================================

        total_result_columns = max(
            existing_result_columns,
            max_matches
        )

        additional_columns = (
            total_result_columns - existing_result_columns
        )

        if existing_result_columns > 0 and additional_columns > 0:

            # Insert new columns immediately after existing result columns.
            target_ws.insert_cols(
                found_col_idx + existing_result_columns,
                amount=additional_columns
            )

        # ==========================================
        # 5. WRITE RESULT COLUMN HEADERS
        # ==========================================

        for offset in range(total_result_columns):

            col_idx = found_col_idx + offset

            if offset == 0:
                header = "Found in"
            else:
                header = f"Found in {offset + 1}"

            target_ws.cell(
                row=1,
                column=col_idx,
                value=header
            )

        # ==========================================
        # 6. WRITE RESULTS AND INTERNAL HYPERLINKS
        # ==========================================

        for row_idx, matching_sheets in found_values.items():

            for offset in range(total_result_columns):

                result_cell = target_ws.cell(
                    row=row_idx,
                    column=found_col_idx + offset
                )

                # Clear previous results and hyperlinks.
                result_cell.value = None
                result_cell.hyperlink = None

                if offset < len(matching_sheets):

                    sheet_name, matching_row = matching_sheets[offset]

                    result_cell.value = sheet_name

                    # Escape apostrophes in worksheet names.
                    escaped_sheet = sheet_name.replace("'", "''")

                    # Get the matching column in that worksheet.
                    matching_col = selected_columns[sheet_name]
                    matching_letter = get_column_letter(matching_col)

                    # Create an internal Excel hyperlink.
                    result_cell.hyperlink = Hyperlink(
                        ref=result_cell.coordinate,
                        location=(
                            f"'{escaped_sheet}'!"
                            f"{matching_letter}{matching_row}"
                        )
                    )

                    # Apply Excel hyperlink appearance.
                    result_cell.font = Font(
                        name=result_cell.font.name,
                        size=result_cell.font.sz,
                        bold=result_cell.font.bold,
                        italic=result_cell.font.italic,
                        color="0563C1",
                        underline="single"
                    )

                elif offset == 0:

                    # No duplicates found in comparison worksheets.
                    result_cell.value = "No Duplicate Found"

        # ==========================================
        # 7. SAVE CHECKED WORKBOOK
        # ==========================================

        output = io.BytesIO()

        workbook.save(output)

        output.seek(0)

        final_name = output_name.strip()

        if not final_name.lower().endswith(".xlsx"):
            final_name += ".xlsx"

        found_col_indices = list(
            range(
                found_col_idx,
                found_col_idx + total_result_columns
            )
        )

        return (
            output.getvalue(),
            duplicate_rows,
            len(duplicate_values),
            final_name,
            found_col_indices
        )

    finally:
        workbook.close()


# ==========================================
# HEADER
# ==========================================

logo_path = "logo.webp"

if os.path.exists(logo_path):

    with open(logo_path, "rb") as logo_file:

        logo_base64 = base64.b64encode(
            logo_file.read()
        ).decode()

    logo_html = (
        f'<img src="data:image/webp;base64,{logo_base64}" '
        f'style="width:86px;height:86px;object-fit:contain;">'
    )

else:

    logo_html = '<div class="header-icon">📊</div>'


st.markdown(f"""
<div class="header-box">
    <div class="header-left">
        <div>{logo_html}</div>
        <div class="header-divider">
            <h1 class="header-title">Spreadsheet Lookup Project</h1>
            <div class="header-subtitle">
                Find duplicate bill descriptions across worksheets in one workbook
            </div>
        </div>
    </div>
#    <div class="header-badge">
#        ✓ &nbsp; Fast &bull; Simple &bull; Reliable
#    </div>
#</div>
#""", unsafe_allow_html=True)


# ==========================================
# MAIN APPLICATION
# ==========================================

with st.container(border=True):

    # ==========================================
    # STEP 1: UPLOAD WORKBOOK
    # ==========================================

    left, right = st.columns(
        [1, 1.45],
        vertical_alignment="center"
    )

    with left:

        show_step(
            1,
            "Upload Excel Workbook",
            "Choose the original workbook containing your monthly worksheets."
        )

    with right:

        uploaded_file = st.file_uploader(
            "Upload Excel Workbook",
            type=["xlsx"],
            label_visibility="collapsed",
            key="workbook_upload"
        )

    workbook_bytes = (
        uploaded_file.getvalue()
        if uploaded_file is not None
        else None
    )

    workbook_sheet_names = []

    if workbook_bytes:

        try:

            preview_wb = load_workbook(
                io.BytesIO(workbook_bytes),
                read_only=False,
                data_only=False
            )

            workbook_sheet_names = preview_wb.sheetnames
            preview_wb.close()

            st.success(
                f"Workbook loaded successfully: "
                f"{len(workbook_sheet_names)} worksheet(s) found."
            )

        except Exception as error:

            st.error(f"Unable to read the workbook: {error}")
            workbook_sheet_names = []

    st.write("")

    # ==========================================
    # STEP 2: CHOOSE TARGET WORKSHEET
    # ==========================================

    left, right = st.columns(
        [1, 1.45],
        vertical_alignment="center"
    )

    with left:

        show_step(
            2,
            "Choose Worksheet to Update",
            "Duplicate results will be added to this worksheet."
        )

    with right:

        if workbook_sheet_names:

            default_target_index = (
                workbook_sheet_names.index("DEC")
                if "DEC" in workbook_sheet_names
                else 0
            )

            target_sheet = st.selectbox(
                "Worksheet to update",
                options=workbook_sheet_names,
                index=default_target_index,
                key="target_sheet"
            )

        else:

            target_sheet = None

            st.info(
                "Upload a workbook to choose the worksheet to update."
            )

    st.write("")

    # ==========================================
    # STEP 3: CHOOSE COMPARISON WORKSHEETS
    # ==========================================

    left, right = st.columns(
        [1, 1.45],
        vertical_alignment="center"
    )

    with left:

        show_step(
            3,
            "Choose Worksheets to Compare",
            "Select the other worksheets where the same bill description may appear."
        )

    with right:

        if workbook_sheet_names and target_sheet:

            other_sheets = [
                name for name in workbook_sheet_names
                if name != target_sheet
            ]

            candidate_headers = {
                "bill description",
                "invoice number",
                "invoice no",
                "document number",
                "document type"
            }

            default_compare = []

            compare_wb = load_workbook(
                io.BytesIO(workbook_bytes),
                read_only=False,
                data_only=True
            )

            for name in other_sheets:

                check_ws = compare_wb[name]

                column_count = safe_max_column(check_ws)

                if column_count == 0:
                    continue

                headers = [
                    str(check_ws.cell(1, col).value or "").strip().casefold()
                    for col in range(1, column_count + 1)
                ]

                has_invoice_header = any(
                    header in candidate_headers
                    for header in headers
                )

                first_header_is_blank = (
                    not headers or not headers[0]
                )

                first_data = str(
                    check_ws.cell(2, 1).value or ""
                ).strip().casefold()

                looks_like_invoice_rows = (
                    first_data.startswith("invoice ")
                    and first_header_is_blank
                )

                if has_invoice_header or looks_like_invoice_rows:
                    default_compare.append(name)

            compare_wb.close()

            comparison_sheets = st.multiselect(
                "Compare against",
                options=other_sheets,
                default=default_compare,
                help=(
                    "Only the selected comparison worksheets are searched. "
                    "They will not be modified."
                )
            )

        else:

            comparison_sheets = []

            st.info(
                "Choose the worksheet to update first."
            )

    st.write("")

    # ==========================================
    # STEP 4: SELECT MATCHING COLUMNS
    # ==========================================

    left, right = st.columns(
        [1, 1.45],
        vertical_alignment="center"
    )

    with left:

        show_step(
            4,
            "Select Matching Columns",
            "Choose the Bill Description or invoice-reference column in each worksheet."
        )

    with right:

        selected_columns = {}

        if workbook_bytes and target_sheet and comparison_sheets:

            config_wb = load_workbook(
                io.BytesIO(workbook_bytes),
                read_only=False,
                data_only=True
            )

            sheets_to_configure = [
                target_sheet
            ] + comparison_sheets

            st.caption(
                "The suggested column is selected automatically when "
                "a familiar header is found. You can change it for each worksheet."
            )

            for sheet_name in sheets_to_configure:

                ws = config_wb[sheet_name]

                options = get_column_options(ws)

                if not options:

                    st.warning(
                        f"{sheet_name} has no columns to check."
                    )

                    continue

                suggested_idx = suggested_column_index(options)

                labels = [
                    item["label"]
                    for item in options
                ]

                default_index = next(
                    (
                        i for i, item in enumerate(options)
                        if item["index"] == suggested_idx
                    ),
                    0
                )

                with st.expander(
                    f"{sheet_name} — choose matching column",
                    expanded=(len(sheets_to_configure) <= 3)
                ):

                    selected_label = st.selectbox(
                        f"Matching column in {sheet_name}",
                        options=labels,
                        index=default_index,
                        key=f"match_col_{sheet_name}"
                    )

                    selected_columns[sheet_name] = (
                        options[labels.index(selected_label)]["index"]
                    )

            config_wb.close()

        else:

            st.info(
                "Select at least one comparison worksheet "
                "to configure the matching columns."
            )

    st.write("")

    # ==========================================
    # STEP 5: OUTPUT FILE NAME
    # ==========================================

    left, right = st.columns(
        [1, 1.45],
        vertical_alignment="center"
    )

    with left:

        show_step(
            5,
            "Choose Output File Name",
            "Save a checked copy of your original workbook."
        )

    with right:

        output_name = st.text_input(
            "Output File Name",
            value="Invoice_Duplicate_Check.xlsx",
            label_visibility="collapsed"
        )

    st.write("")

    st.info(
        "The checker compares the selected matching-column values. "
        "Duplicate results are added to the worksheet you choose. "
        "Additional Found in columns are inserted when multiple "
        "comparison worksheets contain the same value."
    )

    # ==========================================
    # RUN BUTTON
    # ==========================================

    _, button_col, _ = st.columns([1, 1.1, 1])

    with button_col:

        run_check = st.button(
            "▶  Check for Duplicate Invoices",
            use_container_width=True
        )

    if run_check:

        # Clear previous results before starting a new check.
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

            st.error(
                "Please upload one Excel workbook."
            )

        elif not target_sheet:

            st.error(
                "Please choose the worksheet to update."
            )

        elif not comparison_sheets:

            st.error(
                "Please select at least one worksheet to compare against."
            )

        elif len(selected_columns) != len(comparison_sheets) + 1:

            st.error(
                "Please select a matching column for the target worksheet "
                "and every comparison worksheet."
            )

        elif not output_name.strip():

            st.error(
                "Please enter an output file name."
            )

        else:

            try:

                result = run_duplicate_check(
                    workbook_bytes,
                    target_sheet,
                    comparison_sheets,
                    selected_columns,
                    output_name
                )

                (
                    st.session_state["duplicate_file"],
                    st.session_state["duplicate_row_count"],
                    st.session_state["duplicate_invoice_count"],
                    st.session_state["duplicate_output_name"],
                    st.session_state["duplicate_found_cols"]
                ) = result

                st.session_state["duplicate_target_sheet"] = target_sheet

                st.success(
                    f"Duplicate check completed! Results were added to "
                    f"'{target_sheet}'. Additional Found in columns "
                    "were inserted where necessary."
                )

            except Exception as error:

                st.error(
                    f"Duplicate check failed: {error}"
                )

    # ==========================================
    # STATUS MESSAGE
    # ==========================================

    if "duplicate_file" in st.session_state:

        show_status(
            "Your checked workbook is ready. Matching worksheet names "
            "are listed in separate Found in columns with clickable Excel links."
        )

    elif workbook_bytes and workbook_sheet_names:

        show_status(
            "Workbook loaded. Choose the worksheet to update, "
            "select comparison sheets, and configure the matching columns."
        )

    else:

        show_status(
            "Ready to help! Upload one Excel workbook to begin."
        )


# ==========================================
# RESULTS AND DOWNLOAD
# ==========================================

if "duplicate_file" in st.session_state:

    st.markdown("## Duplicate Check Results")

    metric1, metric2 = st.columns(2)

    with metric1:

        st.metric(
            "Rows with Duplicates",
            st.session_state["duplicate_row_count"]
        )

    with metric2:

        st.metric(
            "Unique Descriptions Duplicated",
            st.session_state["duplicate_invoice_count"]
        )

    st.caption(
        f"Duplicate results for "
        f"'{st.session_state['duplicate_target_sheet']}' "
        "are displayed in separate Found in columns. "
        "Worksheet names in the downloaded Excel workbook are clickable "
        "internal links to the matching cells."
    )

    # ==========================================
    # DUPLICATE ROWS PREVIEW
    # ==========================================

    st.markdown("### Duplicate Rows Preview")

    preview_wb = load_workbook(
        io.BytesIO(st.session_state["duplicate_file"]),
        data_only=False
    )

    preview_ws = preview_wb[
        st.session_state["duplicate_target_sheet"]
    ]

    found_col_indices = st.session_state["duplicate_found_cols"]

    preview_headers = []

    for col_idx in range(1, preview_ws.max_column + 1):

        header_value = preview_ws.cell(
            row=1,
            column=col_idx
        ).value

        header_text = (
            str(header_value).strip()
            if header_value is not None
            else ""
        )

        if not header_text:
            header_text = "(blank header)"

        preview_headers.append(
            f"{get_column_letter(col_idx)} — {header_text}"
        )

    preview_data = {
        header: []
        for header in preview_headers
    }

    duplicate_preview_count = 0

    for row_idx in range(2, preview_ws.max_row + 1):

        # Check all Found in columns.
        # Ignore the "No Duplicate Found" message.
        has_duplicate = any(

            preview_ws.cell(
                row=row_idx,
                column=col_idx
            ).value

            and str(
                preview_ws.cell(
                    row=row_idx,
                    column=col_idx
                ).value
            ).strip().casefold() != "no duplicate found"

            for col_idx in found_col_indices
        )

        if not has_duplicate:
            continue

        duplicate_preview_count += 1

        for col_idx, header in enumerate(
            preview_headers,
            start=1
        ):

            preview_data[header].append(
                preview_ws.cell(
                    row=row_idx,
                    column=col_idx
                ).value
            )

    preview_wb.close()

    if duplicate_preview_count:

        st.caption(
            f"Showing {duplicate_preview_count} row(s) with duplicates "
            f"from '{st.session_state['duplicate_target_sheet']}'."
        )

        st.dataframe(
            preview_data,
            use_container_width=True,
            hide_index=True
        )

    else:

        st.info(
            "No duplicate rows were found to preview."
        )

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

# st.markdown("""
# <div class="footer-wrap">
#     <div class="footer-item">⚡ &nbsp; Quick Results</div>
#     <div class="footer-item">🛡️ &nbsp; Data Safe &amp; Secure</div>
#     <div class="footer-item">📈 &nbsp; Export Your Results</div>
# </div>
# """, unsafe_allow_html=True)
