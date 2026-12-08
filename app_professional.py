import io
import zipfile
from datetime import datetime
from numbers import Number
from pathlib import Path

import streamlit as st
from openpyxl import load_workbook


# ============================================================
# PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Specification Factor Multiplier",
    page_icon="📊",
    layout="wide",
)

st.title("Specification Factor Multiplier")
st.caption("Upload your factor sheet and specification files, configure the range, and process model specifications.")

st.markdown(
    """
    <style>
    .stApp {
        background: #f6f8fb;
    }
    [data-testid="stHeader"] {
        background: rgba(246, 248, 251, 0.92);
    }
    .block-container {
        padding-top: 2.2rem;
        padding-bottom: 3rem;
        max-width: 1180px;
    }
    h1, h2, h3 {
        color: #172b4d;
        letter-spacing: -0.02em;
    }
    [data-testid="stFileUploader"] {
        background: #ffffff;
        border: 1px solid #d9e1ec;
        border-radius: 10px;
        padding: 0.65rem;
    }
    [data-testid="stTextInput"] input {
        border-radius: 8px;
    }
    div.stButton > button,
    div.stFormSubmitButton > button,
    div.stDownloadButton > button {
        border-radius: 8px;
        font-weight: 600;
        min-height: 2.7rem;
    }
    [data-testid="stMetric"] {
        background: #ffffff;
        border: 1px solid #e1e7ef;
        border-radius: 10px;
        padding: 0.85rem 1rem;
    }
    [data-testid="stAlert"] {
        border-radius: 9px;
    }
    hr {
        border-color: #e1e7ef;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# DEFAULTS
# ============================================================

WORKFLOWS = {
    "national": {
        "label": "National Spec Multiplication",
        "sheet": "Base Hypothesis",
        "variable_column": 11,  # K
        "start_column": 12,    # L
        "end_column": 43,      # AQ
        "description": (
            "Updates only the **Base Hypothesis** tab. Matches variables in "
            "Column K and multiplies numeric values across the selected column range."
        ),
    },
    "granular": {
        "label": "Granular Spec Multiplication",
        "sheet": "OVERRIDE",
        "variable_column": 2,  # B
        "start_column": 4,     # D
        "end_column": 5,       # E
        "description": (
            "Updates only the **OVERRIDE** tab. Matches variables in Column B "
            "and multiplies numeric Min/Max values across the selected column range."
        ),
    },
}


# ============================================================
# COMMON HELPERS
# ============================================================

def is_numeric(value):
    return isinstance(value, Number) and not isinstance(value, bool)


def column_letter(column_number):
    """Convert a 1-based Excel column number to its letter."""
    result = ""
    while column_number:
        column_number, remainder = divmod(column_number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def read_factor_workbook(factor_bytes, factor_sheet_name=None):
    """Read model columns and variable rows from the uploaded factor workbook."""
    factor_stream = io.BytesIO(factor_bytes)
    factor_wb = load_workbook(
        factor_stream,
        data_only=True,
        read_only=True,
    )

    try:
        if factor_sheet_name:
            if factor_sheet_name not in factor_wb.sheetnames:
                raise ValueError(
                    f"Factor sheet '{factor_sheet_name}' was not found. "
                    f"Available sheets: {', '.join(factor_wb.sheetnames)}"
                )
            ws = factor_wb[factor_sheet_name]
        else:
            ws = factor_wb.active

        model_columns = {}
        for col in range(2, ws.max_column + 1):
            model_name = ws.cell(row=1, column=col).value
            if model_name is not None and str(model_name).strip():
                model_columns[str(model_name).strip()] = col

        variable_rows = {}
        for row in range(2, ws.max_row + 1):
            variable = ws.cell(row=row, column=1).value
            if variable is not None and str(variable).strip():
                variable_rows[str(variable).strip()] = row

        if not model_columns:
            raise ValueError(
                "No model names found in Row 1, starting from Column B."
            )
        if not variable_rows:
            raise ValueError(
                "No variables found in Column A, starting from Row 2."
            )

        # Keep factor values in memory so the uploaded factor workbook
        # does not need to be reopened for every model.
        factors = {}
        for variable, factor_row in variable_rows.items():
            factors[variable] = {}
            for model_name, model_col in model_columns.items():
                factors[variable][model_name] = ws.cell(
                    row=factor_row,
                    column=model_col,
                ).value

        return model_columns, variable_rows, factors
    finally:
        factor_wb.close()


def process_one_spec(
    spec_file,
    workflow,
    model_name,
    factors_for_model,
    start_column,
    end_column,
    log,
):
    """Apply factors to one uploaded specification workbook and return bytes."""
    spec_bytes = spec_file.getvalue()
    file_name = spec_file.name
    keep_vba = file_name.lower().endswith(".xlsm")

    spec_wb = load_workbook(
        io.BytesIO(spec_bytes),
        keep_vba=keep_vba,
    )

    try:
        target_sheet = workflow["sheet"]
        if target_sheet not in spec_wb.sheetnames:
            raise ValueError(f"Worksheet '{target_sheet}' is missing.")

        ws = spec_wb[target_sheet]
        variable_column = workflow["variable_column"]

        updated_cells = 0
        matched_rows = 0
        matched_variables = 0

        log(f"  Target worksheet: {target_sheet}")
        log(
            f"  Multiplication range: "
            f"{column_letter(start_column)} to {column_letter(end_column)}"
        )

        # Match every factor variable against the relevant variable column.
        for variable, factor in factors_for_model.items():
            if not is_numeric(factor):
                continue

            factor = float(factor)
            rows_for_variable = 0
            cells_for_variable = 0

            for row in range(1, ws.max_row + 1):
                spec_variable = ws.cell(
                    row=row,
                    column=variable_column,
                ).value

                if spec_variable is None:
                    continue
                if str(spec_variable).strip() != variable:
                    continue

                rows_for_variable += 1

                for col in range(start_column, end_column + 1):
                    cell = ws.cell(row=row, column=col)

                    # Preserve blank cells and leave text/formulas unchanged.
                    if cell.value is None or not is_numeric(cell.value):
                        continue

                    cell.value = cell.value * factor
                    cells_for_variable += 1

            if rows_for_variable:
                matched_variables += 1
                matched_rows += rows_for_variable
                updated_cells += cells_for_variable
                log(
                    f"  {variable}: factor={factor!r}; "
                    f"matching rows={rows_for_variable}; "
                    f"numeric cells multiplied={cells_for_variable}"
                )

        output = io.BytesIO()
        spec_wb.save(output)
        output.seek(0)

        return output.getvalue(), updated_cells, matched_rows, matched_variables
    finally:
        spec_wb.close()


# ============================================================
# WORKFLOW RUNNER
# ============================================================

def run_workflow(
    mode,
    factor_file,
    spec_files,
    factor_sheet_name,
    start_column,
    end_column,
    output_folder_path=None,
):
    workflow = WORKFLOWS[mode]
    logs = []
    results = []
    failed = []
    output_files = {}
    saved_output_paths = []
    total_cells = 0
    successful = 0

    def log(message):
        logs.append(message)

    model_columns, variable_rows, factors = read_factor_workbook(
        factor_file.getvalue(),
        factor_sheet_name or None,
    )

    log(f"Models identified in factor workbook: {len(model_columns)}")
    log(f"Variables identified in factor workbook: {len(variable_rows)}")
    log(
        f"Multiplication range selected: "
        f"{column_letter(start_column)}:{column_letter(end_column)}"
    )

    # Build a filename lookup using the filename without its extension.
    uploaded_specs = {}
    duplicate_names = []
    for spec_file in spec_files:
        stem = Path(spec_file.name).stem.strip()
        if stem in uploaded_specs:
            duplicate_names.append(spec_file.name)
        uploaded_specs[stem] = spec_file

    if duplicate_names:
        log(
            "Warning: duplicate specification model filenames were uploaded; "
            "the last uploaded file for a duplicate model name will be used."
        )

    total_models = len(model_columns)
    progress = st.progress(0, text="Starting processing...")
    status = st.empty()
    log_area = st.empty()

    for index, (model_name, model_col) in enumerate(
        model_columns.items(),
        start=1,
    ):
        log("")
        log("=" * 68)
        log(f"Processing model {index}/{total_models}: {model_name}")

        spec_file = uploaded_specs.get(model_name)

        if spec_file is None:
            reason = "No uploaded .xlsx/.xlsm file with this model name."
            log(f"  FAILED: {reason}")
            failed.append((model_name, reason))
            results.append({
                "Model": model_name,
                "Status": "Specification file not uploaded",
                "Variables matched": 0,
                "Rows matched": 0,
                "Cells multiplied": 0,
            })
        else:
            try:
                log(f"  Uploaded file: {spec_file.name}")

                factors_for_model = {
                    variable: factors[variable][model_name]
                    for variable in variable_rows
                }

                processed_bytes, cells, rows, variables = process_one_spec(
                    spec_file=spec_file,
                    workflow=workflow,
                    model_name=model_name,
                    factors_for_model=factors_for_model,
                    start_column=start_column,
                    end_column=end_column,
                    log=log,
                )

                output_name = spec_file.name
                output_files[output_name] = processed_bytes

                # Save a copy to the requested output folder when a path is supplied.
                if output_folder_path and output_folder_path.strip():
                    output_dir = Path(output_folder_path.strip()).expanduser()
                    output_dir.mkdir(parents=True, exist_ok=True)
                    saved_path = output_dir / output_name
                    saved_path.write_bytes(processed_bytes)
                    saved_output_paths.append(str(saved_path))
                    log(f"  Saved to output folder: {saved_path}")

                successful += 1
                total_cells += cells
                log(f"  COMPLETED: {cells} numeric cells multiplied.")
                log(f"  Output prepared: {output_name}")

                results.append({
                    "Model": model_name,
                    "Status": "Completed",
                    "Variables matched": variables,
                    "Rows matched": rows,
                    "Cells multiplied": cells,
                })

            except Exception as exc:
                reason = str(exc)
                log(f"  FAILED: {reason}")
                failed.append((model_name, reason))
                results.append({
                    "Model": model_name,
                    "Status": f"Failed: {reason}",
                    "Variables matched": 0,
                    "Rows matched": 0,
                    "Cells multiplied": 0,
                })

        progress.progress(
            index / total_models,
            text=f"Processed {index} of {total_models} models",
        )
        status.info(f"Latest model: {model_name}")
        log_area.code("\n".join(logs[-100:]), language="text")

    progress.empty()
    status.success("Processing finished.")

    summary = {
        "models_identified": total_models,
        "successful": successful,
        "failed": len(failed),
        "total_cells": total_cells,
        "outputs_created": len(output_files),
    }

    return logs, results, failed, summary, output_files, saved_output_paths


# ============================================================
# USER INTERFACE
# ============================================================

if "selected_mode" not in st.session_state:
    st.session_state.selected_mode = None

if st.session_state.selected_mode is None:
    st.subheader("Select multiplication type")

    national_col, granular_col = st.columns(2, gap="large")

    with national_col:
        st.markdown("### National Spec Multiplication")
        st.write(
            "Updates the **Base Hypothesis** tab. "
            "Default range: **L:AQ**. You can change the start and end columns."
        )
        if st.button(
            "Open National Spec Multiplication",
            use_container_width=True,
            type="primary",
        ):
            st.session_state.selected_mode = "national"
            st.rerun()

    with granular_col:
        st.markdown("### Granular Spec Multiplication")
        st.write(
            "Updates the **OVERRIDE** tab. "
            "Default range: **D:E** (Min and Max). You can change the range."
        )
        if st.button(
            "Open Granular Spec Multiplication",
            use_container_width=True,
            type="primary",
        ):
            st.session_state.selected_mode = "granular"
            st.rerun()

else:
    mode = st.session_state.selected_mode
    workflow = WORKFLOWS[mode]

    header_col, back_col = st.columns([5, 1])
    with header_col:
        st.subheader(workflow["label"])
    with back_col:
        if st.button("← Back", use_container_width=True):
            st.session_state.selected_mode = None
            st.rerun()

    st.write(workflow["description"])

    st.markdown("### 1. Upload files")

    factor_file = st.file_uploader(
        "Factor Sheet",
        type=["xlsx", "xlsm"],
        accept_multiple_files=False,
        key=f"{mode}_factor_file",
        help="Browse and select the Excel file containing model-specific factors.",
    )

    spec_label = "Spec Files (National)" if mode == "national" else "Spec Files (Granular)"
    spec_files = st.file_uploader(
        spec_label,
        type=["xlsx", "xlsm"],
        accept_multiple_files=True,
        key=f"{mode}_spec_files",
        help=(
            "Browse and select the relevant Excel spec files. "
            "Each filename (without extension) must match a model name "
            "in the Factor Sheet."
        ),
    )

    if factor_file:
        st.success(f"Factor workbook selected: {factor_file.name}")

    if spec_files:
        st.success(f"{len(spec_files)} specification file(s) selected.")
        with st.expander("View uploaded specification files"):
            for uploaded_file in spec_files:
                st.write(f"• {uploaded_file.name}")

    st.markdown("### 2. Output location")

    output_folder_path = st.text_input(
        "Output Folder Path",
        value="",
        placeholder=r"e.g. C:\Users\YourName\Documents\Spec_Output",
        help=(
            "Optional. Enter a folder path on the computer/server running Streamlit "
            "to save processed workbooks there. Leave blank to use the ZIP download only."
        ),
        key=f"{mode}_output_folder",
    )

    st.markdown("### 3. Multiplication settings")

    default_start = workflow["start_column"]
    default_end = workflow["end_column"]

    # Defaults are the original column ranges. Users can change either end.
    start_default_letter = column_letter(default_start)
    end_default_letter = column_letter(default_end)

    settings_col1, settings_col2 = st.columns(2)

    with settings_col1:
        start_letter = st.text_input(
            "Start column",
            value=start_default_letter,
            key=f"{mode}_start_col",
            help=f"Default: {start_default_letter}",
        ).strip().upper()

    with settings_col2:
        end_letter = st.text_input(
            "End column",
            value=end_default_letter,
            key=f"{mode}_end_col",
            help=f"Default: {end_default_letter}",
        ).strip().upper()

    factor_sheet_name = st.text_input(
        "Factor worksheet name (optional)",
        value="",
        key=f"{mode}_factor_sheet",
        help="Leave blank to use the first/active worksheet in the factor workbook.",
    ).strip()

    def excel_column_to_number(label):
        label = label.strip().upper()
        if not label or not label.isalpha():
            raise ValueError(f"'{label}' is not a valid Excel column label.")

        number = 0
        for character in label:
            number = number * 26 + (ord(character) - ord("A") + 1)
        return number

    try:
        start_column = excel_column_to_number(start_letter)
        end_column = excel_column_to_number(end_letter)
        if start_column > end_column:
            st.error("Start column must be less than or equal to end column.")
            valid_columns = False
        else:
            valid_columns = True
            st.info(
                f"Selected multiplication range: "
                f"**{start_letter}:{end_letter}**. "
                f"Blank cells and non-numeric cells will be left unchanged."
            )
    except ValueError as exc:
        st.error(str(exc))
        valid_columns = False

    st.markdown("### 4. Run multiplication")

    ready = bool(factor_file and spec_files and valid_columns)

    if st.button(
        "Start Multiplication",
        type="primary",
        use_container_width=True,
        disabled=not ready,
    ):
        st.session_state.pop("last_run", None)

        with st.spinner("Processing uploaded specification workbooks..."):
            try:
                logs, results, failed, summary, output_files, saved_output_paths = run_workflow(
                    mode=mode,
                    factor_file=factor_file,
                    spec_files=spec_files,
                    factor_sheet_name=factor_sheet_name,
                    start_column=start_column,
                    end_column=end_column,
                    output_folder_path=output_folder_path,
                )

                st.session_state.last_run = {
                    "mode": mode,
                    "logs": logs,
                    "results": results,
                    "failed": failed,
                    "summary": summary,
                    "output_files": output_files,
                    "saved_output_paths": saved_output_paths,
                    "output_folder_path": output_folder_path,
                }
            except Exception as exc:
                st.error(f"Could not start processing: {exc}")

    run = st.session_state.get("last_run")

    if run and run["mode"] == mode:
        st.divider()
        st.subheader("Processing summary")

        summary = run["summary"]
        metric1, metric2, metric3, metric4 = st.columns(4)

        metric1.metric("Models identified", summary["models_identified"])
        metric2.metric("Successfully processed", summary["successful"])
        metric3.metric("Failed models", summary["failed"])
        metric4.metric("Numeric cells multiplied", f'{summary["total_cells"]:,}')

        if run["results"]:
            st.markdown("#### Model-level results")
            st.dataframe(
                run["results"],
                use_container_width=True,
                hide_index=True,
            )

        if run["failed"]:
            with st.expander("Failed models", expanded=True):
                for model, reason in run["failed"]:
                    st.error(f"{model}: {reason}")

        if run["output_files"]:
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(
                zip_buffer,
                "w",
                compression=zipfile.ZIP_DEFLATED,
            ) as zip_file:
                for output_name, output_bytes in run["output_files"].items():
                    zip_file.writestr(output_name, output_bytes)

            zip_buffer.seek(0)
            st.download_button(
                "Download processed specification files (ZIP)",
                data=zip_buffer.getvalue(),
                file_name=(
                    f"{mode}_spec_outputs_"
                    f"{datetime.now():%Y%m%d_%H%M%S}.zip"
                ),
                mime="application/zip",
                use_container_width=True,
            )
        else:
            st.warning("No output workbooks were created.")

        if run.get("saved_output_paths"):
            st.success(
                f"Saved {len(run['saved_output_paths'])} processed workbook(s) "
                f"to: {run['output_folder_path']}"
            )
        elif run.get("output_folder_path", "").strip():
            st.warning(
                "No files were saved to the specified output folder. "
                "Check the processing log for details."
            )

        with st.expander("Detailed processing log"):
            st.code("\n".join(run["logs"]), language="text")

st.divider()
st.caption(
    "Files are selected using the browser's upload controls. "
    "The app processes the uploaded copies and provides the results as a ZIP; "
    "it does not access local or mapped-drive folders directly."
)
