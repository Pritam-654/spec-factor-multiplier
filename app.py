import os
import io
import zipfile
import tempfile
from pathlib import Path
from numbers import Number
from datetime import datetime

import streamlit as st
from openpyxl import load_workbook


# ============================================================
# PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Specification Factor Multiplier",
    page_icon="📊",
    layout="wide"
)

st.title("Specification Factor Multiplier")
st.caption("Choose a specification type to apply model-specific factors.")


# ============================================================
# DEFAULT PATHS
# ============================================================

DEFAULTS = {
    "national": {
        "factor": r"M:\VS\Oct'26\Sales\Specs\12.08\Run3\National\Factors\Factors.xlsx",
        "input": r"M:\VS\Oct'26\Sales\Specs\12.08\Run3\National\Input",
        "output": r"M:\VS\Oct'26\Sales\Specs\12.08\Run3\National\Output",
    },
    "granular": {
        "factor": r"M:\VS\Oct'26\Sales\Specs\12.08\Run3\Granular\Factors\Factors.xlsx",
        "input": r"M:\VS\Oct'26\Sales\Specs\12.08\Run3\Granular\Input",
        "output": r"M:\VS\Oct'26\Sales\Specs\12.08\Run3\Granular\Output",
    },
}


# ============================================================
# COMMON HELPERS
# ============================================================

def is_numeric(value):
    return isinstance(value, Number) and not isinstance(value, bool)


def find_spec_file(folder, model_name):
    """Find an exact model-name match with a supported Excel extension."""
    for ext in (".xlsx", ".xlsm"):
        candidate = os.path.join(folder, str(model_name).strip() + ext)
        if os.path.isfile(candidate):
            return candidate
    return None


def load_factor_mapping(factor_file, factor_sheet=None):
    """Return model columns and variable rows from the factor workbook."""
    factor_wb = load_workbook(factor_file, data_only=True, read_only=True)

    try:
        if factor_sheet:
            if factor_sheet not in factor_wb.sheetnames:
                raise ValueError(f"Factor sheet '{factor_sheet}' was not found.")
            ws = factor_wb[factor_sheet]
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

        return model_columns, variable_rows
    finally:
        factor_wb.close()


# ============================================================
# NATIONAL MULTIPLICATION
# ============================================================

def process_national_model(
    spec_path, output_path, model_name, model_col,
    variable_rows, factor_ws_values, log
):
    target_sheet = "Base Hypothesis"
    variable_column = 11       # K
    start_column = 12          # L
    end_column = 43            # AQ

    keep_vba = spec_path.lower().endswith(".xlsm")
    spec_wb = load_workbook(spec_path, keep_vba=keep_vba)

    try:
        if target_sheet not in spec_wb.sheetnames:
            raise ValueError("Base Hypothesis tab is missing.")

        ws = spec_wb[target_sheet]
        log(f"  Target tab: {target_sheet}")
        log("  Multiplying numeric values from Column L through Column AQ.")

        updated_cells = 0
        matched_rows = 0
        matched_variables = 0

        for variable, factor_row in variable_rows.items():
            factor = factor_ws_values.cell(
                row=factor_row, column=model_col
            ).value

            if not is_numeric(factor):
                continue

            factor = float(factor)
            variable_rows_found = 0
            cells_for_variable = 0

            for row in range(1, ws.max_row + 1):
                spec_variable = ws.cell(row=row, column=variable_column).value

                if spec_variable is None:
                    continue
                if str(spec_variable).strip() != variable:
                    continue

                variable_rows_found += 1

                for col in range(start_column, end_column + 1):
                    cell = ws.cell(row=row, column=col)

                    # Blank cells and non-numeric cells are left unchanged.
                    if cell.value is None or not is_numeric(cell.value):
                        continue

                    cell.value = cell.value * factor
                    cells_for_variable += 1

            if variable_rows_found:
                matched_variables += 1
                matched_rows += variable_rows_found
                updated_cells += cells_for_variable
                log(
                    f"  {variable}: factor={factor:g}; "
                    f"rows={variable_rows_found}; cells multiplied={cells_for_variable}"
                )

        spec_wb.save(output_path)
        return updated_cells, matched_rows, matched_variables
    finally:
        spec_wb.close()


# ============================================================
# GRANULAR MULTIPLICATION
# ============================================================

def process_granular_model(
    spec_path, output_path, model_name, model_col,
    variable_rows, factor_ws_values, log
):
    target_sheet = "OVERRIDE"
    variable_column = 2       # B
    min_column = 4            # D
    max_column = 5            # E

    keep_vba = spec_path.lower().endswith(".xlsm")
    spec_wb = load_workbook(spec_path, keep_vba=keep_vba)

    try:
        if target_sheet not in spec_wb.sheetnames:
            raise ValueError("OVERRIDE tab is missing.")

        ws = spec_wb[target_sheet]
        log(f"  Target tab: {target_sheet}")
        log("  Multiplying Min (D) and Max (E).")

        updated_rows = 0
        updated_cells = 0
        matched_variables = 0

        for variable, factor_row in variable_rows.items():
            factor = factor_ws_values.cell(
                row=factor_row, column=model_col
            ).value

            if not is_numeric(factor):
                continue

            factor = float(factor)
            rows_for_variable = 0
            cells_for_variable = 0

            for row in range(2, ws.max_row + 1):
                spec_variable = ws.cell(row=row, column=variable_column).value

                if spec_variable is None:
                    continue
                if str(spec_variable).strip() != variable:
                    continue

                rows_for_variable += 1

                for col in (min_column, max_column):
                    cell = ws.cell(row=row, column=col)

                    if cell.value is None or not is_numeric(cell.value):
                        continue

                    cell.value = cell.value * factor
                    cells_for_variable += 1

            if rows_for_variable:
                matched_variables += 1
                updated_rows += rows_for_variable
                updated_cells += cells_for_variable
                log(
                    f"  {variable}: factor={factor:g}; "
                    f"occurrences={rows_for_variable}; cells multiplied={cells_for_variable}"
                )

        spec_wb.save(output_path)
        return updated_cells, updated_rows, matched_variables
    finally:
        spec_wb.close()


# ============================================================
# RUN SELECTED WORKFLOW
# ============================================================

def run_workflow(mode, factor_file, input_folder, output_folder, factor_sheet):
    logs = []
    results = []
    failed = []
    total_cells = 0
    successful = 0

    def log(message):
        logs.append(message)

    if not os.path.isfile(factor_file):
        raise FileNotFoundError(f"Factor file not found: {factor_file}")
    if not os.path.isdir(input_folder):
        raise FileNotFoundError(f"Input folder not found: {input_folder}")

    os.makedirs(output_folder, exist_ok=True)

    # Read factor workbook once for mapping and values.
    factor_wb = load_workbook(factor_file, data_only=True, read_only=True)
    try:
        if factor_sheet:
            if factor_sheet not in factor_wb.sheetnames:
                raise ValueError(f"Factor sheet '{factor_sheet}' was not found.")
            factor_ws = factor_wb[factor_sheet]
        else:
            factor_ws = factor_wb.active

        model_columns = {}
        for col in range(2, factor_ws.max_column + 1):
            model_name = factor_ws.cell(row=1, column=col).value
            if model_name is not None and str(model_name).strip():
                model_columns[str(model_name).strip()] = col

        variable_rows = {}
        for row in range(2, factor_ws.max_row + 1):
            variable = factor_ws.cell(row=row, column=1).value
            if variable is not None and str(variable).strip():
                variable_rows[str(variable).strip()] = row

        log(f"Models identified in factor sheet: {len(model_columns)}")
        log(f"Variables identified in factor sheet: {len(variable_rows)}")

        if not model_columns:
            raise ValueError("No model names were found in Row 1, starting from Column B.")
        if not variable_rows:
            raise ValueError("No variables were found in Column A, starting from Row 2.")

        model_items = list(model_columns.items())
        progress = st.progress(0, text="Starting...")
        status = st.empty()
        log_box = st.empty()

        for index, (model_name, model_col) in enumerate(model_items, start=1):
            log("")
            log("=" * 68)
            log(f"Processing model {index}/{len(model_items)}: {model_name}")

            spec_path = find_spec_file(input_folder, model_name)
            if not spec_path:
                reason = "Matching .xlsx or .xlsm specification file not found."
                log(f"  FAILED: {reason}")
                failed.append((model_name, reason))
            else:
                output_path = os.path.join(output_folder, os.path.basename(spec_path))
                log(f"  Input: {os.path.basename(spec_path)}")

                try:
                    if mode == "national":
                        updated_cells, updated_rows, matched_vars = process_national_model(
                            spec_path, output_path, model_name, model_col,
                            variable_rows, factor_ws, log
                        )
                    else:
                        updated_cells, updated_rows, matched_vars = process_granular_model(
                            spec_path, output_path, model_name, model_col,
                            variable_rows, factor_ws, log
                        )

                    successful += 1
                    total_cells += updated_cells
                    results.append({
                        "Model": model_name,
                        "Status": "Completed",
                        "Variables matched": matched_vars,
                        "Rows matched": updated_rows,
                        "Cells multiplied": updated_cells,
                        "Output file": os.path.basename(output_path),
                    })
                    log(f"  COMPLETED: {updated_cells} numeric cells multiplied.")
                    log(f"  Saved to: {output_path}")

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
                        "Output file": "",
                    })

            progress.progress(index / len(model_items), text=f"Processed {index} of {len(model_items)} models")
            status.info(f"Processing: {model_name}")
            log_box.code("\n".join(logs[-100:]), language="text")

        progress.empty()
        status.success("Processing finished.")
    finally:
        factor_wb.close()

    summary = {
        "models_identified": len(model_columns),
        "successful": successful,
        "failed": len(failed),
        "total_cells": total_cells,
    }
    return logs, results, failed, summary


# ============================================================
# USER INTERFACE
# ============================================================

if "selected_mode" not in st.session_state:
    st.session_state.selected_mode = None

if st.session_state.selected_mode is None:
    st.subheader("Select multiplication type")

    col1, col2 = st.columns(2, gap="large")

    with col1:
        st.markdown("### National Spec Multiplication")
        st.write(
            "Updates the **Base Hypothesis** tab. "
            "Matches variables in Column K and multiplies numeric values "
            "from Column L through AQ."
        )
        if st.button("Open National Spec Multiplication", use_container_width=True, type="primary"):
            st.session_state.selected_mode = "national"
            st.rerun()

    with col2:
        st.markdown("### Granular Spec Multiplication")
        st.write(
            "Updates the **OVERRIDE** tab. "
            "Matches variables in Column B and multiplies Min and Max "
            "values in Columns D and E."
        )
        if st.button("Open Granular Spec Multiplication", use_container_width=True, type="primary"):
            st.session_state.selected_mode = "granular"
            st.rerun()

else:
    mode = st.session_state.selected_mode
    title = "National Spec Multiplication" if mode == "national" else "Granular Spec Multiplication"

    top_left, top_right = st.columns([5, 1])
    with top_left:
        st.subheader(title)
    with top_right:
        if st.button("← Back"):
            st.session_state.selected_mode = None
            st.rerun()

    defaults = DEFAULTS[mode]

    with st.form(key=f"{mode}_settings"):
        st.markdown("#### Folder and file locations")
        factor_file = st.text_input("Factor workbook path", value=defaults["factor"])
        input_folder = st.text_input("Input specification folder", value=defaults["input"])
        output_folder = st.text_input("Output folder", value=defaults["output"])
        factor_sheet = st.text_input(
            "Factor sheet name (leave blank to use the first/active sheet)",
            value=""
        )

        st.markdown("#### Processing rules")
        if mode == "national":
            st.info(
                "Worksheet: Base Hypothesis | Variable: Column K | "
                "Multiplication range: L:AQ | Blank cells are preserved."
            )
        else:
            st.info(
                "Worksheet: OVERRIDE | Variable: Column B | "
                "Min: Column D | Max: Column E | Blank cells are preserved."
            )

        submitted = st.form_submit_button(
            "Start Multiplication",
            type="primary",
            use_container_width=True
        )

    if submitted:
        st.session_state.pop("last_run", None)
        try:
            with st.spinner("Processing specification files..."):
                logs, results, failed, summary = run_workflow(
                    mode=mode,
                    factor_file=factor_file.strip(),
                    input_folder=input_folder.strip(),
                    output_folder=output_folder.strip(),
                    factor_sheet=factor_sheet.strip() or None,
                )

            st.session_state.last_run = {
                "logs": logs,
                "results": results,
                "failed": failed,
                "summary": summary,
                "output_folder": output_folder.strip(),
                "mode": mode,
            }
        except Exception as exc:
            st.error(f"Could not start processing: {exc}")

    run = st.session_state.get("last_run")
    if run and run["mode"] == mode:
        st.divider()
        st.subheader("Processing summary")

        s = run["summary"]
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Models identified", s["models_identified"])
        c2.metric("Successfully processed", s["successful"])
        c3.metric("Failed models", s["failed"])
        c4.metric("Numeric cells multiplied", f'{s["total_cells"]:,}')

        if run["results"]:
            st.markdown("#### Model-level results")
            st.dataframe(run["results"], use_container_width=True, hide_index=True)

        if run["failed"]:
            with st.expander("Failed models", expanded=True):
                for model, reason in run["failed"]:
                    st.error(f"{model}: {reason}")

        with st.expander("Detailed processing log"):
            st.code("\n".join(run["logs"]), language="text")

        # Create a ZIP containing the generated output workbooks.
        output_dir = run["output_folder"]
        if os.path.isdir(output_dir):
            output_files = [
                os.path.join(output_dir, name)
                for name in os.listdir(output_dir)
                if name.lower().endswith((".xlsx", ".xlsm"))
                and os.path.isfile(os.path.join(output_dir, name))
            ]

            if output_files:
                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                    for file_path in output_files:
                        zf.write(file_path, arcname=os.path.basename(file_path))

                zip_buffer.seek(0)
                st.download_button(
                    "Download output workbooks (ZIP)",
                    data=zip_buffer.getvalue(),
                    file_name=f"{mode}_spec_outputs_{datetime.now():%Y%m%d_%H%M%S}.zip",
                    mime="application/zip",
                    use_container_width=True,
                )
            else:
                st.warning("No output workbooks were found in the output folder.")

st.divider()
st.caption(
    "The app processes files on the machine where Streamlit is running. "
    "Run it on a computer that has access to the configured folders and mapped drives."
)
