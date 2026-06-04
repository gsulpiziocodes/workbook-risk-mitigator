"""Risk scanners for Excel workbook analysis."""

import re
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.cell.cell import Cell, MergedCell

from .models import Finding


# Important columns that shouldn't have blanks
IMPORTANT_COLUMNS = {
    "sku", "item", "part number", "part_number", "partnumber", "part no", "part#",
    "supplier", "vendor", "lead time", "leadtime", "lead_time",
    "quantity", "qty", "quantity on hand", "qoh",
    "price", "unit price", "cost", "unit cost",
    "inventory", "stock", "on hand"
}

# Key columns that shouldn't have duplicates
KEY_COLUMNS = {
    "sku", "item number", "item_number", "itemnumber", "item#", "item no",
    "part number", "part_number", "partnumber", "part#", "part no",
    "supplier id", "supplier_id", "supplierid", "vendor id", "vendor_id",
    "customer id", "customer_id", "customerid"
}

# Error values in formulas
FORMULA_ERRORS = ["#REF!", "#DIV/0!", "#N/A", "#VALUE!", "#NAME?", "#NULL!", "#NUM!"]


def scan_hidden_sheets(wb: Workbook) -> list[Finding]:
    """Detect hidden sheets in the workbook."""
    findings = []
    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        if sheet.sheet_state == "hidden" or sheet.sheet_state == "veryHidden":
            findings.append(Finding(
                severity="Medium",
                category="Hidden Data",
                issue="Hidden sheet detected",
                sheet_location=f"Sheet: {sheet_name}",
                business_risk="Hidden sheets may contain outdated data, unauthorized changes, or formulas that feed visible sheets without transparency.",
                recommended_fix=f"Review the hidden sheet '{sheet_name}' and either unhide it for transparency or delete if no longer needed."
            ))
    return findings


def scan_hidden_rows(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect hidden rows in a worksheet."""
    findings = []
    hidden_ranges = []
    start_row = None
    
    for row_idx in range(1, ws.max_row + 1):
        row_dim = ws.row_dimensions.get(row_idx)
        is_hidden = row_dim and row_dim.hidden
        
        if is_hidden and start_row is None:
            start_row = row_idx
        elif not is_hidden and start_row is not None:
            hidden_ranges.append((start_row, row_idx - 1))
            start_row = None
    
    if start_row is not None:
        hidden_ranges.append((start_row, ws.max_row))
    
    for start, end in hidden_ranges:
        range_str = f"Row {start}" if start == end else f"Rows {start}-{end}"
        findings.append(Finding(
            severity="Medium",
            category="Hidden Data",
            issue="Hidden rows detected",
            sheet_location=f"{sheet_name}, {range_str}",
            business_risk="Hidden rows may contain excluded inventory, skipped suppliers, or outdated data that affects totals and lookups.",
            recommended_fix="Review hidden rows and either include them in analysis or delete if obsolete."
        ))
    
    return findings


def scan_hidden_columns(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect hidden columns in a worksheet."""
    findings = []
    hidden_cols = []
    
    for col_letter, col_dim in ws.column_dimensions.items():
        if col_dim.hidden:
            hidden_cols.append(col_letter)
    
    if hidden_cols:
        cols_str = ", ".join(sorted(hidden_cols)[:10])
        if len(hidden_cols) > 10:
            cols_str += f" (+{len(hidden_cols) - 10} more)"
        findings.append(Finding(
            severity="Medium",
            category="Hidden Data",
            issue="Hidden columns detected",
            sheet_location=f"{sheet_name}, Columns {cols_str}",
            business_risk="Hidden columns may contain critical data fields or intermediate calculations that affect visible results.",
            recommended_fix="Review hidden columns and unhide any that contain active data or formulas."
        ))
    
    return findings


def scan_merged_cells(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect merged cells in a worksheet."""
    findings = []
    
    if ws.merged_cells.ranges:
        merge_count = len(ws.merged_cells.ranges)
        sample_ranges = [str(r) for r in list(ws.merged_cells.ranges)[:5]]
        sample_str = ", ".join(sample_ranges)
        if merge_count > 5:
            sample_str += f" (+{merge_count - 5} more)"
        
        severity = "High" if merge_count > 20 else "Medium" if merge_count > 5 else "Low"
        
        findings.append(Finding(
            severity=severity,
            category="Structural Risk",
            issue=f"{merge_count} merged cell regions detected",
            sheet_location=f"{sheet_name}: {sample_str}",
            business_risk="Merged cells break filtering, sorting, and pivot tables. They cause errors when copying data or using VLOOKUP/INDEX-MATCH.",
            recommended_fix="Unmerge cells and use 'Center Across Selection' formatting or fill values down for each row."
        ))
    
    return findings


def scan_external_links(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect formulas with external workbook references."""
    findings = []
    external_refs = []
    
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
                formula = cell.value
                # External links contain [filename.xlsx] pattern
                if re.search(r'\[[^\]]+\.xlsx?\]', formula, re.IGNORECASE):
                    external_refs.append(f"{cell.coordinate}")
    
    if external_refs:
        sample = ", ".join(external_refs[:5])
        if len(external_refs) > 5:
            sample += f" (+{len(external_refs) - 5} more)"
        
        findings.append(Finding(
            severity="High",
            category="Data Integrity Risk",
            issue=f"{len(external_refs)} external workbook links detected",
            sheet_location=f"{sheet_name}, Cells: {sample}",
            business_risk="External links break when source files move, rename, or update. This causes #REF! errors and stale data in supply chain calculations.",
            recommended_fix="Replace external links with a data import process or consolidate data into a single workbook."
        ))
    
    return findings


def scan_formula_errors(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect cells with formula error values."""
    findings = []
    errors_found: dict[str, list[str]] = {}
    
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            cell_value = str(cell.value) if cell.value else ""
            for error in FORMULA_ERRORS:
                if error in cell_value:
                    if error not in errors_found:
                        errors_found[error] = []
                    errors_found[error].append(cell.coordinate)
    
    for error, cells in errors_found.items():
        sample = ", ".join(cells[:5])
        if len(cells) > 5:
            sample += f" (+{len(cells) - 5} more)"
        
        findings.append(Finding(
            severity="High",
            category="Formula Error",
            issue=f"{len(cells)} cells with {error} errors",
            sheet_location=f"{sheet_name}, Cells: {sample}",
            business_risk=f"{error} errors indicate broken references or invalid calculations that may corrupt inventory counts, costs, or supplier data.",
            recommended_fix=f"Fix or remove formulas causing {error} errors. Check for deleted rows, renamed sheets, or division by zero."
        ))
    
    return findings


def scan_vlookup_formulas(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect VLOOKUP formulas and check for approximate match risk."""
    findings = []
    vlookup_cells = []
    approx_match_cells = []
    
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if cell.value and isinstance(cell.value, str):
                formula = cell.value.upper()
                if "VLOOKUP(" in formula:
                    vlookup_cells.append(cell.coordinate)
                    # Check for approximate match (missing 4th argument or FALSE/0)
                    # VLOOKUP(value, range, col, [match_type])
                    # If 4th arg is missing or TRUE/1, it's approximate match
                    vlookup_match = re.search(r'VLOOKUP\s*\([^)]+\)', formula)
                    if vlookup_match:
                        args = vlookup_match.group().count(',')
                        if args < 3:  # Missing 4th argument = approximate match
                            approx_match_cells.append(cell.coordinate)
                        elif args >= 3:
                            # Check if 4th arg is TRUE or 1
                            if re.search(r',\s*(TRUE|1)\s*\)', formula):
                                approx_match_cells.append(cell.coordinate)
    
    if vlookup_cells:
        sample = ", ".join(vlookup_cells[:5])
        if len(vlookup_cells) > 5:
            sample += f" (+{len(vlookup_cells) - 5} more)"
        
        findings.append(Finding(
            severity="Medium",
            category="Lookup Risk",
            issue=f"{len(vlookup_cells)} VLOOKUP formulas detected",
            sheet_location=f"{sheet_name}, Cells: {sample}",
            business_risk="VLOOKUP is fragile - inserting columns breaks it. Consider INDEX-MATCH or XLOOKUP for more robust lookups.",
            recommended_fix="Replace VLOOKUP with INDEX-MATCH or XLOOKUP to prevent column insertion errors."
        ))
    
    if approx_match_cells:
        sample = ", ".join(approx_match_cells[:5])
        if len(approx_match_cells) > 5:
            sample += f" (+{len(approx_match_cells) - 5} more)"
        
        findings.append(Finding(
            severity="High",
            category="Lookup Risk",
            issue=f"{len(approx_match_cells)} VLOOKUPs with approximate match risk",
            sheet_location=f"{sheet_name}, Cells: {sample}",
            business_risk="VLOOKUP with approximate match (or missing FALSE) returns wrong values for unsorted data, causing incorrect pricing, inventory, or supplier lookups.",
            recommended_fix="Add FALSE or 0 as the 4th VLOOKUP argument to enforce exact match."
        ))
    
    return findings


def scan_hardcoded_constants(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect formulas with hardcoded numeric constants."""
    findings = []
    hardcoded_cells = []
    
    # Pattern: formula containing numbers that aren't cell refs, row/col numbers
    # Looking for patterns like =A1*1.15 or =B2+100
    number_in_formula = re.compile(r'[+\-*/]\s*(\d+\.?\d*)|(\d+\.?\d*)\s*[+\-*/]')
    
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
                formula = cell.value
                # Skip simple formulas like =A1 or =SUM(A1:A10)
                if number_in_formula.search(formula):
                    # Ignore common acceptable constants like /100 for percentages
                    cleaned = re.sub(r'/100(?!\d)|/1000(?!\d)|\*100(?!\d)', '', formula)
                    if number_in_formula.search(cleaned):
                        hardcoded_cells.append(cell.coordinate)
    
    if hardcoded_cells:
        sample = ", ".join(hardcoded_cells[:5])
        if len(hardcoded_cells) > 5:
            sample += f" (+{len(hardcoded_cells) - 5} more)"
        
        severity = "High" if len(hardcoded_cells) > 20 else "Medium"
        
        findings.append(Finding(
            severity=severity,
            category="Formula Risk",
            issue=f"{len(hardcoded_cells)} formulas with hardcoded constants",
            sheet_location=f"{sheet_name}, Cells: {sample}",
            business_risk="Hardcoded numbers in formulas (like markup rates, lead times, or costs) are easy to miss when updating and cause calculation errors.",
            recommended_fix="Move constants to named cells or a parameters table, then reference those cells in formulas."
        ))
    
    return findings


def scan_inconsistent_formulas(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect inconsistent formulas within columns."""
    findings = []
    
    # Get header row (assume row 1)
    headers = {}
    for cell in ws[1]:
        if cell.value:
            headers[cell.column] = str(cell.value)
    
    # Analyze each column for formula consistency
    for col_idx in range(1, ws.max_column + 1):
        formulas = {}
        col_letter = ws.cell(1, col_idx).column_letter
        
        for row_idx in range(2, min(ws.max_row + 1, 1000)):  # Limit scan for performance
            cell = ws.cell(row_idx, col_idx)
            if isinstance(cell, MergedCell):
                continue
            if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
                # Normalize formula by removing row numbers for pattern matching
                normalized = re.sub(r'(\$?[A-Z]+)\$?\d+', r'\1#', cell.value.upper())
                if normalized not in formulas:
                    formulas[normalized] = []
                formulas[normalized].append(cell.coordinate)
        
        # If multiple formula patterns exist in same column, flag it
        if len(formulas) > 1:
            total_formula_cells = sum(len(cells) for cells in formulas.values())
            if total_formula_cells > 5:  # Only flag if significant
                col_name = headers.get(col_idx, col_letter)
                findings.append(Finding(
                    severity="High",
                    category="Formula Risk",
                    issue=f"Inconsistent formulas in column {col_name}",
                    sheet_location=f"{sheet_name}, Column {col_letter}",
                    business_risk="Mixed formula patterns in a column indicate copy-paste errors or manual overrides that can corrupt calculations.",
                    recommended_fix=f"Review column {col_letter} and standardize all formulas to use the same pattern."
                ))
    
    return findings


def scan_blank_important_cells(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect blank cells in important columns."""
    findings = []
    
    # Get headers and identify important columns
    headers = {}
    important_col_indices = []
    
    for cell in ws[1]:
        if cell.value:
            header_lower = str(cell.value).lower().strip()
            headers[cell.column] = str(cell.value)
            if any(imp in header_lower for imp in IMPORTANT_COLUMNS):
                important_col_indices.append((cell.column, str(cell.value)))
    
    # Check for blanks in important columns
    for col_idx, col_name in important_col_indices:
        blank_rows = []
        for row_idx in range(2, min(ws.max_row + 1, 1000)):
            cell = ws.cell(row_idx, col_idx)
            if cell.value is None or str(cell.value).strip() == "":
                blank_rows.append(row_idx)
        
        if blank_rows:
            sample = ", ".join(str(r) for r in blank_rows[:5])
            if len(blank_rows) > 5:
                sample += f" (+{len(blank_rows) - 5} more)"
            
            # Determine category based on column name
            col_lower = col_name.lower()
            if any(x in col_lower for x in ["supplier", "vendor"]):
                category = "Supplier Risk"
            elif any(x in col_lower for x in ["inventory", "stock", "quantity", "qty", "qoh"]):
                category = "Inventory Risk"
            elif any(x in col_lower for x in ["price", "cost"]):
                category = "Financial Risk"
            elif any(x in col_lower for x in ["lead time", "leadtime"]):
                category = "Planning Risk"
            else:
                category = "Data Integrity Risk"
            
            severity = "High" if len(blank_rows) > 10 else "Medium"
            
            findings.append(Finding(
                severity=severity,
                category=category,
                issue=f"{len(blank_rows)} blank cells in '{col_name}' column",
                sheet_location=f"{sheet_name}, Column {ws.cell(1, col_idx).column_letter}, Rows: {sample}",
                business_risk=f"Missing {col_name} values can cause failed lookups, incorrect calculations, and gaps in supply chain visibility.",
                recommended_fix=f"Fill in missing {col_name} values or mark rows as inactive if data is unavailable."
            ))
    
    return findings


def scan_duplicate_keys(ws: Worksheet, sheet_name: str) -> list[Finding]:
    """Detect duplicate values in key columns."""
    findings = []
    
    # Get headers and identify key columns
    key_col_indices = []
    
    for cell in ws[1]:
        if cell.value:
            header_lower = str(cell.value).lower().strip()
            if any(key in header_lower for key in KEY_COLUMNS):
                key_col_indices.append((cell.column, str(cell.value)))
    
    # Check for duplicates in key columns
    for col_idx, col_name in key_col_indices:
        values = {}
        for row_idx in range(2, min(ws.max_row + 1, 5000)):
            cell = ws.cell(row_idx, col_idx)
            if cell.value is not None and str(cell.value).strip():
                val = str(cell.value).strip()
                if val not in values:
                    values[val] = []
                values[val].append(row_idx)
        
        duplicates = {k: v for k, v in values.items() if len(v) > 1}
        
        if duplicates:
            dup_count = sum(len(rows) - 1 for rows in duplicates.values())
            sample_dups = list(duplicates.keys())[:3]
            sample_str = ", ".join(f"'{d}'" for d in sample_dups)
            if len(duplicates) > 3:
                sample_str += f" (+{len(duplicates) - 3} more)"
            
            # Determine category
            col_lower = col_name.lower()
            if any(x in col_lower for x in ["supplier", "vendor"]):
                category = "Supplier Risk"
            elif any(x in col_lower for x in ["customer"]):
                category = "Process Control Risk"
            else:
                category = "Lookup Risk"
            
            findings.append(Finding(
                severity="High",
                category=category,
                issue=f"Duplicate {col_name} values detected",
                sheet_location=f"{sheet_name}, Column {ws.cell(1, col_idx).column_letter}",
                business_risk=f"Duplicate {col_name} values cause VLOOKUP and INDEX-MATCH to return wrong records, leading to incorrect inventory, pricing, or supplier data.",
                recommended_fix=f"Remove duplicate {col_name} entries or create a composite key (e.g., {col_name} + Location) for unique identification."
            ))
    
    return findings


def scan_workbook(wb: Workbook) -> list[Finding]:
    """Run all scanners on a workbook and return consolidated findings."""
    findings = []
    
    # Workbook-level scans
    findings.extend(scan_hidden_sheets(wb))
    
    # Sheet-level scans
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.sheet_state != "visible":
            continue  # Skip hidden sheets for detailed scanning
        
        findings.extend(scan_hidden_rows(ws, sheet_name))
        findings.extend(scan_hidden_columns(ws, sheet_name))
        findings.extend(scan_merged_cells(ws, sheet_name))
        findings.extend(scan_external_links(ws, sheet_name))
        findings.extend(scan_formula_errors(ws, sheet_name))
        findings.extend(scan_vlookup_formulas(ws, sheet_name))
        findings.extend(scan_hardcoded_constants(ws, sheet_name))
        findings.extend(scan_inconsistent_formulas(ws, sheet_name))
        findings.extend(scan_blank_important_cells(ws, sheet_name))
        findings.extend(scan_duplicate_keys(ws, sheet_name))
    
    return findings
