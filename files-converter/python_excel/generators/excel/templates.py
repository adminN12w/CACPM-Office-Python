from copy import copy
from openpyxl.styles import PatternFill
from openpyxl.cell.cell import MergedCell 

def copy_row(ws, src_row, tgt_row):
    """Copy a row's values and styles efficiently by precomputing the source row's styles."""
    ws.row_dimensions[tgt_row].height = ws.row_dimensions[src_row].height
    max_col = ws.max_column
    cell = ws.cell

    # Precompute style map for the source row (do heavy copies once)
    style_map = [None] * (max_col + 1)
    for col in range(1, max_col + 1):
        s = cell(row=src_row, column=col)
        if s.has_style:
            style_map[col] = (
                copy(s.font),
                copy(s.border),
                copy(s.fill),
                copy(s.alignment),
                s.number_format,
                copy(s.protection)
            )

    # Apply values and precomputed styles to the target row
    for col in range(1, max_col + 1):
        ssrc = cell(row=src_row, column=col)
        stgt = cell(row=tgt_row, column=col)

        # Prevent writing into read-only merged cells
        if not isinstance(stgt, MergedCell):
            stgt.value = ssrc.value

        sm = style_map[col]
        if sm:
            stgt.font = sm[0]
            stgt.border = sm[1]
            stgt.fill = sm[2]
            stgt.alignment = sm[3]
            stgt.number_format = sm[4]
            stgt.protection = sm[5]


from .sheets.report_helpers import unmerge_range

def copy_merged_cells(ws, src_start, src_end, offset):
    """
    Copies merged cell structures and clears ghost values 
    in the target range to ensure a clean merge. Optimized to unmerge
    conflicting ranges in a single pass and reduce repeated ws.cell lookups.
    """
    merged_ranges = list(ws.merged_cells.ranges)
    cell = ws.cell

    for merged in merged_ranges:
        # If the merge is within our template rows
        if src_start <= merged.min_row <= src_end:
            new_min_row = merged.min_row + offset
            new_max_row = merged.max_row + offset

            # Unmerge any conflicting ranges in the target block once
            unmerge_range(ws, new_min_row, new_max_row)

            # 1. CLEAR GHOST VALUES
            for r in range(new_min_row, new_max_row + 1):
                for c in range(merged.min_col, merged.max_col + 1):
                    cell(row=r, column=c).value = None

            # 2. APPLY MERGE
            ws.merge_cells(
                start_row=new_min_row, 
                start_column=merged.min_col,
                end_row=new_max_row, 
                end_column=merged.max_col
            )

def copy_cell_style(source_cell, target_cell):
    """Copies all styling from one cell to another with minimal copies."""
    if not source_cell.has_style:
        return

    # Copy heavy objects once and assign
    f = copy(source_cell.font)
    b = copy(source_cell.border)
    fl = copy(source_cell.fill)
    a = copy(source_cell.alignment)

    target_cell.font = f
    target_cell.border = b
    target_cell.fill = fl
    target_cell.alignment = a

    # number_format is typically a simple string; assignment is sufficient
    target_cell.number_format = source_cell.number_format