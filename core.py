"""Excel Report Comparator - core logic (no GUI code).

Compares two workbooks sheet by sheet (pandas), then writes a formatted
result workbook with conditional formatting (openpyxl).

How rows are matched
--------------------
* If you give a KEY column (e.g. "Account"), rows with the same key are compared.
  Rows only in file B are "added", rows only in file A are "deleted".
* With no key, rows are matched by position (row 2 with row 2, and so on).
"""
import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional

import numpy as np
import pandas as pd

log = logging.getLogger(__name__)

TOLERANCE = 1e-9  # numeric differences smaller than this count as "unchanged"
ARROW = " -> "    # used in the grid for changed text: "old -> new"

# Status names used in the Changes table
INCREASE, DECREASE, TEXT, NEW_VALUE, REMOVED_VALUE, UNCHANGED = (
    "Increase", "Decrease", "Text changed", "Value added", "Value removed", "Unchanged")


class ComparatorError(Exception):
    """Raised for problems the user should be told about."""


@dataclass
class SheetComparison:
    name: str
    key: Optional[str]                  # key column actually used (None = row position)
    rows_a: int = 0
    rows_b: int = 0
    added: pd.DataFrame = field(default_factory=pd.DataFrame)      # rows only in B
    deleted: pd.DataFrame = field(default_factory=pd.DataFrame)    # rows only in A
    changes: pd.DataFrame = field(default_factory=pd.DataFrame)    # one line per changed cell
    missing: pd.DataFrame = field(default_factory=pd.DataFrame)    # empty cells
    grid: pd.DataFrame = field(default_factory=pd.DataFrame)       # diff grid for the output file
    cols_only_a: List[str] = field(default_factory=list)
    cols_only_b: List[str] = field(default_factory=list)
    notes: List[str] = field(default_factory=list)
    net_numeric_change: float = 0.0


@dataclass
class ComparisonResult:
    file_a: str
    file_b: str
    sheets: List[SheetComparison]
    only_in_a: List[str]
    only_in_b: List[str]

    def summary(self) -> pd.DataFrame:
        """One row per compared sheet plus a TOTAL row."""
        rows = []
        for s in self.sheets:
            ch = s.changes
            rows.append({
                "Sheet": s.name,
                "Key column": s.key or "(row position)",
                "Rows in A": s.rows_a,
                "Rows in B": s.rows_b,
                "Added rows": len(s.added),
                "Deleted rows": len(s.deleted),
                "Changed cells": len(ch),
                "Increases": int((ch["Status"] == INCREASE).sum()) if len(ch) else 0,
                "Decreases": int((ch["Status"] == DECREASE).sum()) if len(ch) else 0,
                "Text changes": int((ch["Status"] == TEXT).sum()) if len(ch) else 0,
                "Missing values": len(s.missing),
                "Net numeric change": round(s.net_numeric_change, 4),
            })
        df = pd.DataFrame(rows)
        if not df.empty:
            total = {"Sheet": "TOTAL", "Key column": ""}
            for col in df.columns[2:]:
                total[col] = df[col].sum()
            df.loc[len(df)] = total
        return df

    def notes(self) -> List[str]:
        out = [f"Sheet only in file A (not compared): {n}" for n in self.only_in_a]
        out += [f"Sheet only in file B (not compared): {n}" for n in self.only_in_b]
        for s in self.sheets:
            out += [f"[{s.name}] {n}" for n in s.notes]
            if s.cols_only_a:
                out.append(f"[{s.name}] Columns only in A: {', '.join(s.cols_only_a)}")
            if s.cols_only_b:
                out.append(f"[{s.name}] Columns only in B: {', '.join(s.cols_only_b)}")
        return out

    def combined(self, attr: str) -> pd.DataFrame:
        """Stack one table (changes / added / deleted / missing) from every sheet."""
        parts = []
        for s in self.sheets:
            df = getattr(s, attr)
            if len(df):
                parts.append(df.assign(Sheet=s.name))
        if not parts:
            return pd.DataFrame()
        out = pd.concat(parts, ignore_index=True)
        return out[["Sheet"] + [c for c in out.columns if c != "Sheet"]]


# Loading
def load_workbook_sheets(path) -> Dict[str, pd.DataFrame]:
    """Read every worksheet into a DataFrame. Column names become text."""
    try:
        sheets = pd.read_excel(path, sheet_name=None, engine="openpyxl")
    except Exception as exc:
        log.exception("Cannot read %s", path)
        raise ComparatorError(f"Could not read '{Path(path).name}': {exc}") from exc
    for df in sheets.values():
        df.columns = [str(c).strip() for c in df.columns]
    return sheets


def common_columns(path_a, path_b) -> List[str]:
    """Columns present in the first matching sheet pair - used to offer key choices."""
    a, b = load_workbook_sheets(path_a), load_workbook_sheets(path_b)
    lower_b = {n.lower(): n for n in b}
    for name, df in a.items():
        if name.lower() in lower_b:
            return [c for c in df.columns if c in b[lower_b[name.lower()]].columns]
    return []


# Cell-level comparison helpers
def is_missing(v) -> bool:
    if v is None:
        return True
    if isinstance(v, str):
        return not v.strip()
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def is_number(v) -> bool:
    return isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, (bool, np.bool_))


def compare_values(old, new):
    """Return (status, absolute_diff, percent_diff) for one cell."""
    old_missing, new_missing = is_missing(old), is_missing(new)
    if old_missing and new_missing:
        return UNCHANGED, None, None
    if old_missing:
        return NEW_VALUE, None, None
    if new_missing:
        return REMOVED_VALUE, None, None
    if is_number(old) and is_number(new):
        diff = float(new) - float(old)
        if abs(diff) <= TOLERANCE:
            return UNCHANGED, 0.0, 0.0
        pct = diff / abs(float(old)) * 100 if old != 0 else None  # % is undefined when old is 0
        return (INCREASE if diff > 0 else DECREASE), diff, pct
    return (UNCHANGED if str(old).strip() == str(new).strip() else TEXT), None, None


def _prepare(df: pd.DataFrame, key: Optional[str]) -> pd.DataFrame:
    """Add a unique '_id' used to match rows between the two files."""
    df = df.reset_index(drop=True).copy()
    if key:
        base = df[key].map(lambda v: "(blank)" if is_missing(v) else str(v).strip())
        occurrence = base.groupby(base).cumcount()  # handles duplicate keys: A, A (#2) ...
        df["_id"] = [b if o == 0 else f"{b} (#{o + 1})" for b, o in zip(base, occurrence)]
    else:
        df["_id"] = [f"Row {i + 2}" for i in range(len(df))]  # +2 = Excel row number (header is row 1)
    return df


def compare_sheet(name: str, a: pd.DataFrame, b: pd.DataFrame, key: Optional[str] = None) -> SheetComparison:
    """Compare one pair of worksheets."""
    res = SheetComparison(name=name, key=None, rows_a=len(a), rows_b=len(b))
    if key and (key not in a.columns or key not in b.columns):
        res.notes.append(f"Key column '{key}' not found in both files - rows matched by position instead.")
        key = None
    res.key = key
    res.cols_only_a = [c for c in a.columns if c not in b.columns]
    res.cols_only_b = [c for c in b.columns if c not in a.columns]
    cols = [c for c in a.columns if c in b.columns and c != key]

    pa, pb = _prepare(a, key), _prepare(b, key)
    ids_a, ids_b = set(pa["_id"]), set(pb["_id"])
    shown = ([key] if key else []) + cols
    res.deleted = pa[~pa["_id"].isin(ids_b)][[c for c in a.columns]].reset_index(drop=True)
    res.added = pb[~pb["_id"].isin(ids_a)][[c for c in b.columns]].reset_index(drop=True)
    if not key:
        res.deleted.insert(0, "Row", [f"Row {i + 2}" for i in pa.index[~pa["_id"].isin(ids_b)]])
        res.added.insert(0, "Row", [f"Row {i + 2}" for i in pb.index[~pb["_id"].isin(ids_a)]])

    rows_a = pa.set_index("_id")[cols].to_dict("index")
    rows_b = pb.set_index("_id")[cols].to_dict("index")
    change_rows, missing_rows, grid_rows = [], [], []
    for row_id in pa["_id"]:
        if row_id not in rows_b:
            continue
        grid = {"Key" if not key else key: row_id}
        for col in cols:
            old, new = rows_a[row_id][col], rows_b[row_id][col]
            status, diff, pct = compare_values(old, new)
            # missing values report
            if is_missing(old) or is_missing(new):
                where = "Both files" if is_missing(old) and is_missing(new) else ("File A" if is_missing(old) else "File B")
                missing_rows.append({"Key": row_id, "Column": col, "Missing in": where})
            # changes report
            if status != UNCHANGED:
                change_rows.append({
                    "Key": row_id, "Column": col,
                    "Old value": None if is_missing(old) else old,
                    "New value": None if is_missing(new) else new,
                    "Absolute difference": diff, "% difference": pct, "Status": status})
                if diff:
                    res.net_numeric_change += diff
            # grid cell: number difference, or text "old -> new"
            if diff is not None:
                grid[col] = diff
            elif status == UNCHANGED:
                grid[col] = None if is_missing(new) else (new if not is_number(new) else 0.0)
            else:
                grid[col] = f"{'' if is_missing(old) else old}{ARROW}{'' if is_missing(new) else new}"
        grid_rows.append(grid)

    res.changes = pd.DataFrame(change_rows, columns=[
        "Key", "Column", "Old value", "New value", "Absolute difference", "% difference", "Status"])
    res.missing = pd.DataFrame(missing_rows, columns=["Key", "Column", "Missing in"])
    res.grid = pd.DataFrame(grid_rows, columns=(["Key"] if not key else [key]) + cols)
    log.info("Sheet %s: %d changes, %d added, %d deleted", name, len(res.changes), len(res.added), len(res.deleted))
    return res


def compare_workbooks(path_a, path_b, key: Optional[str] = None) -> ComparisonResult:
    """Compare every worksheet that exists (by name, ignoring case) in both files."""
    if not path_a or not path_b:
        raise ComparatorError("Please select both Excel files.")
    sheets_a, sheets_b = load_workbook_sheets(path_a), load_workbook_sheets(path_b)
    lower_b = {n.lower(): n for n in sheets_b}
    matched, only_a = [], []
    for name in sheets_a:
        if name.lower() in lower_b:
            matched.append((name, lower_b[name.lower()]))
        else:
            only_a.append(name)
    matched_b = {mb for _, mb in matched}
    only_b = [n for n in sheets_b if n not in matched_b]
    if not matched:
        raise ComparatorError("The two files have no worksheets with the same name, so there is nothing to compare.")
    results = [compare_sheet(na, sheets_a[na], sheets_b[nb], key) for na, nb in matched]
    return ComparisonResult(str(path_a), str(path_b), results, only_a, only_b)


# Export with conditional formatting
def export_results(result: ComparisonResult, output_path) -> Path:
    """Write a formatted workbook: Summary, Changes, Added/Deleted rows, Missing values, Diff grids."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    output_path = Path(output_path)
    if output_path.suffix.lower() != ".xlsx":
        output_path = output_path.with_suffix(".xlsx")

    green = dict(fill=PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE"), font=Font(color="006100"))
    red = dict(fill=PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE"), font=Font(color="9C0006"))
    grey = dict(fill=PatternFill("solid", bgColor="EDEDED", fgColor="EDEDED"), font=Font(color="7F7F7F"))
    amber = dict(fill=PatternFill("solid", bgColor="FFEB9C", fgColor="FFEB9C"), font=Font(color="9C5700"))

    def style_header(ws):
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F3A5F")
        ws.freeze_panes = "A2"
        for col in ws.columns:
            longest = max((len(str(c.value)) for c in col if c.value is not None), default=8)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(longest + 3, 50)

    def colour_numbers(ws, first_col: int, last_col: int, last_row: int):
        """Green >0, red <0, grey =0 (numbers only - text is left alone)."""
        if last_row < 2 or last_col < first_col:
            return
        rng = f"{get_column_letter(first_col)}2:{get_column_letter(last_col)}{last_row}"
        tl = f"{get_column_letter(first_col)}2"
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({tl}),{tl}>0)"], **green))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({tl}),{tl}<0)"], **red))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({tl}),{tl}=0)"], **grey))

    summary = result.summary()
    changes = result.combined("changes")
    added, deleted, missing = result.combined("added"), result.combined("deleted"), result.combined("missing")
    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            summary.to_excel(writer, sheet_name="Summary", index=False)
            ws = writer.sheets["Summary"]
            style_header(ws)
            notes = ["Files compared:", f"  A: {result.file_a}", f"  B: {result.file_b}", ""] + result.notes()
            for i, line in enumerate(notes):
                ws.cell(row=len(summary) + 3 + i, column=1, value=line)
            # In the summary, net change and increases/decreases are coloured too
            if len(summary):
                for col_name, rule in (("Increases", green), ("Decreases", red)):
                    idx = list(summary.columns).index(col_name) + 1
                    letter = get_column_letter(idx)
                    ws.conditional_formatting.add(f"{letter}2:{letter}{len(summary) + 1}",
                                                  FormulaRule(formula=[f"{letter}2>0"], **rule))
                net = list(summary.columns).index("Net numeric change") + 1
                colour_numbers(ws, net, net, len(summary) + 1)

            tables = [("Changes", changes), ("Added rows", added), ("Deleted rows", deleted), ("Missing values", missing)]
            for sheet_name, df in tables:
                (df if len(df) else pd.DataFrame({"Result": ["Nothing to report"]})).to_excel(
                    writer, sheet_name=sheet_name, index=False)
                style_header(writer.sheets[sheet_name])
            ws = writer.sheets["Changes"]
            if len(changes):
                cols = list(changes.columns)
                d, p, st = (cols.index(c) + 1 for c in ("Absolute difference", "% difference", "Status"))
                colour_numbers(ws, d, p, len(changes) + 1)
                letter = get_column_letter(st)
                rng = f"{letter}2:{letter}{len(changes) + 1}"
                for text, rule in ((INCREASE, green), (DECREASE, red), (TEXT, amber), (NEW_VALUE, amber), (REMOVED_VALUE, amber)):
                    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{letter}2="{text}"'], **rule))
                for col in (d, p):
                    for cell in ws.iter_cols(min_col=col, max_col=col, min_row=2, max_row=len(changes) + 1):
                        for c in cell:
                            c.number_format = "#,##0.00" if col == d else '0.0"%"'

            used = set(writer.book.sheetnames)
            for s in result.sheets:
                title = f"Diff {s.name}"[:31]
                base, n = title, 2
                while title in used:
                    title = f"{base[:28]}_{n}"
                    n += 1
                used.add(title)
                (s.grid if len(s.grid) else pd.DataFrame({"Result": ["No matching rows"]})).to_excel(
                    writer, sheet_name=title, index=False)
                ws = writer.sheets[title]
                style_header(ws)
                if len(s.grid):
                    colour_numbers(ws, 2, len(s.grid.columns), len(s.grid) + 1)
                    rng = f"B2:{get_column_letter(len(s.grid.columns))}{len(s.grid) + 1}"
                    ws.conditional_formatting.add(
                        rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("{ARROW}",B2))'], **amber))
                    for row in ws.iter_rows(min_row=2, min_col=2):
                        for c in row:
                            if isinstance(c.value, float):
                                c.number_format = "#,##0.00"
    except ComparatorError:
        raise
    except Exception as exc:
        log.exception("Cannot write %s", output_path)
        raise ComparatorError(f"Could not write the result file (is it open in Excel?): {exc}") from exc
    log.info("Wrote %s", output_path)
    return output_path
