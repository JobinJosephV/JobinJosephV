"""
DataStage XML Parser
─────────────────────
Reads DataStage XML export files (<DSExport> root) from a folder and
outputs an Excel file (.xlsx) with merged cells for readability.

View Name and View Column are extracted from the SQL query text itself.
"""

import csv
import re
import glob
import html
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Optional


# ── Configuration ─────────────────────────────────────────────────────────────
INPUT_FOLDER  = "./datastage_jobs"
OUTPUT_XLSX   = "./datastage_output.xlsx"
OUTPUT_CSV    = "./datastage_output.csv"       # also produce CSV as backup
DIAG_LOG      = "./datastage_diagnostic.log"   # diagnostic log

REQUIRED_STRINGS = ["OracleConnectorPX", "ORA_IODS_SCHEMA"]

CSV_HEADERS = [
    "Job/Sequence Name",
    "Stage Name",
    "SQL Query",
    "View Name",
    "View Column",
]
# ──────────────────────────────────────────────────────────────────────────────

diag_lines: list[str] = []   # collects diagnostic output

def diag(msg: str):
    print(msg)
    diag_lines.append(msg)


# ═════════════════════════════════════════════════════════════════════════════
#  XML navigation helpers
# ═════════════════════════════════════════════════════════════════════════════

def _strip_ns(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def get_property(record_el: ET.Element, prop_name: str) -> str:
    for prop in record_el:
        if _strip_ns(prop.tag) == "Property" and prop.get("Name") == prop_name:
            return (prop.text or "").strip()
    return ""


def get_subrecord_value(record_el: ET.Element, sr_prop_name: str) -> str:
    for collection in record_el.iter():
        if _strip_ns(collection.tag) != "Collection":
            continue
        for sub in collection:
            if _strip_ns(sub.tag) != "SubRecord":
                continue
            name_val = ""
            value_val = ""
            for prop in sub:
                if _strip_ns(prop.tag) != "Property":
                    continue
                pname = prop.get("Name", "")
                ptext = (prop.text or "").strip()
                if pname == "Name":
                    name_val = ptext
                elif pname == "Value":
                    value_val = ptext
            if name_val == sr_prop_name:
                return value_val
    return ""


def get_stage_identifier_for_link(link_rec: ET.Element) -> str:
    partner = get_property(link_rec, "Partner")
    if partner:
        return partner
    rec_id = link_rec.get("Identifier", "")
    m = re.match(r"^(.+?)P\d+$", rec_id)
    return m.group(1) if m else ""


# ═════════════════════════════════════════════════════════════════════════════
#  Extract SQL from the XMLProperties embedded XML string
# ═════════════════════════════════════════════════════════════════════════════

def _fully_unescape(text: str) -> str:
    prev = None
    current = text
    for _ in range(5):
        prev = current
        current = html.unescape(current)
        if current == prev:
            break
    return current


def _get_full_text(el: ET.Element) -> str:
    """Get ALL text from an element including text in children (itertext).
    This handles cases where el.text only has partial content."""
    return "".join(el.itertext()).strip()


def extract_sql_from_xmlprops(xml_props_str: str) -> str:
    """Extract the SQL query from the XMLProperties embedded XML string."""
    if not xml_props_str:
        return ""

    raw  = xml_props_str.strip()
    text = _fully_unescape(raw)

    sql = ""

    # Strategy 1: XML parse — use itertext() to get ALL text from elements
    try:
        clean = re.sub(r"<\?xml[^?]*\?>", "", text).strip()
        if not clean.startswith("<"):
            clean = f"<root>{clean}</root>"
        inner_root = ET.fromstring(clean)

        for el in inner_root.iter():
            tag_lower = _strip_ns(el.tag).lower()

            if tag_lower in ("selectstatement", "userquery", "query", "insertstatement"):
                # Use itertext to get ALL text, not just el.text
                full_text = _get_full_text(el)
                # Also try el.text directly
                el_text = (el.text or "").strip()

                # Pick whichever is longer (more complete)
                candidate = full_text if len(full_text) >= len(el_text) else el_text

                # Strip leftover CDATA markers
                candidate = re.sub(r"<!\[CDATA\[", "", candidate)
                candidate = re.sub(r"\]\]>", "", candidate)
                candidate = candidate.strip()

                if candidate and len(candidate) > len(sql):
                    sql = candidate
    except ET.ParseError:
        pass

    if sql:
        return sql

    # Strategy 2: regex — try many patterns on both unescaped and raw text
    for source in (text, raw):
        for pattern in [
            r"<SelectStatement[^>]*>\s*(?:<!\[CDATA\[)?(.*?)(?:\]\]>)?\s*</SelectStatement>",
            r"<UserQuery[^>]*>\s*(?:<!\[CDATA\[)?(.*?)(?:\]\]>)?\s*</UserQuery>",
            r"<Query[^>]*>\s*(?:<!\[CDATA\[)?(.*?)(?:\]\]>)?\s*</Query>",
            r"<InsertStatement[^>]*>\s*(?:<!\[CDATA\[)?(.*?)(?:\]\]>)?\s*</InsertStatement>",
        ]:
            m = re.search(pattern, source, re.IGNORECASE | re.DOTALL)
            if m and m.group(1).strip():
                return m.group(1).strip()

    # Strategy 3: escaped entity form
    for tag in ("SelectStatement", "UserQuery", "Query", "InsertStatement"):
        for pattern in [
            rf"&lt;{tag}[^&]*&gt;\s*&lt;!\[CDATA\[(.*?)\]\]&gt;\s*&lt;/{tag}&gt;",
            rf"&lt;{tag}[^&]*&gt;(.*?)&lt;/{tag}&gt;",
        ]:
            m = re.search(pattern, raw, re.IGNORECASE | re.DOTALL)
            if m and m.group(1).strip():
                return _fully_unescape(m.group(1).strip())

    # Strategy 4: just find SELECT...FROM anywhere in the blob
    m = re.search(
        r"(SELECT\s+.+?\s+FROM\s+\S+.*?)(?=SELECT\s|\Z)",
        text, re.IGNORECASE | re.DOTALL,
    )
    if m:
        return m.group(1).strip()

    return ""


# ═════════════════════════════════════════════════════════════════════════════
#  Parse View Name + View Column from the SQL query text
# ═════════════════════════════════════════════════════════════════════════════

def _extract_select_columns_depth_aware(norm_sql: str) -> list[str]:
    """
    Extract column expressions between the outermost SELECT and its
    matching FROM at parenthesis depth 0.

    The old regex ``SELECT (.*?) FROM`` was non-greedy and would stop at
    the first FROM it encountered — including FROM keywords inside
    subqueries like ``(SELECT x FROM dual)`` or CASE expressions.  This
    caused the column list to be truncated, letting partial expressions
    (literals, broken CASE fragments) leak through as column names.

    This version walks the SQL character by character, tracking
    parenthesis depth, and only matches FROM when depth == 0.
    """
    m = re.search(r"\bSELECT\s+(DISTINCT\s+|ALL\s+)?", norm_sql, re.IGNORECASE)
    if not m:
        return []

    start = m.end()
    depth = 0
    i = start
    sql_upper = norm_sql.upper()
    col_block = None

    while i < len(norm_sql):
        ch = norm_sql[i]
        if ch == "(":
            depth += 1
            i += 1
        elif ch == ")":
            depth -= 1
            i += 1
        elif ch == "'":
            # Skip string literals so parentheses inside them are ignored
            end_quote = norm_sql.find("'", i + 1)
            i = end_quote + 1 if end_quote != -1 else len(norm_sql)
        elif (depth == 0
              and sql_upper[i:i + 4] == "FROM"
              and (i + 4 >= len(norm_sql)
                   or not (norm_sql[i + 4].isalnum() or norm_sql[i + 4] == "_"))):
            # Found the real FROM at depth 0 (word boundary check)
            col_block = norm_sql[start:i].strip()
            break
        else:
            i += 1

    if col_block is None:
        return []

    # Split on commas at depth 0
    depth = 0
    current: list[str] = []
    columns: list[str] = []
    for ch in col_block:
        if ch == "(":
            depth += 1
            current.append(ch)
        elif ch == ")":
            depth -= 1
            current.append(ch)
        elif ch == "," and depth == 0:
            columns.append("".join(current).strip())
            current = []
        else:
            current.append(ch)
    if current:
        columns.append("".join(current).strip())

    return columns


def parse_views_and_columns_from_sql(sql: str) -> tuple[str, list[str]]:
    """
    Extract view/table names from FROM/JOIN and column names from SELECT.
    Returns (view_name_str, [col1, col2, ...])
    """
    if not sql:
        return ("", [])

    # Normalize: replace literal escape sequences and collapse whitespace
    norm = sql.replace("\\n", " ").replace("\\r", " ").replace("\\t", " ")
    # Strip SQL single-line comments (-- to end of line)
    norm = re.sub(r"--[^\n]*", " ", norm)
    # Strip SQL block comments (/* ... */)
    norm = re.sub(r"/\*.*?\*/", " ", norm, flags=re.DOTALL)
    norm = re.sub(r"\s+", " ", norm)

    # ── View / table names from FROM and JOIN (depth-aware) ────────────────
    # Only extract tables at parenthesis depth 0 so that tables referenced
    # inside subqueries (e.g. SELECT x FROM dual inside a CASE) are excluded.
    _NAME_PART = r'(?:#\$[\w]+#|"[^"]+"|[A-Za-z_][\w$#]*)'

    from_pattern = re.compile(
        r"(?:FROM|JOIN)\s+"
        r"(" + _NAME_PART + r"(?:\s*\.\s*" + _NAME_PART + r"){0,2}"
        r"(?:@[A-Za-z_][\w$#]*)?"     # optional @dblink
        r")",
        re.IGNORECASE,
    )

    # Build a depth map: for each character position, what is the paren depth?
    depth_at: list[int] = []
    d = 0
    in_string = False
    for ch in norm:
        if ch == "'" and not in_string:
            in_string = True
        elif ch == "'" and in_string:
            in_string = False
        elif not in_string:
            if ch == "(":
                d += 1
            elif ch == ")":
                d -= 1
        depth_at.append(d)

    seen_tables: set[str] = set()
    tables: list[str] = []
    for m in from_pattern.finditer(norm):
        # Only accept matches where FROM/JOIN starts at depth 0
        if depth_at[m.start()] != 0:
            continue
        raw_name = m.group(1).strip()
        clean = re.sub(r"\s*\.\s*", ".", raw_name)
        key = clean.upper().replace('"', '')
        if key not in seen_tables:
            seen_tables.add(key)
            tables.append(clean)

    # ── Column names from SELECT … FROM (depth-aware) ────────────────────
    raw_columns = _extract_select_columns_depth_aware(norm)

    # Filter: real column references → cleaned name; non-columns → removed.
    # Non-column expressions (literals, CASE, functions, subqueries) are
    # dropped entirely to keep the output clean.
    clean_cols: list[str] = []
    for expr in raw_columns:
        col = _clean_column_expr(expr)
        if col:
            clean_cols.append(col)

    return (tables, clean_cols)


def _clean_column_expr(expr: str) -> str:
    """
    Given a raw SELECT column expression, return the actual base column name
    (not the alias).  Strip table/alias qualifiers.
    Return "" for anything that is NOT a real column reference:
      literals, CASE expressions, function calls, subqueries, etc.
    """
    expr = expr.strip()
    if not expr or expr == "*":
        return ""

    # ── Early rejection: things that are clearly not column references ────
    # String literals: 'N', 'ACTIVE', 'text'
    if re.match(r"^'[^']*'", expr):
        return ""

    # Numeric literals: 0, 1, 100, 3.14, -5
    if re.match(r"^-?\d+(\.\d+)?\s*(AS\b|$)", expr, re.IGNORECASE):
        return ""

    # CASE expressions (with or without leading parenthesis)
    if re.match(r"^\(?\s*CASE\b", expr, re.IGNORECASE):
        return ""

    # Subqueries: starts with ( SELECT  or (SELECT
    if re.match(r"^\(\s*SELECT\b", expr, re.IGNORECASE):
        return ""

    # NULL literal
    if re.match(r"^NULL\s*(AS\b|$)", expr, re.IGNORECASE):
        return ""

    # ── Step 1: Strip explicit alias  (... AS alias_name) ────────────────
    core = re.sub(r"\s+AS\s+[\"'`]?\w+[\"'`]?\s*$", "", expr, flags=re.IGNORECASE).strip()

    # ── More rejections after stripping alias ────────────────────────────
    # Literal after alias strip
    if re.match(r"^'[^']*'$", core):
        return ""
    if re.match(r"^-?\d+(\.\d+)?$", core):
        return ""
    if core.upper() in ("NULL", "SYSDATE", "SYSTIMESTAMP", "USER"):
        return ""

    # Function calls: FUNC(...), including nested
    if re.match(r"^\w+\s*\(", core):
        return ""

    # Expressions starting with ( — subqueries, grouped expressions
    if core.startswith("("):
        return ""

    # Arithmetic / concatenation expressions: contains +, -, *, /, ||
    if re.search(r"[+\-*/]|(\|\|)", core) and not re.match(r"^[\w$.#\"]+$", core):
        return ""

    # CASE after alias strip
    if re.match(r"^\s*CASE\b", core, re.IGNORECASE):
        return ""

    # ── Step 2: Strip implicit alias ─────────────────────────────────────
    tokens = core.split()
    if len(tokens) >= 2:
        last = tokens[-1].strip("\"'`")
        before_last = " ".join(tokens[:-1]).strip()
        if (re.match(r"^(?:[A-Za-z_][\w$#]*\.)*[A-Za-z_][\w$#]*$", before_last)
                and re.match(r"^[A-Za-z_]\w*$", last)
                and last.upper() not in (
                    "FROM", "WHERE", "AND", "OR", "ON", "AS", "IN", "NOT", "NULL",
                    "IS", "BETWEEN", "LIKE", "EXISTS", "CASE", "WHEN", "THEN",
                    "ELSE", "END", "SELECT", "DISTINCT", "ALL",
                )):
            core = before_last

    # ── Step 3: Qualified name (table.column) → take last part ───────────
    qual_match = re.match(r'(?:(?:"[^"]+"|[A-Za-z_][\w$#]*)\s*\.\s*)+([A-Za-z_][\w$#]*)', core)
    if qual_match:
        return qual_match.group(1)

    # ── Step 4: Simple unqualified column name ───────────────────────────
    simple = re.match(r"^([A-Za-z_][\w$#]*)$", core)
    if simple:
        return simple.group(1)

    # ── Anything else is not a simple column → skip it ───────────────────
    return ""


# ═════════════════════════════════════════════════════════════════════════════
#  File-level filtering (single read)
# ═════════════════════════════════════════════════════════════════════════════

def read_file_if_meets_criteria(file_path: str) -> Optional[str]:
    try:
        content = Path(file_path).read_text(encoding="utf-8", errors="replace")
        if all(s in content for s in REQUIRED_STRINGS):
            return content
        return None
    except Exception as e:
        diag(f"  [WARN] Could not read {file_path}: {e}")
        return None


# ═════════════════════════════════════════════════════════════════════════════
#  Process a single DataStage XML export file
# ═════════════════════════════════════════════════════════════════════════════

def process_file(file_path: str, raw_content: str) -> list[dict]:
    rows: list[dict] = []

    try:
        root = ET.fromstring(raw_content)
    except ET.ParseError as e:
        diag(f"  [ERROR] XML parse failed for {file_path}: {e}")
        return rows

    root_tag = _strip_ns(root.tag)

    jobs: list[ET.Element] = []
    if root_tag == "DSExport":
        for child in root:
            if _strip_ns(child.tag) == "Job":
                jobs.append(child)
    elif root_tag == "Job":
        jobs.append(root)
    else:
        for el in root.iter():
            if _strip_ns(el.tag) == "Job":
                jobs.append(el)

    if not jobs:
        diag(f"  [WARN] No <Job> elements found in {Path(file_path).name}")
        return rows

    for job_el in jobs:
        job_name = job_el.get("Identifier", "")
        if not job_name:
            for rec in job_el:
                if _strip_ns(rec.tag) == "Record" and rec.get("Type") == "JobDefn":
                    job_name = get_property(rec, "Name")
                    break
        if not job_name:
            job_name = Path(file_path).stem

        records_by_type: dict[str, list[ET.Element]] = {}
        for rec in job_el:
            if _strip_ns(rec.tag) != "Record":
                continue
            rec_type = rec.get("Type", "")
            records_by_type.setdefault(rec_type, []).append(rec)

        stage_link_xmlprops: dict[str, list[str]] = {}
        for link_type in ("CustomOutput", "CustomInput"):
            for rec in records_by_type.get(link_type, []):
                partner_id = get_stage_identifier_for_link(rec)
                if not partner_id:
                    continue
                lxp = get_property(rec, "XMLProperties")
                if not lxp:
                    lxp = get_subrecord_value(rec, "XMLProperties")
                if lxp:
                    stage_link_xmlprops.setdefault(partner_id, []).append(lxp)

        for stage_rec in records_by_type.get("CustomStage", []):
            stage_id   = stage_rec.get("Identifier", "")
            stage_name = get_property(stage_rec, "Name") or stage_id
            stage_type = get_property(stage_rec, "StageType")

            xml_props_str = get_property(stage_rec, "XMLProperties")
            if not xml_props_str:
                xml_props_str = get_subrecord_value(stage_rec, "XMLProperties")

            link_xml_props = stage_link_xmlprops.get(stage_id, [])

            combined_text = f"{stage_type} {xml_props_str} {' '.join(link_xml_props)}"
            if not all(s in combined_text for s in REQUIRED_STRINGS):
                continue

            # Extract SQL
            sql = extract_sql_from_xmlprops(xml_props_str)
            if not sql:
                for lxp in link_xml_props:
                    sql = extract_sql_from_xmlprops(lxp)
                    if sql:
                        break

            # ── DIAGNOSTIC ───────────────────────────────────────────────────
            diag(f"    Stage: {stage_name}  (type: {stage_type})")
            diag(f"    SQL extracted ({len(sql)} chars):")
            sql_show = repr(sql[:300])
            diag(f"      {sql_show}")

            # Parse views and columns from SQL
            view_names, view_columns = parse_views_and_columns_from_sql(sql)
            diag(f"    Views:     {view_names[:5]}{'...' if len(view_names) > 5 else ''}")
            diag(f"    Columns:   {view_columns[:8]}{'...' if len(view_columns) > 8 else ''}")
            diag("")

            # Build rows — each column gets a row, with view names cycling
            # to fill all rows (all columns come from the same set of views)
            n_rows = max(len(view_names), len(view_columns), 1)

            for i in range(n_rows):
                # Cycle view names: if there are 3 views and 10 columns,
                # views repeat as V1,V2,V3,V1,V2,V3,V1,V2,V3,V1
                if view_names:
                    vn = view_names[i % len(view_names)]
                else:
                    vn = ""

                rows.append({
                    "Job/Sequence Name": job_name if i == 0 else "",
                    "Stage Name":        stage_name if i == 0 else "",
                    "SQL Query":         sql if i == 0 else "",
                    "View Name":         vn,
                    "View Column":       view_columns[i] if i < len(view_columns) else "",
                })

    return rows


# ═════════════════════════════════════════════════════════════════════════════
#  Write Excel with merged cells
# ═════════════════════════════════════════════════════════════════════════════

def write_excel(all_rows: list[dict], output_path: str):
    """Write output as .xlsx with merged & centered cells for readability."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "datastage_output"

    # Styles
    header_font = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    data_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    # Write header row
    for col_idx, header in enumerate(CSV_HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    # Identify stage groups
    groups: list[tuple[int, int]] = []
    i = 0
    while i < len(all_rows):
        count = 1
        while (i + count < len(all_rows)
               and all_rows[i + count]["Job/Sequence Name"] == ""):
            count += 1
        groups.append((i, count))
        i += count

    # Write data and merge
    excel_row = 2
    for start_idx, count in groups:
        first_row_data = all_rows[start_idx]

        for offset in range(count):
            r = excel_row + offset
            row_data = all_rows[start_idx + offset]

            cell = ws.cell(row=r, column=4, value=row_data["View Name"])
            cell.alignment = data_align
            cell.border = thin_border

            cell = ws.cell(row=r, column=5, value=row_data["View Column"])
            cell.alignment = data_align
            cell.border = thin_border

        ws.cell(row=excel_row, column=1, value=first_row_data["Job/Sequence Name"])
        ws.cell(row=excel_row, column=2, value=first_row_data["Stage Name"])
        ws.cell(row=excel_row, column=3, value=first_row_data["SQL Query"])

        for col in range(1, 4):
            cell = ws.cell(row=excel_row, column=col)
            cell.alignment = Alignment(
                horizontal="left", vertical="center", wrap_text=True
            )
            cell.border = thin_border

        if count > 1:
            for col in range(1, 4):
                ws.merge_cells(
                    start_row=excel_row,
                    start_column=col,
                    end_row=excel_row + count - 1,
                    end_column=col,
                )
                cell = ws.cell(row=excel_row, column=col)
                cell.alignment = Alignment(
                    horizontal="left", vertical="center", wrap_text=True
                )

            for offset in range(count):
                for col in range(1, 6):
                    ws.cell(row=excel_row + offset, column=col).border = thin_border

        excel_row += count

    # Column widths
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 60
    ws.column_dimensions["D"].width = 40
    ws.column_dimensions["E"].width = 25

    ws.freeze_panes = "A2"
    wb.save(output_path)


# ═════════════════════════════════════════════════════════════════════════════
#  Main
# ═════════════════════════════════════════════════════════════════════════════

def main():
    input_folder = Path(INPUT_FOLDER).resolve()
    if not input_folder.exists():
        diag(f"[ERROR] Input folder not found: {input_folder}")
        diag("        Update INPUT_FOLDER at the top of this script.")
        return

    xml_files = sorted(set(
        glob.glob(str(input_folder / "*.xml")) +
        glob.glob(str(input_folder / "**" / "*.xml"), recursive=True)
    ))

    if not xml_files:
        diag(f"[WARN] No XML files found in: {input_folder}")
        return

    diag(f"Found {len(xml_files)} XML file(s). Checking for required strings …\n")

    all_rows:        list[dict] = []
    skipped_count:   int = 0
    processed_count: int = 0

    for fp in xml_files:
        fname = Path(fp).name
        content = read_file_if_meets_criteria(fp)

        if content is None:
            diag(f"  [SKIP] {fname}")
            skipped_count += 1
            continue

        diag(f"  [OK]   {fname}")
        file_rows = process_file(fp, content)
        all_rows.extend(file_rows)
        processed_count += 1

    diag(f"\nProcessed: {processed_count}  |  Skipped: {skipped_count}")
    diag(f"Total rows extracted: {len(all_rows)}")

    # Write CSV
    csv_path = Path(OUTPUT_CSV).resolve()
    with csv_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_HEADERS)
        writer.writeheader()
        writer.writerows(all_rows)
    diag(f"\nCSV written to: {csv_path}")

    # Write Excel with merged cells
    xlsx_path = Path(OUTPUT_XLSX).resolve()
    try:
        write_excel(all_rows, str(xlsx_path))
        diag(f"Excel written to: {xlsx_path}")
    except ImportError:
        diag("[WARN] openpyxl not installed — run: pip install openpyxl")
        diag("       Only CSV was produced.")

    # Write diagnostic log
    log_path = Path(DIAG_LOG).resolve()
    log_path.write_text("\n".join(diag_lines), encoding="utf-8")
    diag(f"Diagnostic log: {log_path}")


if __name__ == "__main__":
    main()
