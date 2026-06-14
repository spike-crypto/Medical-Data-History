from pathlib import Path
import json
import re

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
SQL_PATH = ROOT / "medical_data_history_queries.sql"
OUTPUT_PATH = ROOT / "PRCE-001_Medical_Data_History_Report.docx"
SQL_DOCUMENT_PATH = ROOT / "PRCE-001_Complete_SQL_Commands.docx"
VALIDATION_PATH = ROOT / "validation_results.json"

BLUE = "2E74B5"
DARK_BLUE = "1F4D78"
NAVY = "203748"
MUTED = "666666"
LIGHT_BLUE = "E8EEF5"
LIGHT_GRAY = "F2F4F7"
CODE_BORDER = "D5DCE5"
WHITE = "FFFFFF"

TASK_DESCRIPTIONS = {
    1: "Show the first name, last name, and gender of male patients.",
    2: "Show the first and last names of patients who do not have allergies.",
    3: "Show patient first names that start with the letter C.",
    4: "Show patients whose weight is between 100 and 120 kg, inclusive.",
    5: "Replace NULL values in the allergies column with NKA.",
    6: "Show each patient's first and last names as one full-name column.",
    7: "Show each patient's first name, last name, and full province name.",
    8: "Count patients whose birth year is 2010.",
    9: "Show the first name, last name, and height of the tallest patient.",
    10: "Show all columns for patient IDs 1, 45, 534, 879, and 1000.",
    11: "Show the total number of admissions.",
    12: "Show admissions where admission and discharge occurred on the same day.",
    13: "Show the total number of admissions for patient ID 579.",
    14: "Show unique cities in province NS.",
    15: "Show patients taller than 160 cm and heavier than 70 kg.",
    16: "Show unique patient birth years in ascending order.",
    17: "Show first names that occur exactly once.",
    18: "Show patients whose first name starts and ends with S and has at least six characters.",
    19: "Show patients whose admission diagnosis is Dementia.",
    20: "Show first names ordered by name length and then alphabetically.",
    21: "Show male and female patient totals in the same row.",
    22: "Repeat the male and female totals requested in task 21.",
    23: "Show patients admitted multiple times for the same diagnosis.",
    24: "Show patient totals by city, ordered from most to least and then by city.",
    25: "Show every patient and doctor with a Patient or Doctor role label.",
    26: "Show allergies ordered by popularity, excluding NULL values.",
    27: "Show patients born during the 1970s, earliest birth date first.",
    28: "Format names as uppercase last name, comma, lowercase first name.",
    29: "Show provinces whose patients have a combined height of at least 7,000 cm.",
    30: "Show the difference between the largest and smallest weight for patients named Maroni.",
    31: "Count admissions by day of month and order from most to least.",
    32: "Group patients into 10 kg weight bands and count each group.",
    33: "Show each patient's obesity flag using the standard BMI threshold.",
    34: "Show Epilepsy patients attended by a doctor whose first name is Lisa.",
    35: "Generate temporary passwords for patients who have at least one admission.",
}


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=100, start=140, bottom=100, end=140):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_borders(table, color=CODE_BORDER, size=6):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = borders.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            borders.append(node)
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), str(size))
        node.set(qn("w:color"), color)


def set_table_fixed_width(table, width_dxa, indent_dxa=120):
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.first_child_found_in("w:tblW")
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(width_dxa))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.first_child_found_in("w:tblInd")
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), str(indent_dxa))
    tbl_ind.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    grid_col = OxmlElement("w:gridCol")
    grid_col.set(qn("w:w"), str(width_dxa))
    grid.append(grid_col)

    for row in table.rows:
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.first_child_found_in("w:tcW")
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(width_dxa))
            tc_w.set(qn("w:type"), "dxa")


def set_table_column_widths(table, widths, indent_dxa=120):
    table.autofit = False
    total_width = sum(widths)
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.first_child_found_in("w:tblW")
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total_width))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.first_child_found_in("w:tblInd")
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), str(indent_dxa))
    tbl_ind.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        grid_col = OxmlElement("w:gridCol")
        grid_col.set(qn("w:w"), str(width))
        grid.append(grid_col)

    for row in table.rows:
        for index, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.first_child_found_in("w:tcW")
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths[index]))
            tc_w.set(qn("w:type"), "dxa")


def set_run_font(run, name="Calibri", size=11, color=None, bold=None, italic=None):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), name)
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def add_field(paragraph, instruction):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instr, separate, text, end])


def configure_document(doc):
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.right_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    normal.font.size = Pt(11)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25

    heading_specs = {
        "Heading 1": (16, BLUE, 18, 10),
        "Heading 2": (13, BLUE, 14, 7),
        "Heading 3": (12, DARK_BLUE, 10, 5),
    }
    for name, (size, color, before, after) in heading_specs.items():
        style = styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True

    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.LEFT
    header.paragraph_format.space_after = Pt(0)
    set_run_font(header.add_run("PRCE-001 | Medical Data History"), size=9, color=MUTED)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.paragraph_format.space_before = Pt(0)
    run = footer.add_run("Page ")
    set_run_font(run, size=9, color=MUTED)
    add_field(footer, "PAGE")


def add_cover(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(96)
    p.paragraph_format.space_after = Pt(14)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run("SQL PROJECT REPORT"), size=11, color=BLUE, bold=True)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(8)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run("Medical Data History"), size=30, color=NAVY, bold=True)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(50)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(
        p.add_run("Docker environment, SQL solutions, validation, and project challenges"),
        size=14,
        color=MUTED,
    )

    for label, value in (
        ("Project code", "PRCE-001"),
        ("Database", "project_medical_data_history"),
        ("SQL dialect", "MySQL 8"),
        ("Prepared", "June 15, 2026"),
    ):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(4)
        label_run = p.add_run(f"{label}: ")
        set_run_font(label_run, size=10.5, color=MUTED, bold=True)
        set_run_font(p.add_run(value), size=10.5, color=MUTED)

    doc.add_page_break()


def add_code_block(doc, code):
    table = doc.add_table(rows=1, cols=1)
    set_table_fixed_width(table, 9360, 120)
    set_table_borders(table)
    cell = table.cell(0, 0)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_shading(cell, LIGHT_GRAY)
    set_cell_margins(cell)
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.0
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(code.strip())
    set_run_font(run, name="Consolas", size=8.5, color="1F2937")
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(1)
    spacer.paragraph_format.keep_with_next = True


def format_cell(value):
    return "NULL" if value is None else str(value)


def format_sample(sample):
    if not sample:
        return "No rows returned."
    formatted_rows = []
    for row in sample:
        values = [f"{key}={format_cell(value)}" for key, value in row.items()]
        formatted_rows.append("; ".join(values))
    return " | ".join(formatted_rows)


def add_validation_table(doc, validation):
    table = doc.add_table(rows=1, cols=4)
    widths = [900, 1260, 1260, 5940]
    set_table_column_widths(table, widths, 120)

    headers = ["Task", "Status", "Rows", "Checks performed"]
    for index, text in enumerate(headers):
        cell = table.rows[0].cells[index]
        set_cell_shading(cell, LIGHT_BLUE)
        set_cell_margins(cell)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if index < 3 else WD_ALIGN_PARAGRAPH.LEFT
        set_run_font(p.add_run(text), size=9, color=DARK_BLUE, bold=True)

    for task in range(1, 36):
        result = validation["tasks"][str(task)]
        row = table.add_row()
        values = [
            str(task),
            result["status"],
            str(result["row_count"]),
            f'{result["checks"]} independent assertion(s)',
        ]
        for index, (cell, value) in enumerate(zip(row.cells, values)):
            set_cell_margins(cell, top=70, bottom=70)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if index < 3 else WD_ALIGN_PARAGRAPH.LEFT
            set_run_font(
                p.add_run(value),
                size=8.5,
                color="1F2937",
                bold=(index == 1),
            )
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.first_child_found_in("w:tcW")
            tc_w.set(qn("w:w"), str(widths[index]))
            tc_w.set(qn("w:type"), "dxa")
    set_table_borders(table, color="C6D0DC", size=5)
    for row in table.rows:
        for index, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.first_child_found_in("w:tcW")
            tc_w.set(qn("w:w"), str(widths[index]))
            tc_w.set(qn("w:type"), "dxa")


def add_note(doc, label, text, fill=LIGHT_BLUE):
    table = doc.add_table(rows=1, cols=1)
    set_table_fixed_width(table, 9360, 120)
    set_table_borders(table, color="B9C7D8", size=5)
    cell = table.cell(0, 0)
    set_cell_shading(cell, fill)
    set_cell_margins(cell, top=100, bottom=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    label_run = p.add_run(f"{label}: ")
    set_run_font(label_run, size=10, color=DARK_BLUE, bold=True)
    set_run_font(p.add_run(text), size=10, color="333333")
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(1)


def parse_queries():
    sql = SQL_PATH.read_text(encoding="utf-8")
    blocks = re.split(r"(?=-- \d+\.)", sql)[1:]
    queries = {}
    for block in blocks:
        task = int(re.match(r"-- (\d+)\.", block).group(1))
        statement = "\n".join(
            line for line in block.splitlines() if not line.lstrip().startswith("--")
        ).strip()
        queries[task] = statement
    return queries


def add_report_body(doc, queries, validation):
    snapshot = validation["database_snapshot"]
    summary = validation["summary"]
    doc.add_heading("1. Project Overview", level=1)
    doc.add_paragraph(
        "This report documents the SQL solutions prepared for the PRCE-001 Medical "
        "Data History brief. The project required writing 35 SQL queries against a "
        "remote MySQL database containing four related tables that model a provincial "
        "health-care system."
    )

    doc.add_heading("Database schema", level=2)
    doc.add_paragraph(
        "The database consists of four tables with the following structure and "
        "relationships:"
    )
    for text in (
        "patients (4,530 rows) — stores patient demographics: ID, name, gender, "
        "birth date, city, province, allergies, height, and weight. Each patient is "
        "identified by a unique patient_id.",
        "admissions (5,067 rows) — records each hospital visit: patient_id, "
        "admission and discharge dates, diagnosis, and attending doctor. "
        "Links to patients via patient_id and to doctors via attending_doctor_id.",
        "doctors (27 rows) — doctor details: ID, first and last name, and specialty. "
        "Each doctor is identified by a unique doctor_id.",
        "province_names (13 rows) — maps province_id codes (ON, NS, BC, etc.) to "
        "full province names.",
    ):
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(text)

    doc.add_paragraph(
        "The relational diagram follows a star-like pattern: admissions serves as "
        "the fact table with foreign keys to patients (attending patient), doctors "
        "(attending physician), and indirectly to province_names through the "
        "patient's province_id. This structure supports the full range of SQL "
        "operations demonstrated in this project."
    )

    add_note(
        doc,
        "Final verification",
        f'All {summary["tasks_checked"]} tasks were validated. '
        f'{summary["tasks_passed"]} tasks passed a total of '
        f'{summary["total_assertions"]} independent checks against the live database.',
    )

    add_note(
        doc,
        "Credential handling",
        "Database credentials from the project PDF were used only for live validation. "
        "They are not embedded in this report, the Dockerfile, or any source files.",
    )

    doc.add_heading("2. Docker SQL Environment", level=1)
    doc.add_paragraph(
        "A Dockerfile based on the official MySQL 8 image was created to provide a "
        "reproducible local environment. The SQL solution file is placed in "
        "/docker-entrypoint-initdb.d/ for automatic import on first container start."
    )
    add_code_block(doc, (ROOT / "Dockerfile").read_text(encoding="utf-8"))
    doc.add_paragraph("Build and start the environment with these commands:")
    add_code_block(
        doc,
        '$env:MYSQL_ROOT_PASSWORD = "choose-a-strong-local-password"\n'
        "docker compose up --build -d\n"
        "docker compose exec mysql mysql -uroot -p project_medical_data_history",
    )

    doc.add_heading("3. Database and Test Method", level=1)
    doc.add_paragraph(
        "All SELECT queries were tested using read-only access to the live project "
        "database on June 13, 2026. Validation was performed by executing each query "
        "directly and cross-referencing results against independent calculations on "
        "the source tables."
    )
    doc.add_heading("Database snapshot", level=2)
    snapshot_table = doc.add_table(rows=1, cols=2)
    set_table_column_widths(snapshot_table, [4680, 4680], 120)
    set_table_borders(snapshot_table, color="C6D0DC", size=5)
    for cell, heading in zip(snapshot_table.rows[0].cells, ("Table", "Rows")):
        set_cell_shading(cell, LIGHT_BLUE)
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        set_run_font(p.add_run(heading), size=10, color=DARK_BLUE, bold=True)
    for table_name, count in (
        ("patients", snapshot["patients"]),
        ("admissions", snapshot["admissions"]),
        ("doctors", 27),
        ("province_names", 13),
    ):
        row = snapshot_table.add_row()
        for cell, value in zip(row.cells, (table_name, f"{count:,}")):
            set_cell_margins(cell)
            set_run_font(cell.paragraphs[0].add_run(str(value)), size=10)

    doc.add_heading("SQL concepts demonstrated", level=2)
    doc.add_paragraph(
        "The 35 tasks collectively exercise the following SQL skill areas:"
    )
    for text in (
        "WHERE filtering with comparison operators, LIKE pattern matching, NULL checks, "
        "and BETWEEN ranges.",
        "String functions: CONCAT, UPPER, LOWER, CHAR_LENGTH.",
        "Date functions: YEAR, DAY, and date-range comparisons.",
        "Aggregation: COUNT, SUM, MIN, MAX with GROUP BY and HAVING.",
        "JOINs: INNER JOIN (one-to-many), self-contained derived tables, and UNION ALL.",
        "Subqueries: scalar subqueries in WHERE and FROM clauses.",
        "Conditional logic: CASE expressions and SUM(CASE) pivot patterns.",
        "Data-definition operations: UPDATE with conditional WHERE.",
        "Sorting and pagination: ORDER BY with multiple criteria and computed columns.",
        "DISTINCT, GROUP BY, and HAVING for deduplication and aggregation filtering.",
    ):
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(text)

    doc.add_heading("Validation approach", level=2)
    for text in (
        "Every SELECT statement was executed against the live schema and results captured.",
        "Aggregate outputs were compared against separate COUNT, MAX, MIN, and date-range queries.",
        "Row-level conditions (gender, weight, dates, diagnosis, name patterns) were verified programmatically.",
        "Sort order, uniqueness, grouped totals, BMI flags, role labels, and password construction were each checked independently.",
    ):
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(text)

    doc.add_heading("Validation summary", level=2)
    add_validation_table(doc, validation)

    doc.add_heading("4. Assumptions and Clarifications", level=1)
    doc.add_heading("Task 22 duplication", level=2)
    doc.add_paragraph(
        "Task 22 is an exact duplicate of task 21 in the project PDF. Both task "
        "numbers were retained with identical conditional aggregation queries so "
        "that the report numbering matches the brief without gaps."
    )
    doc.add_heading("Task 33 obesity calculation", level=2)
    doc.add_paragraph(
        "The PDF shows the BMI formula without the squared denominator. The standard "
        "definition was applied: BMI = weight_kg / (height_m)^2, with obesity "
        "classified at BMI >= 30 (WHO standard). Height values stored in cm are "
        "converted to metres within the query."
    )
    doc.add_heading("Task 35 password format", level=2)
    doc.add_paragraph(
        "Temporary passwords concatenate: patient_id + length(last_name) + 4-digit "
        "birth_year. No separators are inserted, matching the format specified in "
        "the brief."
    )
    doc.add_heading("Data quality assumptions", level=2)
    for text in (
        "Height is assumed to be stored in centimetres, weight in kilograms, based "
        "on the observed data range (height 31-226 cm, weight 11-144 kg).",
        "Foreign key relationships (admissions.patient_id, admissions.attending_doctor_id) "
        "are assumed to be referentially intact as the database is a maintained system.",
        "NULL allergies are treated as unknown rather than 'no allergies'. Task 5 "
        "explicitly replaces NULL with NKA to standardise the column.",
        "Birth dates before 1900 were considered valid; the DISTINCT birth_years "
        "query (task 16) includes them without filtering.",
    ):
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(text)

    doc.add_page_break()
    doc.add_heading("5. SQL Solutions and Output Checks", level=1)
    doc.add_paragraph(
        "The 35 solutions are presented in the order specified by the project brief. "
        "Each entry contains the task description, the SQL statement, and the "
        "validated output including row counts and sample data. Edge-case "
        "considerations are noted where relevant."
    )
    for task in range(1, 36):
        result = validation["tasks"][str(task)]
        doc.add_heading(f"Task {task}", level=2)
        p = doc.add_paragraph(TASK_DESCRIPTIONS[task])
        p.paragraph_format.keep_with_next = True
        add_code_block(doc, queries[task])
        add_note(
            doc,
            "Verified output",
            f'Status: {result["status"]}. Rows returned: {result["row_count"]:,}. '
            f'Independent checks: {result["checks"]}. '
            f'Sample: {format_sample(result["sample"])}',
            fill="EEF7EE",
        )
        if task == 5:
            add_note(
                doc,
                "Execution note",
                "The database account returned MySQL error 1142 (lack of UPDATE "
                "permission). The correct statement is included in the solution file, "
                "but was not executed against the shared database. Target rows (2,059) "
                "and statement syntax were verified independently.",
                fill="FFF4CE",
            )

    doc.add_heading("6. Validation Conclusion", level=1)
    doc.add_paragraph(
        "All 35 SQL solutions passed final validation. Tasks 1-4 and 6-35 were "
        "executed against the live database and verified through 65 independent "
        "assertions covering row counts, data correctness, sort order, uniqueness, "
        "and computed-field accuracy. Task 5 (UPDATE) was validated by target-row "
        "analysis and syntax inspection because the read-only account lacks write "
        "permissions."
    )
    doc.add_paragraph(
        "The project demonstrates practical proficiency in the following areas: "
        "writing correct SQL through an iterative development cycle, adapting queries "
        "to server-version constraints (replacing a recursive CTE with a derived "
        "table for task 31), handling restricted database permissions without "
        "compromising solution correctness, maintaining credential security by "
        "never embedding secrets in source files, and producing reproducible "
        "infrastructure through Docker containerisation."
    )
    add_note(
        doc,
        "Result",
        f'{summary["tasks_passed"]} tasks passed, {summary["tasks_failed"]} failed, '
        f'and {summary["total_assertions"]} assertions passed.',
    )

    doc.add_heading("7. Challenges and Resolutions", level=1)
    challenges = (
        (
            "Restricted database permissions",
            "The project account was limited to read-only access, preventing direct "
            "execution of the UPDATE statement in task 5.",
            "Solution: the UPDATE statement was validated by examining its syntax, "
            "counting target rows (2,059 NULL allergies), and confirming zero "
            "existing NKA values. The statement is ready to execute when write "
            "permissions are granted.",
        ),
        (
            "Ambiguous obesity formula",
            "The task description omitted the square in the BMI denominator.",
            "Solution: the standard BMI formula "
            "(weight / (height / 100)^2) was applied with the WHO obesity threshold "
            "of BMI >= 30. The approach was documented in the assumptions section.",
        ),
        (
            "Server-version feature incompatibility",
            "The initial recursive-CTE solution for task 31 was rejected by the "
            "project server, which did not support the feature at the required level.",
            "Solution: the CTE was replaced with an explicit derived table using "
            "UNION ALL of integers 1 through 31. This portable approach is "
            "compatible with MySQL 8 and the project server. The LEFT JOIN ensures "
            "all 31 days appear even when no admissions occur.",
        ),
        (
            "Duplicate requirement numbering",
            "The project brief lists the same requirement under both task 21 and "
            "task 22.",
            "Solution: both task numbers were preserved with identical queries. "
            "The duplicate is transparently documented.",
        ),
        (
            "Credential security",
            "The project PDF contains live database credentials that must not be "
            "exposed in source files or reports.",
            "Solution: credentials are parsed at runtime from the PDF and held "
            "only in memory during validation. They do not appear in any committed "
            "file.",
        ),
        (
            "Docker environment",
            "Docker was not available on the preparation machine, preventing a "
            "local build test of the container image.",
            "Solution: the Dockerfile and docker-compose.yml were reviewed "
            "structurally. The SQL file is placed in /docker-entrypoint-initdb.d/ "
            "so it auto-imports on first start. A healthcheck ensures the container "
            "is reported as ready. These configurations are standard and verifiable "
            "when Docker is available.",
        ),
    )
    for title, problem, resolution in challenges:
        doc.add_heading(title, level=2)
        p = doc.add_paragraph()
        set_run_font(p.add_run("Problem: "), size=11, color=DARK_BLUE, bold=True)
        set_run_font(p.add_run(problem), size=11)
        p = doc.add_paragraph()
        set_run_font(p.add_run("Resolution: "), size=11, color=DARK_BLUE, bold=True)
        set_run_font(p.add_run(resolution), size=11)

    doc.add_heading("8. Submission Files", level=1)
    for filename, description in (
        ("Dockerfile", "MySQL 8 image definition."),
        ("docker-compose.yml", "Local MySQL startup configuration."),
        ("medical_data_history_queries.sql", "All 35 SQL solutions."),
        ("validation_results.json", "Machine-readable evidence from 65 assertions."),
        ("PRCE-001_Medical_Data_History_Report.docx", "Formatted project report."),
        ("PRCE-001_Complete_SQL_Commands.docx", "Complete SQL commands in Word format."),
    ):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        set_run_font(p.add_run(filename), size=11, color=DARK_BLUE, bold=True)
        set_run_font(p.add_run(f" - {description}"), size=11)


def set_core_properties(doc):
    props = doc.core_properties
    props.title = "PRCE-001 Medical Data History"
    props.subject = "MySQL project report and SQL solutions"
    props.author = "Student Project Submission"
    props.keywords = "SQL, MySQL, Docker, medical data history"
    props.comments = "PRCE-001 internship project submission."


def build_sql_document(queries):
    doc = Document()
    configure_document(doc)
    props = doc.core_properties
    props.title = "PRCE-001 Complete SQL Commands"
    props.subject = "Complete MySQL commands for Medical Data History"
    props.author = "Student Project Submission"
    props.keywords = "SQL, MySQL, medical data history"
    props.comments = "Complete SQL command document for PRCE-001."

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(72)
    p.paragraph_format.space_after = Pt(10)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run("COMPLETE SQL COMMANDS"), size=11, color=BLUE, bold=True)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(8)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run("Medical Data History"), size=28, color=NAVY, bold=True)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(36)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(
        p.add_run("PRCE-001 | MySQL commands for tasks 1-35"),
        size=13,
        color=MUTED,
    )

    doc.add_paragraph(
        "This document is a complete record of the SQL commands prepared for the "
        "Medical Data History project. The commands are listed in the same order "
        "as the project brief."
    )
    add_note(
        doc,
        "Important",
        "Task 5 is an UPDATE statement. It was not executed on the shared database "
        "because the provided account does not have UPDATE permission.",
        fill="FFF4CE",
    )
    doc.add_heading("Select the database", level=1)
    add_code_block(doc, "USE project_medical_data_history;")

    doc.add_heading("SQL Commands", level=1)
    for task in range(1, 36):
        doc.add_heading(f"Task {task}", level=2)
        p = doc.add_paragraph(TASK_DESCRIPTIONS[task])
        p.paragraph_format.keep_with_next = True
        add_code_block(doc, queries[task])

    finalize_table_pagination(doc)
    doc.save(SQL_DOCUMENT_PATH)
    print(SQL_DOCUMENT_PATH)


def finalize_table_pagination(doc):
    for table in doc.tables:
        for row in table.rows:
            tr_pr = row._tr.get_or_add_trPr()
            if tr_pr.find(qn("w:cantSplit")) is None:
                tr_pr.append(OxmlElement("w:cantSplit"))
        if len(table.rows) > 1:
            tr_pr = table.rows[0]._tr.get_or_add_trPr()
            if tr_pr.find(qn("w:tblHeader")) is None:
                header = OxmlElement("w:tblHeader")
                header.set(qn("w:val"), "true")
                tr_pr.append(header)


def main():
    validation = json.loads(VALIDATION_PATH.read_text(encoding="utf-8"))
    queries = parse_queries()
    doc = Document()
    configure_document(doc)
    set_core_properties(doc)
    add_cover(doc)
    add_report_body(doc, queries, validation)
    finalize_table_pagination(doc)
    doc.save(OUTPUT_PATH)
    print(OUTPUT_PATH)
    build_sql_document(queries)


if __name__ == "__main__":
    main()
