"""Generate the Power BI Project (PBIP) for Student Success Analytics.

Creates  "Power BI report/Student_Success_Analytics.pbip"  with
  * a TMDL semantic model: 9 CSV tables + DimDate, 14 relationships, the DAX
    calculated columns and measures from the handout (Labs 2-5), a field
    parameter (Lab 12) and five HOD row-level-security roles (Lab 14);
  * a PBIR report: the 7 pages of Labs 6-13 with navigation pane.

Run from the project folder:
    python scripts/build_powerbi_report.py [--data-folder "C:\\SSA\\data"]

Python 3 standard library only. Re-running overwrites the generated folders.
"""
import argparse
import json
import shutil
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
NAME = "Student_Success_Analytics"
MEAS = "_Measures"

RED, AMBER, GREEN, DARK, GREY = "#C93A3A", "#E0A106", "#2A8A3E", "#191919", "#55606E"
BLUE, NAVY, NAVY_HOVER = "#257DE0", "#1D2B4A", "#2B3D66"

VC_SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.6.0/schema.json"
PAGE_SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json"

# =============================================================================
# 1. SEMANTIC MODEL
# =============================================================================
# column spec: (name, type)  type in text | int | dec | date
TABLES = {
    "DimDepartment": [("DepartmentID", "text"), ("DeptCode", "text"), ("DepartmentName", "text"),
                      ("HODName", "text"), ("Block", "text"), ("Intake", "int"), ("EstablishedYear", "int")],
    "DimStudent": [("StudentID", "text"), ("StudentName", "text"), ("Gender", "text"), ("DateOfBirth", "date"),
                   ("DepartmentID", "text"), ("Section", "text"), ("BatchYear", "int"), ("AdmissionType", "text"),
                   ("EAPCETRank", "int"), ("IntermediatePct", "dec"), ("SSCGPA", "dec"), ("Category", "text"),
                   ("Residence", "text"), ("HomeDistrict", "text"), ("SchoolMedium", "text"),
                   ("ParentIncomeBand", "text")],
    "DimCourse": [("CourseID", "text"), ("CourseCode", "text"), ("CourseName", "text"), ("DepartmentID", "text"),
                  ("SemesterID", "int"), ("CourseType", "text"), ("Credits", "dec"), ("Category", "text")],
    "DimFaculty": [("FacultyID", "text"), ("FacultyName", "text"), ("DepartmentID", "text"), ("Designation", "text"),
                   ("Qualification", "text"), ("ExperienceYears", "int"), ("Gender", "text")],
    "DimSemester": [("SemesterID", "int"), ("SemesterName", "text"), ("YearOfStudy", "text"), ("AcademicYear", "text"),
                    ("StartDate", "date"), ("EndDate", "date"), ("ExamStartDate", "date"), ("ResultDate", "date")],
    "DimGrade": [("Grade", "text"), ("GradePoint", "int"), ("MinMarks", "int"), ("MaxMarks", "int"),
                 ("SortOrder", "int"), ("Remarks", "text")],
    "FactMarks": [("MarkID", "text"), ("StudentID", "text"), ("CourseID", "text"), ("FacultyID", "text"),
                  ("SemesterID", "int"), ("ResultDate", "date"), ("InternalMarks", "int"), ("ExternalMarks", "int"),
                  ("TotalMarks", "int"), ("Grade", "text"), ("GradePoint", "int"), ("Result", "text")],
    "FactAttendance": [("AttendanceID", "text"), ("StudentID", "text"), ("CourseID", "text"), ("SemesterID", "int"),
                       ("MonthStartDate", "date"), ("ClassesConducted", "int"), ("ClassesAttended", "int")],
    "FactAssignments": [("AssignmentID", "text"), ("StudentID", "text"), ("CourseID", "text"), ("SemesterID", "int"),
                        ("AssignmentNo", "int"), ("DueDate", "date"), ("SubmissionDate", "date"), ("Status", "text"),
                        ("MaxScore", "int"), ("Score", "int")],
}
BLANK_TO_NULL = {"DimStudent": ["EAPCETRank"], "FactAssignments": ["Score", "SubmissionDate"]}
HIDDEN = {
    "FactMarks": ["StudentID", "CourseID", "SemesterID", "FacultyID", "Grade"],
    "FactAttendance": ["StudentID", "CourseID", "SemesterID", "MonthStartDate"],
    "FactAssignments": ["StudentID", "CourseID", "SemesterID", "DueDate"],
}
FORMATS = {("DimStudent", "IntermediatePct"): "0.0", ("DimCourse", "Credits"): "0.0",
           ("DimStudent", "DateOfBirth"): "dd-mm-yyyy", ("DimStudent", "SSCGPA"): "0.0"}
SORT_BY = {("DimSemester", "SemesterName"): "SemesterID", ("DimGrade", "Grade"): "SortOrder",
           ("DimStudent", "ParentIncomeBand"): "Income Sort"}
# numeric columns that are codes/years, not quantities
NO_SUM = {"SemesterID", "BatchYear", "EAPCETRank", "EstablishedYear", "SortOrder", "AssignmentNo", "MinMarks",
          "MaxMarks", "GradePoint", "Intake", "ExperienceYears", "MaxScore", "IntermediatePct", "SSCGPA", "Credits",
          "TotalMarks", "InternalMarks", "ExternalMarks", "Score", "ClassesConducted", "ClassesAttended"}

# Income Sort is added in Power Query: a DAX sort column that reads the column it sorts
# (SWITCH(DimStudent[ParentIncomeBand], ...)) causes a circular dependency.
EXTRA_M_STEPS = {
    "DimStudent": [
        ('IncomeSort', 'Table.AddColumn({prev}, "Income Sort", each if [ParentIncomeBand] = "Below 2.5 L" then 1 '
                       'else if [ParentIncomeBand] = "2.5 L - 5 L" then 2 else if [ParentIncomeBand] = "5 L - 10 L" '
                       'then 3 else 4, Int64.Type)'),
    ]
}
EXTRA_M_COLUMNS = {"DimStudent": [("Income Sort", "int", True)]}

# calculated columns: (table, name, DAX, dataType, format, sortBy, hidden)
CALC_COLUMNS = [
    ("DimStudent", "Student CGPA", "[CGPA]", "double", "0.00", None, False),
    ("DimStudent", "Student Attendance %", "[Attendance %]", "double", "0.0%", None, False),
    ("DimStudent", "Student Backlogs", "[Backlog Count] + 0", "int64", "0", None, False),
    ("DimStudent", "Student Submission %", "[Submission %]", "double", "0.0%", None, False),
    ("DimStudent", "Risk Score", """VAR _cgpa = DimStudent[Student CGPA]
VAR _att  = DimStudent[Student Attendance %]
VAR _back = DimStudent[Student Backlogs]
VAR _sub  = DimStudent[Student Submission %]
RETURN
    IF ( _cgpa < 6, 35, 0 )
        + IF ( _att < 0.75, 30, 0 )
        + IF ( _back >= 3, 25, 0 )
        + IF ( _sub < 0.70, 10, 0 )""", "int64", "0", None, False),
    ("DimStudent", "Risk Category", """SWITCH ( TRUE (),
    DimStudent[Risk Score] >= 70, "High",
    DimStudent[Risk Score] >= 30, "Medium",
    "Low"
)""", "string", None, "Risk Sort", False),
    # Sort columns are computed from the same numbers as the label, never from the label itself.
    ("DimStudent", "Risk Sort", """SWITCH ( TRUE (),
    DimStudent[Risk Score] >= 70, 1,
    DimStudent[Risk Score] >= 30, 2,
    3
)""", "int64", "0", None, True),
    ("DimStudent", "CGPA Class", """SWITCH ( TRUE (),
    DimStudent[Student CGPA] >= 7.5, "First Class with Distinction",
    DimStudent[Student CGPA] >= 6.5, "First Class",
    DimStudent[Student CGPA] >= 5.5, "Second Class",
    DimStudent[Student CGPA] >= 5.0, "Pass Class",
    "Below Pass"
)""", "string", None, "CGPA Class Sort", False),
    ("DimStudent", "CGPA Class Sort", """SWITCH ( TRUE (),
    DimStudent[Student CGPA] >= 7.5, 1,
    DimStudent[Student CGPA] >= 6.5, 2,
    DimStudent[Student CGPA] >= 5.5, 3,
    DimStudent[Student CGPA] >= 5.0, 4,
    5
)""", "int64", "0", None, True),
    ("DimStudent", "Attendance Band", """SWITCH ( TRUE (),
    DimStudent[Student Attendance %] >= 0.85, ">= 85%",
    DimStudent[Student Attendance %] >= 0.75, "75-85%",
    DimStudent[Student Attendance %] >= 0.65, "65-75%",
    "< 65%"
)""", "string", None, "Attendance Band Sort", False),
    ("DimStudent", "Attendance Band Sort", """SWITCH ( TRUE (),
    DimStudent[Student Attendance %] >= 0.85, 4,
    DimStudent[Student Attendance %] >= 0.75, 3,
    DimStudent[Student Attendance %] >= 0.65, 2,
    1
)""", "int64", "0", None, True),
    ("DimStudent", "Intermediate Band", """SWITCH ( TRUE (),
    DimStudent[IntermediatePct] >= 90, ">= 90",
    DimStudent[IntermediatePct] >= 80, "80-90",
    DimStudent[IntermediatePct] >= 70, "70-80",
    "< 70"
)""", "string", None, "Intermediate Band Sort", False),
    ("DimStudent", "Intermediate Band Sort", """SWITCH ( TRUE (),
    DimStudent[IntermediatePct] >= 90, 4,
    DimStudent[IntermediatePct] >= 80, 3,
    DimStudent[IntermediatePct] >= 70, 2,
    1
)""", "int64", "0", None, True),
]

# measures: (name, DAX, format, folder)
MEASURES = [
    # A. Results
    ("Total Students", "COUNTROWS ( DimStudent )", "#,0", "Results"),
    ("Departments", "COUNTROWS ( DimDepartment )", "#,0", "Results"),
    ("Courses", "COUNTROWS ( DimCourse )", "#,0", "Results"),
    ("Subject Attempts", "COUNTROWS ( FactMarks )", "#,0", "Results"),
    ("Subjects Passed", """IF (
    NOT ISEMPTY ( FactMarks ),
    CALCULATE ( COUNTROWS ( FactMarks ), FactMarks[Result] = "Pass" ) + 0
)""", "#,0", "Results"),
    ("Backlog Count", """IF (
    NOT ISEMPTY ( FactMarks ),
    CALCULATE ( COUNTROWS ( FactMarks ), FactMarks[Result] = "Fail" ) + 0
)""", "#,0", "Results"),
    ("Pass %", "DIVIDE ( [Subjects Passed], [Subject Attempts] )", "0.0%", "Results"),
    ("Avg Marks", "AVERAGE ( FactMarks[TotalMarks] )", "0.0", "Results"),
    ("Difficulty Order", "[Pass %] + [Avg Marks] / 1000000", "0.000000", "Results"),
    ("Avg Internal", "AVERAGE ( FactMarks[InternalMarks] )", "0.0", "Results"),
    ("Avg External", "AVERAGE ( FactMarks[ExternalMarks] )", "0.0", "Results"),
    ("All-Clear Students", """IF (
    [Total Students] > 0,
    COUNTROWS ( FILTER ( VALUES ( DimStudent[StudentID] ), [Backlog Count] = 0 ) ) + 0
)""", "#,0", "Results"),
    ("All-Clear %", "DIVIDE ( [All-Clear Students], [Total Students] )", "0.0%", "Results"),
    # B. GPA
    ("Credits Registered", "SUMX ( FactMarks, RELATED ( DimCourse[Credits] ) )", "#,0.0", "GPA"),
    ("Credits Earned", 'CALCULATE ( [Credits Registered], FactMarks[Result] = "Pass" )', "#,0.0", "GPA"),
    ("Credit Points", "SUMX ( FactMarks, FactMarks[GradePoint] * RELATED ( DimCourse[Credits] ) )", "#,0.0", "GPA"),
    ("GPA", "DIVIDE ( [Credit Points], [Credits Registered] )", "0.00", "GPA"),
    ("CGPA", "CALCULATE ( [GPA], REMOVEFILTERS ( DimSemester ) )", "0.00", "GPA"),
    ("Avg CGPA", "AVERAGEX ( VALUES ( DimStudent[StudentID] ), [CGPA] )", "0.00", "GPA"),
    ("GPA Change vs Prev Sem", """VAR _sem  = MAX ( DimSemester[SemesterID] )
VAR _prev = CALCULATE ( [GPA], DimSemester[SemesterID] = _sem - 1 )
RETURN IF ( NOT ISBLANK ( _prev ), [GPA] - _prev )""", "+0.00;-0.00;0.00", "GPA"),
    ("Dept Avg GPA", """VAR _dept = SELECTEDVALUE ( DimStudent[DepartmentID] )
RETURN
    CALCULATE ( [GPA], REMOVEFILTERS ( DimStudent ), DimStudent[DepartmentID] = _dept )""", "0.00", "GPA"),
    ("Dept Rank", """VAR _dept = SELECTEDVALUE ( DimStudent[DepartmentID] )
RETURN
    IF (
        HASONEVALUE ( DimStudent[StudentID] ),
        RANKX ( FILTER ( ALL ( DimStudent ), DimStudent[DepartmentID] = _dept ), [CGPA] )
    )""", "0", "GPA"),
    # C. Attendance and assignments
    ("Classes Conducted", "SUM ( FactAttendance[ClassesConducted] )", "#,0", "Attendance"),
    ("Classes Attended", "SUM ( FactAttendance[ClassesAttended] )", "#,0", "Attendance"),
    ("Attendance %", "DIVIDE ( [Classes Attended], [Classes Conducted] )", "0.0%", "Attendance"),
    ("Students Below 75%", """IF (
    [Total Students] > 0,
    COUNTROWS ( FILTER ( VALUES ( DimStudent[StudentID] ), [Attendance %] < 0.75 ) ) + 0
)""", "#,0", "Attendance"),
    ("Assignments Total", "COUNTROWS ( FactAssignments )", "#,0", "Assignments"),
    ("Submission %", """DIVIDE (
    CALCULATE ( COUNTROWS ( FactAssignments ), FactAssignments[Status] <> "Not Submitted" ) + 0,
    [Assignments Total]
)""", "0.0%", "Assignments"),
    ("On-Time %", """DIVIDE (
    CALCULATE ( COUNTROWS ( FactAssignments ), FactAssignments[Status] = "On Time" ) + 0,
    [Assignments Total]
)""", "0.0%", "Assignments"),
    ("Avg Assignment Score", "AVERAGE ( FactAssignments[Score] )", "0.0", "Assignments"),
    # D. Risk
    ("High Risk Students", """IF (
    [Total Students] > 0,
    CALCULATE ( [Total Students], DimStudent[Risk Category] = "High" ) + 0
)""", "#,0", "Risk"),
    ("Medium Risk Students", """IF (
    [Total Students] > 0,
    CALCULATE ( [Total Students], DimStudent[Risk Category] = "Medium" ) + 0
)""", "#,0", "Risk"),
    ("Low Risk Students", """IF (
    [Total Students] > 0,
    CALCULATE ( [Total Students], DimStudent[Risk Category] = "Low" ) + 0
)""", "#,0", "Risk"),
    ("At-Risk %", "DIVIDE ( [High Risk Students] + [Medium Risk Students], [Total Students] )", "0.0%", "Risk"),
    ("Risk Colour", f"""SWITCH ( SELECTEDVALUE ( DimStudent[Risk Category] ),
    "High", "{RED}", "Medium", "{AMBER}", "Low", "{GREEN}", "{GREY}" )""", None, "Risk"),
    # E. Titles
    ("Page Title", """"Academic Performance – "
    & IF (
        ISFILTERED ( DimDepartment[DeptCode] ),
        CONCATENATEX ( VALUES ( DimDepartment[DeptCode] ), DimDepartment[DeptCode], ", " ),
        "All Departments"
    )""", None, "Titles"),
    ("Student Title", """SELECTEDVALUE ( DimStudent[StudentName], "Select a student" )
    & "  |  " & SELECTEDVALUE ( DimStudent[StudentID] )""", None, "Titles"),
    # F. Colours for conditional formatting (Format > fx > Field value)
    ("CGPA Colour", f'IF ( [CGPA] < 6, "{RED}", "{DARK}" )', None, "Formatting"),
    ("Attendance Colour", f'IF ( [Attendance %] < 0.75, "{RED}", "{DARK}" )', None, "Formatting"),
    ("Backlog Colour", f'IF ( [Backlog Count] >= 3, "{RED}", "{DARK}" )', None, "Formatting"),
    ("High Risk Colour", f'IF ( [High Risk Students] > 10, "{RED}", "{DARK}" )', None, "Formatting"),
    ("Attendance Bar Colour", f'IF ( [Attendance %] < 0.75, "{RED}", "{BLUE}" )', None, "Formatting"),
    ("Result Colour", f"""SWITCH ( SELECTEDVALUE ( FactMarks[Result] ),
    "Fail", "{RED}", "Pass", "{GREEN}", "{DARK}" )""", None, "Formatting"),
]

# (one side, many side)
RELATIONSHIPS = [
    ("DimDepartment.DepartmentID", "DimStudent.DepartmentID"),
    ("DimStudent.StudentID", "FactMarks.StudentID"),
    ("DimStudent.StudentID", "FactAttendance.StudentID"),
    ("DimStudent.StudentID", "FactAssignments.StudentID"),
    ("DimCourse.CourseID", "FactMarks.CourseID"),
    ("DimCourse.CourseID", "FactAttendance.CourseID"),
    ("DimCourse.CourseID", "FactAssignments.CourseID"),
    ("DimSemester.SemesterID", "FactMarks.SemesterID"),
    ("DimSemester.SemesterID", "FactAttendance.SemesterID"),
    ("DimSemester.SemesterID", "FactAssignments.SemesterID"),
    ("DimFaculty.FacultyID", "FactMarks.FacultyID"),
    ("DimGrade.Grade", "FactMarks.Grade"),
    ("DimDate.Date", "FactAttendance.MonthStartDate"),
    ("DimDate.Date", "FactAssignments.DueDate"),
]

DIMDATE_DAX = """ADDCOLUMNS (
    CALENDAR ( DATE ( 2024, 7, 1 ), DATE ( 2026, 6, 30 ) ),
    "Year", YEAR ( [Date] ),
    "MonthNo", MONTH ( [Date] ),
    "MonthName", FORMAT ( [Date], "MMM" ),
    "Month-Year", FORMAT ( [Date], "MMM YY" ),
    "YearMonth", YEAR ( [Date] ) * 100 + MONTH ( [Date] ),
    "Quarter", "Q" & QUARTER ( [Date] ),
    "AcademicYear",
        IF (
            MONTH ( [Date] ) >= 7,
            YEAR ( [Date] ) & "-" & RIGHT ( YEAR ( [Date] ) + 1, 2 ),
            YEAR ( [Date] ) - 1 & "-" & RIGHT ( YEAR ( [Date] ), 2 )
        )
)"""
DIMDATE_COLS = [("Date", "dateTime", "dd-mm-yyyy", None, False), ("Year", "int64", "0", None, False),
                ("MonthNo", "int64", "0", None, True), ("MonthName", "string", None, "MonthNo", False),
                ("Month-Year", "string", None, "YearMonth", False), ("YearMonth", "int64", "0", None, True),
                ("Quarter", "string", None, None, False), ("AcademicYear", "string", None, None, False)]

DEPTS = ["CSE", "CSM", "ECE", "EEE", "MECH"]

TMDL_TYPE = {"text": "string", "int": "int64", "dec": "double", "date": "dateTime"}
M_TYPE = {"text": "type text", "int": "Int64.Type", "dec": "type number", "date": "type date"}


def q(name):
    """Quote a TMDL object name when needed."""
    return name if name.replace("_", "").isalnum() else "'" + name.replace("'", "''") + "'"


def indent(text, tabs):
    pad = "\t" * tabs
    return "\n".join(pad + line if line.strip() else "" for line in text.splitlines())


def tmdl_expr(header, expr, tabs):
    """`header = expr` – single line, or expression on following lines indented one level deeper."""
    if "\n" not in expr:
        return f"{header} = {expr}"
    return f"{header} =\n{indent(expr, tabs + 2)}"


def m_query(table, cols):
    types = ", ".join(f'{{"{c}", {M_TYPE[t]}}}' for c, t in cols)
    steps = [f'Source = Csv.Document(File.Contents(DataFolder & "\\{table}.csv"), '
             f'[Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv])',
             "PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars = true])"]
    prev = "PromotedHeaders"
    if table in BLANK_TO_NULL:
        lst = ", ".join(f'"{c}"' for c in BLANK_TO_NULL[table])
        steps.append(f'BlanksToNull = Table.ReplaceValue({prev}, "", null, Replacer.ReplaceValue, {{{lst}}})')
        prev = "BlanksToNull"
    steps.append(f'ChangedType = Table.TransformColumnTypes({prev}, {{{types}}}, "en-US")')
    prev = "ChangedType"
    for step, code in EXTRA_M_STEPS.get(table, []):
        steps.append(f"{step} = " + code.format(prev=prev))
        prev = step
    body = ",\n".join("    " + s for s in steps)
    return f"let\n{body}\nin\n    {prev}"


def column_block(name, dtype, fmt=None, hidden=False, summarize="none", sort_by=None, source=None,
                 expr=None, is_key=False, extra=""):
    head = tmdl_expr(f"\tcolumn {q(name)}", expr, 1) if expr else f"\tcolumn {q(name)}"
    lines = [head, f"\t\tdataType: {dtype}"]
    if fmt:
        lines.append(f"\t\tformatString: {fmt}")
    if is_key:
        lines.append("\t\tisKey")
    if hidden:
        lines.append("\t\tisHidden")
    lines.append(f"\t\tsummarizeBy: {summarize}")
    if source:
        lines.append(f"\t\tsourceColumn: {source}")
    if sort_by:
        lines.append(f"\t\tsortByColumn: {q(sort_by)}")
    if dtype == "dateTime":
        lines.append("\n\t\tannotation UnderlyingDateTimeDataType = Date")
    if extra:
        lines.append(extra)
    lines.append("\n\t\tannotation SummarizationSetBy = Automatic\n")
    return "\n".join(lines)


def build_model(sm: Path, data_folder: str):
    d = sm / "definition"
    (d / "tables").mkdir(parents=True, exist_ok=True)
    (d / "roles").mkdir(exist_ok=True)
    write(sm / "definition.pbism", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
        "version": "4.2", "settings": {}}, indent=2))
    write(sm / ".platform", platform("SemanticModel"))
    write(d / "database.tmdl", "database\n\tcompatibilityLevel: 1600\n")

    order = list(TABLES) + ["DimDate", MEAS, "Compare By"]
    write(d / "model.tmdl", "model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n"
          "\tsourceQueryCulture: en-US\n\tdataAccessOptions\n\t\tlegacyRedirects\n\t\treturnErrorValuesAsNull\n\n"
          "annotation __PBI_TimeIntelligenceEnabled = 0\n\n"
          f"annotation PBI_QueryOrder = {json.dumps(['DataFolder'] + list(TABLES) + [MEAS])}\n\n"
          + "\n".join(f"ref table {q(t)}" for t in order) + "\n")
    folder = data_folder.replace('"', '')
    write(d / "expressions.tmdl",
          f'expression DataFolder = "{folder}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n\n'
          "\tannotation PBI_ResultType = Text\n")

    # CSV tables
    for table, cols in TABLES.items():
        blocks = [f"table {table}\n"]
        for c, t in cols:
            blocks.append(column_block(
                c, TMDL_TYPE[t], fmt=FORMATS.get((table, c), "dd-mm-yyyy" if t == "date" else ("0" if t == "int" else None)),
                hidden=c in HIDDEN.get(table, []),
                summarize="sum" if t in ("int", "dec") and c not in NO_SUM else "none",
                sort_by=SORT_BY.get((table, c)), source=c,
                is_key=(table == "DimStudent" and c == "StudentID")))
        for c, t, hid in EXTRA_M_COLUMNS.get(table, []):
            blocks.append(column_block(c, TMDL_TYPE[t], fmt="0", hidden=hid, source=c))
        for tb, name, dax, dtype, fmt, sort_by, hid in CALC_COLUMNS:
            if tb == table:
                blocks.append(column_block(name, dtype, fmt=fmt, hidden=hid, sort_by=sort_by, expr=dax))
        blocks.append(tmdl_expr(f"\tpartition {table} = m\n\t\tmode: import\n\t\tsource", m_query(table, cols), 1))
        write(d / "tables" / f"{table}.tmdl", "\n".join(blocks) + "\n")

    # DimDate (calculated table, marked as date table)
    blocks = ["table DimDate\n\tdataCategory: Time\n"]
    for c, dtype, fmt, sort_by, hid in DIMDATE_COLS:
        blocks.append(column_block(c, dtype, fmt=fmt, hidden=hid, sort_by=sort_by, source=f"[{c}]",
                                   is_key=(c == "Date")))
    blocks.append("\tpartition DimDate = calculated\n\t\tmode: import\n\t\tsource =\n" + indent(DIMDATE_DAX, 4))
    write(d / "tables" / "DimDate.tmdl", "\n".join(blocks) + "\n")

    # Measure table
    blocks = [f"table {MEAS}\n"]
    for name, dax, fmt, folder_ in MEASURES:
        lines = [tmdl_expr(f"\tmeasure {q(name)}", dax, 1)]
        if fmt:
            lines.append(f"\t\tformatString: {fmt}")
        lines.append(f"\t\tdisplayFolder: {folder_}\n")
        blocks.append("\n".join(lines))
    blocks.append(column_block("Placeholder", "string", hidden=True, source="Placeholder"))
    blocks.append(f"\tpartition {MEAS} = m\n\t\tmode: import\n\t\tsource = #table(type table [Placeholder = text], {{}})\n")
    write(d / "tables" / f"{MEAS}.tmdl", "\n".join(blocks) + "\n")

    # Field parameter (Lab 12)
    write(d / "tables" / "Compare By.tmdl", """table 'Compare By'

	column 'Compare By'
		dataType: string
		summarizeBy: none
		sourceColumn: [Value1]
		sortByColumn: 'Compare By Order'

		relatedColumnDetails
			groupByColumn: 'Compare By Fields'

		annotation SummarizationSetBy = Automatic

	column 'Compare By Fields'
		dataType: string
		isHidden
		summarizeBy: none
		sourceColumn: [Value2]
		sortByColumn: 'Compare By Order'

		extendedProperty ParameterMetadata =
				{
				  "version": 3,
				  "kind": 2
				}

		annotation SummarizationSetBy = Automatic

	column 'Compare By Order'
		dataType: int64
		isHidden
		formatString: 0
		summarizeBy: sum
		sourceColumn: [Value3]

		annotation SummarizationSetBy = Automatic

	partition 'Compare By' = calculated
		mode: import
		source =
				{
				    ("Gender", NAMEOF('DimStudent'[Gender]), 0),
				    ("Residence", NAMEOF('DimStudent'[Residence]), 1),
				    ("School Medium", NAMEOF('DimStudent'[SchoolMedium]), 2)
				}

	annotation PBI_Id = 8d6f2e1c4b7a4e5f9c3d2a1b0e9f8a7c
""")

    # Relationships
    rels = []
    for one, many in RELATIONSHIPS:
        rid = uuid.uuid5(uuid.NAMESPACE_URL, f"ssa/{many}->{one}")
        mt, mc = many.split(".")
        ot, oc = one.split(".")
        rels.append(f"relationship {rid}\n\tfromColumn: {q(mt)}.{q(mc)}\n\ttoColumn: {q(ot)}.{q(oc)}\n")
    write(d / "relationships.tmdl", "\n".join(rels))

    # Row-level security (Lab 14)
    for dept in DEPTS:
        write(d / "roles" / f"HOD_{dept}.tmdl",
              f"role HOD_{dept}\n\tmodelPermission: read\n\n\ttablePermission DimDepartment = [DeptCode] = \"{dept}\"\n")


# =============================================================================
# 2. REPORT (PBIR)
# =============================================================================
def lit(v):
    if isinstance(v, bool):
        s = "true" if v else "false"
    elif isinstance(v, int):
        s = f"{v}L"
    elif isinstance(v, float):
        s = f"{v:g}D"          # Desktop writes 12D / 0.75D, not 12.0D
    else:
        s = "'" + str(v).replace("'", "''") + "'"
    return {"expr": {"Literal": {"Value": s}}}


def color(hexv):
    return {"solid": {"color": lit(hexv)}}


def color_by(measure):
    return {"solid": {"color": {"expr": meas(measure)}}}


def col(t, c):
    return {"Column": {"Expression": {"SourceRef": {"Entity": t}}, "Property": c}}


def meas(m):
    return {"Measure": {"Expression": {"SourceRef": {"Entity": MEAS}}, "Property": m}}


def first(t, c):
    """'First' of a text column (Min aggregation)."""
    return {"Aggregation": {"Expression": col(t, c), "Function": 3}}


def qref(f):
    if "Column" in f:
        return f'{f["Column"]["Expression"]["SourceRef"]["Entity"]}.{f["Column"]["Property"]}'
    if "Measure" in f:
        return f'{MEAS}.{f["Measure"]["Property"]}'
    inner = f["Aggregation"]["Expression"]["Column"]
    return f'Min({inner["Expression"]["SourceRef"]["Entity"]}.{inner["Property"]})'


def native(f):
    if "Aggregation" in f:
        return "First " + f["Aggregation"]["Expression"]["Column"]["Property"]
    return (f.get("Column") or f.get("Measure"))["Property"]


def proj(f, label=None):
    p = {"field": f, "queryRef": qref(f), "nativeQueryRef": native(f)}
    if label:
        p["displayName"] = label
    return p


def wildcard(metadata):
    return {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": metadata}


def cat_selector(t, c, value):
    return {"data": [{"scopeId": {"Comparison": {"ComparisonKind": 0, "Left": col(t, c),
                                                 "Right": {"Literal": {"Value": f"'{value}'"}}}}}]}


def in_filter(name, t, c, values):
    return {"name": name, "field": col(t, c), "type": "Categorical",
            "filter": {"Version": 2, "From": [{"Name": "s", "Entity": t, "Type": 0}],
                       "Where": [{"Condition": {"In": {
                           "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "s"}}, "Property": c}}],
                           "Values": [[{"Literal": {"Value": f"'{v}'"}}] for v in values]}}}]}}


def topn_filter(name, t, c, measure, n, bottom=True):
    return {"name": name, "field": col(t, c), "type": "TopN",
            "filter": {"Version": 2,
                       "From": [{"Name": "subquery", "Expression": {"Subquery": {"Query": {
                           "Version": 2,
                           "From": [{"Name": "d", "Entity": t, "Type": 0}, {"Name": "m", "Entity": MEAS, "Type": 0}],
                           "Select": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": c},
                                       "Name": "field"}],
                           "OrderBy": [{"Direction": 1 if bottom else 2, "Expression": {"Measure": {
                               "Expression": {"SourceRef": {"Source": "m"}}, "Property": measure}}}],
                           "Top": n}}}, "Type": 2},
                                {"Name": "d", "Entity": t, "Type": 0}],
                       "Where": [{"Condition": {"In": {
                           "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": c}}],
                           "Table": {"SourceRef": {"Source": "subquery"}}}}}]}}


def small_table(value_rules=None, size=9.0):
    """Table formatting: 9 pt text plus optional per-column rules for the 'values' object."""
    return {"columnHeaders": [{"properties": {"fontSize": lit(size)}}],
            "values": [{"properties": {"fontSize": lit(size)}}] + (value_rules or [])}


def refline(value, label, sel="1"):
    return {"properties": {"show": lit(True), "value": lit(float(value)), "lineColor": color(RED),
                           "style": lit("dashed"), "transparency": lit(0.0), "displayName": lit(label),
                           "dataLabelShow": lit(True)}, "selector": {"id": sel}}


class Page:
    def __init__(self, pid, title):
        self.id, self.title, self.visuals, self.z = pid, title, [], 0
        self.interactions, self.extra = [], {}

    def add(self, name, vtype, x, y, w, h, roles=None, objects=None, vco=None, filters=None, sort=None,
            title=None, field_params=None):
        self.z += 1000
        v = {"visualType": vtype}
        if roles:
            qs = {}
            for role, fields in roles.items():
                qs[role] = {"projections": [proj(*f) if isinstance(f, tuple) else proj(f) for f in fields]}
            if field_params:
                for role, fp in field_params.items():
                    qs[role]["fieldParameters"] = [{"parameterExpr": fp, "index": 0, "length": 1}]
            v["query"] = {"queryState": qs}
            if sort:
                v["query"]["sortDefinition"] = {"sort": [{"field": f, "direction": d} for f, d in sort],
                                                "isDefaultSort": False}
        if objects:
            v["objects"] = objects
        vc = dict(vco or {})
        if title is not None:
            vc.setdefault("title", [{"properties": {"show": lit(True), "text": lit(title)}}])
        elif vtype not in ("textbox", "shape", "actionButton", "image"):
            vc.setdefault("title", [{"properties": {"show": lit(False)}}])
        if vc:
            v["visualContainerObjects"] = vc
        if vtype not in ("textbox", "shape", "actionButton", "image"):
            v["drillFilterOtherVisuals"] = True
        container = {"$schema": VC_SCHEMA, "name": name,
                     "position": {"x": x, "y": y, "z": self.z, "height": h, "width": w, "tabOrder": self.z},
                     "visual": v}
        if filters:
            container["filterConfig"] = {"filters": filters}
        self.visuals.append(container)
        return name

    # ---- building blocks --------------------------------------------------------
    def chrome_off(self):
        return {"background": [{"properties": {"show": lit(False)}}],
                "border": [{"properties": {"show": lit(False)}}],
                "dropShadow": [{"properties": {"show": lit(False)}}]}

    def shape(self, name, x, y, w, h, fill):
        return self.add(name, "shape", x, y, w, h, objects={
            "shape": [{"properties": {"tileShape": lit("rectangle")}}],
            "fill": [{"properties": {"fillColor": color(fill), "transparency": lit(0.0)}, "selector": {"id": "default"}}],
            "outline": [{"properties": {"show": lit(False)}}]}, vco=self.chrome_off())

    def text(self, name, x, y, w, h, paragraphs, chrome=False):
        """paragraphs: list of (text, size_pt, bold, colour)."""
        paras = [{"textRuns": [{"value": t, "textStyle": {"fontSize": f"{s}pt", "fontWeight": "bold" if b else "normal",
                                                          "color": c, "fontFamily": "Segoe UI"}}]}
                 for t, s, b, c in paragraphs]
        return self.add(name, "textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": paras}}]},
                        vco=None if chrome else self.chrome_off())

    def button(self, name, x, y, w, h, text, link_type, target=None, fill=NAVY, font=None, size=11.0,
               hover=NAVY_HOVER, transparent=False, icon=None, align="left"):
        link = {"show": lit(True), "type": lit(link_type)}
        if target:
            link["navigationSection"] = lit(target)
        alpha = lit(100.0 if transparent else 0.0)
        objects = {
            "icon": [{"properties": {"shapeType": lit(icon or "blank")}, "selector": {"id": "default"}}],
            # Desktop reads each object's state-less "show" toggle; the per-state entries hold the styling.
            "outline": [{"properties": {"show": lit(False)}, "selector": {"id": "default"}},
                        {"properties": {"show": lit(False)}}],
            "fill": [{"properties": {"show": lit(True), "fillColor": color(fill), "transparency": alpha},
                      "selector": {"id": "default"}},
                     {"properties": {"show": lit(True), "fillColor": color(hover), "transparency": alpha},
                      "selector": {"id": "hover"}},
                     {"properties": {"show": lit(True)}}],
        }
        if text:
            objects["text"] = [{"properties": {"show": lit(True), "text": lit(text), "fontColor": color(font or "#FFFFFF"),
                                               "fontSize": lit(size), "horizontalAlignment": lit(align)},
                                "selector": {"id": "default"}},
                               {"properties": {"show": lit(True)}}]      # state-less toggle, as Desktop writes it
        vco = self.chrome_off()
        vco["visualLink"] = [{"properties": link}]
        return self.add(name, "actionButton", x, y, w, h, objects=objects, vco=vco)

    def card(self, name, x, y, w, h, measure, label=None, colour_measure=None, size=22.0):
        labels = {"fontSize": lit(size)}
        if colour_measure:
            labels["color"] = color_by(colour_measure)
        return self.add(name, "card", x, y, w, h, roles={"Values": [(measure, label)]},
                        objects={"labels": [{"properties": labels}],
                                 "categoryLabels": [{"properties": {"show": lit(True), "fontSize": lit(10.0)}}]})

    def slicer(self, name, x, y, w, h, field, label, mode="Dropdown", selected=None):
        objects = {"data": [{"properties": {"mode": lit(mode)}}],
                   "header": [{"properties": {"show": lit(True), "fontSize": lit(9.0)}}]}
        if selected:
            t = field["Column"]["Expression"]["SourceRef"]["Entity"]
            c = field["Column"]["Property"]
            objects["general"] = [{"properties": {"filter": {"filter": in_filter("x", t, c, selected)["filter"]}}}]
        return self.add(name, "slicer", x, y, w, h, roles={"Values": [(field, label)]}, objects=objects)

    def no_filter(self, source, targets):
        for t in targets:
            self.interactions.append({"source": source, "target": t, "type": "NoFilter"})


PAGES = [("p1_home", "Home"), ("p2_overview", "Executive Overview"), ("p3_department", "Department & Course"),
         ("p4_attendance", "Attendance & Engagement"), ("p5_at_risk", "At-Risk Students"),
         ("p6_demographics", "Demographics"), ("p7_student360", "Student 360")]
NAV_LABEL = {"p4_attendance": "Attendance"}   # short labels where the page name is too long for the pane
NAV_W, X0, XR = 176, 192, 1264      # navigation width, content left / right edge
CW = XR - X0                        # content width 1072
G = 12                              # gutter


def nav_pane(p: Page):
    p.shape("navBackground", 0, 0, NAV_W, 720, NAVY)
    p.text("navTitle", 8, 14, NAV_W - 16, 64, [("Student Success", 14, True, "#FFFFFF"),
                                               ("Analytics", 14, True, "#F2C14E")])
    y = 96
    for pid, title in PAGES[:-1]:                     # Student 360 is a hidden drill-through page
        current = pid == p.id
        p.button(f"nav_{pid}", 8, y, NAV_W - 16, 38, NAV_LABEL.get(pid, title), "PageNavigation", target=pid,
                 fill=BLUE if current else NAVY, hover=BLUE if current else NAVY_HOVER, size=10.0)
        y += 44
    p.button("navClearSlicers", 8, 660, NAV_W - 16, 38, "Clear all slicers", "ClearAllSlicers",
             fill=NAVY_HOVER, size=10.0, align="center")


def header(p: Page, subtitle):
    p.text("pageHeader", X0, 8, 420, 60, [(p.title, 18, True, DARK), (subtitle, 10, False, GREY)])


def slicer_row(p: Page, specs, x_start=None):
    """specs: list of (name, field, label[, mode, selected])"""
    n = len(specs)
    x_start = x_start or max(X0 + 432, XR - n * 150 - (n - 1) * G)
    w = (XR - x_start - (n - 1) * G) // n
    for i, s in enumerate(specs):
        p.slicer(s[0], x_start + i * (w + G), 10, w, 56, s[1], s[2], *s[3:])


def card_row(p: Page, specs, y=76, h=92):
    n = len(specs)
    w = (CW - (n - 1) * G) // n
    names = []
    for i, s in enumerate(specs):
        x = X0 + i * (w + G)
        names.append(p.card(f"card{i + 1}", x, y, w, h, *s))
    return names, w


def build_pages():
    pages = {pid: Page(pid, t) for pid, t in PAGES}
    dept = col("DimDepartment", "DeptCode")
    sem = col("DimSemester", "SemesterName")

    # ---------------------------------------------------------------- Page 1: Home
    p = pages["p1_home"]
    nav_pane(p)
    p.shape("banner", X0, 16, CW, 100, NAVY)
    p.text("bannerText", X0 + 16, 24, CW - 32, 88, [
        ("Student Success Analytics", 24, True, "#FFFFFF"),
        ("A data-driven view of academic performance · B.Tech batch 2024 · 4 semesters · 5 departments",
         12, False, "#DCE8FA")])
    w = (CW - 3 * G) // 4
    for i, (m, label) in enumerate([("Total Students", "Students"), ("Departments", "Departments"),
                                    ("Courses", "Courses"), ("Subject Attempts", "Result records")]):
        p.card(f"homeCard{i + 1}", X0 + i * (w + G), 132, w, 92, meas(m), label)
    tiles = [("p2_overview", "Executive Overview", "KPIs, SGPA trend by department, grade distribution"),
             ("p3_department", "Department & Course", "Department scorecard, SGPA heat map, hardest subjects"),
             ("p4_attendance", "Attendance & Engagement", "75% rule, attendance vs CGPA, assignment discipline"),
             ("p5_at_risk", "At-Risk Students", "Early-warning risk score and action list"),
             ("p6_demographics", "Demographics", "Background factors vs CGPA (for support, not labels)"),
             ("p5_at_risk", "Student 360", "Right-click a student → Drill through → Student 360")]
    tw, th = (CW - 2 * G) // 3, 150
    for i, (target, t, desc) in enumerate(tiles):
        x, y = X0 + (i % 3) * (tw + G), 240 + (i // 3) * (th + G)
        p.text(f"tileText{i + 1}", x, y, tw, th, [(t, 16, True, BLUE), (desc, 11, False, GREY),
                                                 ("Open →", 10, True, NAVY)], chrome=True)
        p.button(f"tileLink{i + 1}", x, y, tw, th, "", "PageNavigation", target=target, transparent=True)
    p.text("howToUse", X0, 568, CW, 136, [
        ("How to use this report", 12, True, DARK),
        ("• Use the navigation pane on the left (Ctrl + click in Power BI Desktop).", 10, False, GREY),
        ("• Slicers at the top of each page filter that page; 'Clear all slicers' resets them.", 10, False, GREY),
        ("• Right-click any student (At-Risk table or scatter chart) → Drill through → Student 360.", 10, False, GREY),
        ("• Data is synthetic but realistic: 300 students, 160 courses, 9,600 results, 38,400 attendance rows.",
         10, False, GREY)], chrome=True)

    # ---------------------------------------------------------------- Page 2: Executive Overview
    p = pages["p2_overview"]
    nav_pane(p)
    p.card("pageTitle", X0, 8, 420, 60, meas("Page Title"), size=13.0)
    p.visuals[-1]["visual"]["objects"]["categoryLabels"] = [{"properties": {"show": lit(False)}}]
    slicer_row(p, [("slDept", dept, "Department"), ("slSem", sem, "Semester"),
                   ("slSection", col("DimStudent", "Section"), "Section"),
                   ("slGender", col("DimStudent", "Gender"), "Gender")])
    names, cw_ = card_row(p, [(meas("Total Students"), "Students"), (meas("Avg CGPA"), "Avg CGPA"),
                              (meas("Pass %"), "Pass %"), (meas("Backlog Count"), "Backlogs"),
                              (meas("Attendance %"), "Attendance %"),
                              (meas("High Risk Students"), "High-risk students", "High Risk Colour")])
    p.shape("highRiskAccent", X0 + 5 * (cw_ + G), 76, 6, 92, RED)
    p.add("trendLine", "lineChart", X0, 180, 652, 256,
          roles={"Category": [sem], "Y": [meas("GPA")], "Series": [dept]},
          objects={"valueAxis": [{"properties": {"start": lit(6.0), "end": lit(8.0)}}],
                   "lineStyles": [{"properties": {"showMarker": lit(True)}}],
                   "legend": [{"properties": {"show": lit(True), "position": lit("Top")}}]},
          sort=[(sem, "Ascending")], title="SGPA trend by semester and department")
    p.add("passByDept", "clusteredColumnChart", X0 + 664, 180, 408, 256,
          roles={"Category": [dept], "Y": [meas("Pass %")], "Tooltips": [meas("Backlog Count")]},
          objects={"valueAxis": [{"properties": {"start": lit(0.8), "end": lit(1.0)}}],
                   "labels": [{"properties": {"show": lit(True)}}]},
          sort=[(meas("Pass %"), "Descending")], title="Pass % by department")
    grade = col("DimGrade", "Grade")
    p.add("gradeDist", "clusteredColumnChart", X0, 448, 530, 256,
          roles={"Category": [grade], "Y": [(meas("Subject Attempts"), "Results")]},
          objects={"labels": [{"properties": {"show": lit(True)}}],
                   "dataPoint": [{"properties": {"fill": color(RED)}, "selector": cat_selector("DimGrade", "Grade", g)}
                                 for g in ("F", "Ab")]},
          sort=[(grade, "Ascending")], title="Grade distribution (all subject results)")
    cls = col("DimStudent", "CGPA Class")
    p.add("cgpaClass", "clusteredBarChart", X0 + 542, 448, 530, 256,
          roles={"Category": [cls], "Y": [(meas("Total Students"), "Students")]},
          objects={"labels": [{"properties": {"show": lit(True)}}]},
          sort=[(cls, "Ascending")], title="Students by CGPA class")
    p.no_filter("slSem", ["trendLine"])

    # ---------------------------------------------------------------- Page 3: Department & Course
    p = pages["p3_department"]
    nav_pane(p)
    header(p, "Which departments and subjects need attention?")
    ctype = col("DimCourse", "CourseType")
    slicer_row(p, [("slDept", dept, "Department"), ("slSem", sem, "Semester"), ("slType", ctype, "Course type")])
    p.add("scorecard", "tableEx", X0, 76, 652, 220,
          roles={"Values": [dept, (meas("Total Students"), "Students"), meas("Avg CGPA"), meas("Pass %"),
                            meas("Attendance %"), meas("All-Clear %"), (meas("Backlog Count"), "Backlogs"),
                            (meas("High Risk Students"), "High risk")]},
          objects=small_table([{"properties": {"fontColor": color_by("High Risk Colour")},
                               "selector": wildcard(f"{MEAS}.High Risk Students")}]),
          sort=[(meas("Avg CGPA"), "Descending")], title="Department scorecard")
    p.add("gpaHeatmap", "pivotTable", X0 + 664, 76, 408, 220,
          roles={"Rows": [dept], "Columns": [sem], "Values": [(meas("GPA"), "SGPA")]},
          objects={"subTotals": [{"properties": {"rowSubtotals": lit(False), "columnSubtotals": lit(False)}}],
                   "values": [{"properties": {"backColor": {"solid": {"color": {"expr": {"FillRule": {
                       "Input": meas("GPA"),
                       "FillRule": {"linearGradient2": {
                           "min": {"color": {"Literal": {"Value": "'#E6F0FD'"}}},
                           "max": {"color": {"Literal": {"Value": "'#5B9FEA'"}}},
                           "nullColoringStrategy": {"strategy": {"Literal": {"Value": "'asZero'"}}}}}}}}}}},
                       "selector": wildcard(f"{MEAS}.GPA")}]},
          title="SGPA heat map (department × semester)")
    p.add("hardest", "tableEx", X0, 308, 736, 396,
          roles={"Values": [(col("DimCourse", "CourseID"), "Course ID"), (col("DimCourse", "CourseName"), "Course"),
                            (dept, "Dept"), (sem, "Sem"), (col("DimFaculty", "FacultyName"), "Faculty"),
                            meas("Pass %"), meas("Avg Marks"), (meas("Backlog Count"), "Backlogs")]},
          objects=small_table(),
          filters=[in_filter("fTheory", "DimCourse", "CourseType", ["Theory"]),
                   topn_filter("fBottom10", "DimCourse", "CourseID", "Difficulty Order", 10, bottom=True)],
          sort=[(meas("Pass %"), "Ascending")], title="10 hardest theory subjects (lowest pass %)")
    rx, rw = X0 + 748, CW - 748
    cw2 = (rw - G) // 2
    p.card("theoryPass", rx, 308, cw2, 92, meas("Pass %"), "Theory pass %")
    p.visuals[-1]["filterConfig"] = {"filters": [in_filter("fT", "DimCourse", "CourseType", ["Theory"])]}
    p.card("labPass", rx + cw2 + G, 308, cw2, 92, meas("Pass %"), "Lab pass %")
    p.visuals[-1]["filterConfig"] = {"filters": [in_filter("fL", "DimCourse", "CourseType", ["Lab"])]}
    p.add("firstYear", "clusteredBarChart", rx, 412, rw, 292,
          roles={"Category": [col("DimCourse", "CourseName")], "Y": [meas("Pass %")]},
          objects={"valueAxis": [{"properties": {"start": lit(0.8), "end": lit(1.0)}}],
                   "labels": [{"properties": {"show": lit(True)}}]},
          filters=[in_filter("fSem", "DimSemester", "SemesterName", ["I-I", "I-II"]),
                   in_filter("fTheory", "DimCourse", "CourseType", ["Theory"])],
          sort=[(meas("Pass %"), "Ascending")], title="First-year theory subjects")

    # ---------------------------------------------------------------- Page 4: Attendance & Engagement
    p = pages["p4_attendance"]
    nav_pane(p)
    header(p, "Does attendance drive results? Are assignments submitted on time?")
    slicer_row(p, [("slDept", dept, "Department"), ("slSem", sem, "Semester"),
                   ("slRes", col("DimStudent", "Residence"), "Residence")])
    names, cw_ = card_row(p, [(meas("Attendance %"), "Attendance %"),
                              (meas("Students Below 75%"), "Students below 75%"),
                              (meas("Submission %"), "Submission %"), (meas("On-Time %"), "On-time %")])
    p.shape("below75Accent", X0 + cw_ + G, 76, 6, 92, RED)
    my = col("DimDate", "Month-Year")
    p.add("attTrend", "lineChart", X0, 180, 652, 256,
          roles={"Category": [my], "Y": [meas("Attendance %")]},
          objects={"valueAxis": [{"properties": {"start": lit(0.7), "end": lit(0.9)}}],
                   "categoryAxis": [{"properties": {"axisType": lit("Categorical")}}],
                   "lineStyles": [{"properties": {"showMarker": lit(True)}}],
                   "y1AxisReferenceLine": [refline(0.75, "75% eligibility rule")]},
          sort=[(my, "Ascending")], title="Monthly attendance %")
    status = col("FactAssignments", "Status")
    p.add("assignDonut", "donutChart", X0 + 664, 180, 408, 256,
          roles={"Category": [status], "Y": [(meas("Assignments Total"), "Assignments")]},
          objects={"dataPoint": [{"properties": {"fill": color(c)},
                                  "selector": cat_selector("FactAssignments", "Status", s)}
                                 for s, c in (("On Time", BLUE), ("Late", "#F2A600"), ("Not Submitted", RED))],
                   "labels": [{"properties": {"show": lit(True), "labelStyle": lit("Category, percent of total")}}]},
          title="Assignment submission status")
    p.add("attScatter", "scatterChart", X0, 448, 652, 256,
          roles={"Category": [col("DimStudent", "StudentID")], "X": [meas("Attendance %")], "Y": [meas("CGPA")],
                 "Tooltips": [(first("DimStudent", "StudentName"), "Student"), (first("DimDepartment", "DeptCode"), "Dept")]},
          objects={"xAxisReferenceLine": [refline(0.75, "75%")], "y1AxisReferenceLine": [refline(6, "CGPA 6")],
                   "markers": [{"properties": {"markerSize": lit(6.0)}}]},
          title="Attendance % vs CGPA (one dot per student)")
    band = col("DimStudent", "Attendance Band")
    p.add("bandCgpa", "clusteredColumnChart", X0 + 664, 448, 408, 256,
          roles={"Category": [band], "Y": [meas("Avg CGPA")], "Tooltips": [(meas("Total Students"), "Students")]},
          objects={"valueAxis": [{"properties": {"start": lit(0.0), "end": lit(10.0)}}],
                   "labels": [{"properties": {"show": lit(True)}}]},
          sort=[(band, "Ascending")], title="Avg CGPA by attendance band")

    # ---------------------------------------------------------------- Page 5: At-Risk Students
    p = pages["p5_at_risk"]
    nav_pane(p)
    header(p, "Early-warning list for mentors – right-click a student to drill through")
    risk = col("DimStudent", "Risk Category")
    slicer_row(p, [("slDept", dept, "Department"),
                   ("slRisk", risk, "Risk category", "Dropdown", ["High", "Medium"]),
                   ("slSection", col("DimStudent", "Section"), "Section")])
    names, _ = card_row(p, [(meas("High Risk Students"), "High risk"), (meas("Medium Risk Students"), "Medium risk"),
                            (meas("Low Risk Students"), "Low risk"), (meas("At-Risk %"), "At-risk % (High + Medium)")])
    p.add("riskByDept", "barChart", X0, 180, 320, 524,
          roles={"Category": [dept], "Y": [(meas("Total Students"), "Students")], "Series": [risk]},
          objects={"labels": [{"properties": {"show": lit(True)}}],
                   "dataPoint": [{"properties": {"fill": color(c)}, "selector": cat_selector("DimStudent", "Risk Category", r)}
                                 for r, c in (("High", RED), ("Medium", AMBER), ("Low", GREEN))],
                   "legend": [{"properties": {"show": lit(True), "position": lit("Top")}}]},
          title="Risk mix by department")
    ds = "DimStudent"
    p.add("actionList", "tableEx", X0 + 332, 180, CW - 332, 400,
          roles={"Values": [(col(ds, "StudentID"), "Roll no"), (col(ds, "StudentName"), "Name"), (dept, "Dept"),
                            (col(ds, "Student CGPA"), "CGPA"), (col(ds, "Student Attendance %"), "Attend."),
                            (col(ds, "Student Backlogs"), "Backlogs"), (col(ds, "Student Submission %"), "Submit."),
                            (col(ds, "Risk Score"), "Score"), (risk, "Risk")]},
          objects=small_table([
              {"properties": {"fontColor": color_by("Risk Colour")}, "selector": wildcard(f"{ds}.Risk Category")},
              {"properties": {"fontColor": color_by("CGPA Colour")}, "selector": wildcard(f"{ds}.Student CGPA")},
              {"properties": {"fontColor": color_by("Attendance Colour")},
               "selector": wildcard(f"{ds}.Student Attendance %")},
              {"properties": {"fontColor": color_by("Backlog Colour")}, "selector": wildcard(f"{ds}.Student Backlogs")}]),
          sort=[(col(ds, "Risk Score"), "Descending")], title="Action list (sorted by risk score)")
    p.text("riskRules", X0 + 332, 592, CW - 332, 112, [
        ("How the risk score works (0–100)", 11, True, DARK),
        ("CGPA < 6 → +35 · Attendance < 75% → +30 · 3 or more backlogs → +25 · Submission < 70% → +10", 10, False, GREY),
        ("High ≥ 70 · Medium 30–69 · Low < 30. The score is transparent so mentors can explain it to students.",
         10, False, GREY)], chrome=True)
    p.no_filter("slRisk", names + ["riskByDept"])

    # ---------------------------------------------------------------- Page 6: Demographics
    p = pages["p6_demographics"]
    nav_pane(p)
    header(p, "Background factors vs CGPA – use for support, never to label students")
    slicer_row(p, [("slDept", dept, "Department"), ("slCat", col(ds, "Category"), "Category"),
                   ("slDistrict", col(ds, "HomeDistrict"), "Home district"),
                   ("slCompare", col("Compare By", "Compare By"), "Compare by", "Dropdown")], x_start=X0 + 432)
    tw, h1, h2 = (CW - 2 * G) // 3, 300, 312
    y1, y2 = 76, 76 + 300 + G
    xs = [X0 + i * (tw + G) for i in range(3)]
    ib = col(ds, "Intermediate Band")
    p.add("interBand", "clusteredColumnChart", xs[0], y1, tw, h1,
          roles={"Category": [ib], "Y": [meas("Avg CGPA")], "Tooltips": [(meas("Total Students"), "Students")]},
          objects={"valueAxis": [{"properties": {"start": lit(0.0), "end": lit(10.0)}}],
                   "labels": [{"properties": {"show": lit(True)}}]},
          sort=[(ib, "Ascending")], title="Avg CGPA by Intermediate %")
    p.add("admission", "clusteredBarChart", xs[1], y1, tw, h1,
          roles={"Category": [col(ds, "AdmissionType")], "Y": [meas("Avg CGPA")]},
          objects={"valueAxis": [{"properties": {"start": lit(0.0), "end": lit(10.0)}}],
                   "labels": [{"properties": {"show": lit(True)}}]},
          title="Avg CGPA by admission type")
    inc = col(ds, "ParentIncomeBand")
    p.add("income", "clusteredColumnChart", xs[2], y1, tw, h1,
          roles={"Category": [inc], "Y": [meas("Avg CGPA")]},
          objects={"valueAxis": [{"properties": {"start": lit(0.0), "end": lit(10.0)}}],
                   "labels": [{"properties": {"show": lit(True)}}]},
          sort=[(inc, "Ascending")], title="Avg CGPA by parent income band")
    p.add("compareBy", "clusteredBarChart", xs[0], y2, tw, h2,
          roles={"Category": [col(ds, "Gender")], "Y": [meas("Avg CGPA")]},
          field_params={"Category": col("Compare By", "Compare By")},
          objects={"valueAxis": [{"properties": {"start": lit(0.0), "end": lit(10.0)}}],
                   "labels": [{"properties": {"show": lit(True)}}]},
          title="Avg CGPA by selected attribute (Compare by slicer)")
    p.add("category", "clusteredColumnChart", xs[1], y2, tw, h2,
          roles={"Category": [col(ds, "Category")], "Y": [(meas("Total Students"), "Students")],
                 "Tooltips": [meas("Avg CGPA")]},
          objects={"labels": [{"properties": {"show": lit(True)}}]},
          sort=[(meas("Total Students"), "Descending")], title="Students by category")
    p.text("insights", xs[2], y2, tw, h2, [
        ("Reading this page", 12, True, DARK),
        ("• Higher Intermediate % goes with higher CGPA, but every band has strong and weak students.", 10, False, GREY),
        ("• Differences by income or category are small compared with the effect of attendance.", 10, False, GREY),
        ("• Use these factors to allocate support (bridge courses, scholarships, mentoring), never to predict or "
         "label an individual student.", 10, False, GREY)], chrome=True)

    # ---------------------------------------------------------------- Page 7: Student 360 (drill-through)
    p = pages["p7_student360"]
    nav_pane(p)
    p.button("backButton", X0, 14, 44, 44, "", "Back", fill="#FFFFFF", hover="#E6F0FD", icon="back")
    p.card("studentTitle", X0 + 56, 8, 600, 60, meas("Student Title"), size=18.0)
    p.visuals[-1]["visual"]["objects"]["categoryLabels"] = [{"properties": {"show": lit(False)}}]
    p.card("riskBadge", XR - 200, 4, 200, 72, first(ds, "Risk Category"), "Risk category", "Risk Colour", 14.0)
    p.add("profile", "multiRowCard", X0, 76, 260, 628,
          roles={"Values": [(first(ds, "Gender"), "Gender"), (first(ds, "AdmissionType"), "Admission"),
                            (first(ds, "IntermediatePct"), "Intermediate %"), (first(ds, "Residence"), "Residence"),
                            (first(ds, "HomeDistrict"), "Home district"), (first("DimDepartment", "DeptCode"), "Department"),
                            (first(ds, "Section"), "Section")]},
          title="Profile")
    x1, wr = X0 + 272, CW - 272
    cw5 = (wr - 4 * G) // 5
    for i, (m, label, cm) in enumerate([("CGPA", "CGPA", "CGPA Colour"), ("Dept Rank", "Rank in department", None),
                                        ("Attendance %", "Attendance %", "Attendance Colour"),
                                        ("Backlog Count", "Backlogs", "Backlog Colour"),
                                        ("Submission %", "Submission %", None)]):
        p.card(f"s360Card{i + 1}", x1 + i * (cw5 + G), 76, cw5, 92, meas(m), label, cm)
    hw = (wr - G) // 2
    p.add("gpaVsDept", "lineChart", x1, 180, hw, 256,
          roles={"Category": [sem], "Y": [(meas("GPA"), "Student SGPA"), (meas("Dept Avg GPA"), "Department average")]},
          objects={"valueAxis": [{"properties": {"start": lit(0.0), "end": lit(10.0)}}],
                   "lineStyles": [{"properties": {"showMarker": lit(True)}},
                                  {"properties": {"lineStyle": lit("dashed")}, "selector": {"metadata": f"{MEAS}.Dept Avg GPA"}}],
                   "dataPoint": [{"properties": {"fill": color(GREY)}, "selector": {"metadata": f"{MEAS}.Dept Avg GPA"}}],
                   "legend": [{"properties": {"show": lit(True), "position": lit("Top")}}]},
          sort=[(sem, "Ascending")], title="SGPA vs department average")
    p.add("attBySem", "clusteredColumnChart", x1 + hw + G, 180, hw, 256,
          roles={"Category": [sem], "Y": [meas("Attendance %")]},
          objects={"labels": [{"properties": {"show": lit(True)}}],
                   "dataPoint": [{"properties": {"fill": color_by("Attendance Bar Colour")},
                                  "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}],
                   "y1AxisReferenceLine": [refline(0.75, "75%")]},
          sort=[(sem, "Ascending")], title="Attendance % by semester")
    fm = "FactMarks"
    tw1 = 450                                   # results table gets more room than the backlog list
    p.add("semResults", "tableEx", x1, 448, tw1, 256,
          roles={"Values": [(col("DimCourse", "CourseName"), "Course"), (col("DimCourse", "CourseType"), "Type"),
                            col("DimCourse", "Credits"), (col(fm, "TotalMarks"), "Marks"), grade, col(fm, "Result")]},
          objects=small_table([{"properties": {"fontColor": color_by("Result Colour")}, "selector": wildcard(f"{fm}.Result")}]),
          filters=[in_filter("fSem", "DimSemester", "SemesterName", ["II-II"])],
          title="Latest semester (II-II) results")
    p.add("backlogs", "tableEx", x1 + tw1 + G, 448, wr - tw1 - G, 256,
          roles={"Values": [(col("DimCourse", "CourseName"), "Course"), (sem, "Semester"),
                            (col(fm, "TotalMarks"), "Marks"), grade]},
          objects=small_table(),
          filters=[in_filter("fFail", fm, "Result", ["Fail"])],
          title="Backlog subjects")
    p.extra = {
        "filterConfig": {"filters": [{"name": "dtStudent", "field": col(ds, "StudentID"), "type": "Categorical",
                                      "howCreated": "Drillthrough"}]},
        "pageBinding": {"name": "dtStudent360", "type": "Drillthrough", "referenceScope": "Default",
                        "parameters": [{"name": "dtStudentParam", "boundFilter": "dtStudent",
                                        "fieldExpr": col(ds, "StudentID")}]},
        "visibility": "HiddenInViewMode"}
    return pages


def build_report(rp: Path):
    d = rp / "definition"
    write(rp / "definition.pbir", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
        "version": "4.0", "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}}, indent=2))
    write(rp / ".platform", platform("Report"))
    # themes
    base_src = find_base_theme()
    base_name = base_src.stem
    (rp / "StaticResources/SharedResources/BaseThemes").mkdir(parents=True, exist_ok=True)
    shutil.copy(base_src, rp / f"StaticResources/SharedResources/BaseThemes/{base_name}.json")
    (rp / "StaticResources/RegisteredResources").mkdir(parents=True, exist_ok=True)
    shutil.copy(ROOT / "theme/SSA_theme.json", rp / "StaticResources/RegisteredResources/SSA_theme.json")
    write(d / "version.json", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
        "version": "2.0.0"}, indent=2))
    write(d / "report.json", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.2.0/schema.json",
        "themeCollection": {
            "baseTheme": {"name": base_name, "reportVersionAtImport": {"visual": "2.6.0", "report": "3.1.0", "page": "2.3.0"},
                          "type": "SharedResources"},
            "customTheme": {"name": "SSA_theme.json", "reportVersionAtImport": {"visual": "2.6.0", "report": "3.1.0", "page": "2.3.0"},
                            "type": "RegisteredResources"}},
        "objects": {"outspacePane": [{"properties": {"expanded": lit(False)}}]},
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources",
             "items": [{"name": base_name, "path": f"BaseThemes/{base_name}.json", "type": "BaseTheme"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources",
             "items": [{"name": "SSA_theme.json", "path": "SSA_theme.json", "type": "CustomTheme"}]}],
        "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized",
                     "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True,
                     "useEnhancedTooltips": True, "useDefaultAggregateDisplayName": True}}, indent=2))
    pages = build_pages()
    write(d / "pages/pages.json", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.0.0/schema.json",
        "pageOrder": [pid for pid, _ in PAGES], "activePageName": "p1_home"}, indent=2))
    for pid, p in pages.items():
        page = {"$schema": PAGE_SCHEMA, "name": pid, "displayName": p.title, "displayOption": "FitToPage",
                "height": 720, "width": 1280, **p.extra}
        if p.interactions:
            page["visualInteractions"] = p.interactions
        write(d / f"pages/{pid}/page.json", json.dumps(page, indent=2, ensure_ascii=False))
        for v in p.visuals:
            write(d / f"pages/{pid}/visuals/{v['name']}/visual.json", json.dumps(v, indent=2, ensure_ascii=False))


# =============================================================================
# helpers
# =============================================================================
def write(path: Path, text: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8", newline="\n")


def clear_folder(folder: Path):
    """Delete generated files; keep a folder if Windows has it locked (e.g. a terminal open inside it)."""
    if not folder.exists():
        return
    for f in sorted(folder.rglob("*"), key=lambda x: len(x.parts), reverse=True):
        if f.is_file():
            f.unlink()
        else:
            try:
                f.rmdir()
            except OSError:
                pass


def platform(kind):
    return json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": kind, "displayName": NAME},
        "config": {"version": "2.0", "logicalId": str(uuid.uuid5(uuid.NAMESPACE_URL, f"ssa/{kind}"))}}, indent=2)


def find_base_theme():
    local = sorted((ROOT / "theme").glob("CY*.json"))
    if local:
        return local[-1]
    desk = Path(r"C:\Program Files\Microsoft Power BI Desktop\bin\WebView2Resources\minerva\sharedresources\BaseThemes")
    found = sorted(desk.glob("CY*.json"))
    if not found:
        raise SystemExit("No Power BI base theme found: copy a CY*SU*.json base theme into the theme/ folder.")
    return found[-1]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data-folder", default=r"C:\SSA\data", help="default value of the DataFolder parameter")
    ap.add_argument("--out", default=str(ROOT / "Power BI report"))
    args = ap.parse_args()
    out = Path(args.out)
    for sub in (f"{NAME}.SemanticModel/definition", f"{NAME}.Report/definition", f"{NAME}.Report/StaticResources"):
        clear_folder(out / sub)
    out.mkdir(parents=True, exist_ok=True)
    write(out / f"{NAME}.pbip", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
        "version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
        "settings": {"enableAutoRecovery": True}}, indent=2))
    build_model(out / f"{NAME}.SemanticModel", args.data_folder)
    build_report(out / f"{NAME}.Report")
    print(f"PBIP written to {out}")


if __name__ == "__main__":
    main()
