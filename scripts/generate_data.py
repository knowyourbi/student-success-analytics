"""
Student Success Analytics - realistic synthetic data generator
--------------------------------------------------------------
Generates the CSV files used in the Power BI mini project, plus
wireframes/data.js (aggregates shown in the HTML wireframes).

Run:  python scripts/generate_data.py
Uses only the Python standard library. Seeded, so output is reproducible.

Context modelled: B.Tech batch admitted 2024 (5 departments x 60 students),
semesters I-I, I-II, II-I, II-II completed. JNTU-style R22 grading:
internal 40 + external 60, pass = external >= 21 AND total >= 40.
"""
import csv, json, math, os, random, statistics, datetime as dt

random.seed(2024)
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data")
WF = os.path.join(ROOT, "wireframes")
os.makedirs(DATA, exist_ok=True)
os.makedirs(WF, exist_ok=True)


def clip(v, lo, hi):
    return max(lo, min(hi, v))


def write_csv(name, header, rows):
    with open(os.path.join(DATA, name), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)
    print(f"{name:28s} {len(rows):>7,d} rows")


# ------------------------------------------------------------------ departments
DEPTS = [
    # id, code, name, jntu code, HOD, block, est, female share, rank range
    ("D01", "CSE", "Computer Science and Engineering", "05", "Dr. K. Srinivasa Rao", "A Block", 2001, 0.45, (1500, 22000)),
    ("D02", "CSM", "CSE (Artificial Intelligence and Machine Learning)", "66", "Dr. P. Madhavi Latha", "A Block", 2020, 0.46, (3000, 30000)),
    ("D03", "ECE", "Electronics and Communication Engineering", "04", "Dr. V. Ramana Murthy", "B Block", 2001, 0.40, (8000, 45000)),
    ("D04", "EEE", "Electrical and Electronics Engineering", "02", "Dr. G. Sudhakar Reddy", "C Block", 2003, 0.33, (18000, 70000)),
    ("D05", "MECH", "Mechanical Engineering", "03", "Dr. S. Venkateswarlu", "D Block", 2003, 0.10, (25000, 95000)),
]
write_csv("DimDepartment.csv",
          ["DepartmentID", "DeptCode", "DepartmentName", "HODName", "Block", "Intake", "EstablishedYear"],
          [(d[0], d[1], d[2], d[4], d[5], 60, d[6]) for d in DEPTS])

# ------------------------------------------------------------------ semesters
SEMS = [
    # id, name, year, AY, start, end, exam start, result date, teaching months
    (1, "I-I", "I Year", "2024-25", dt.date(2024, 10, 1), dt.date(2025, 1, 31), dt.date(2025, 2, 10), dt.date(2025, 3, 20),
     [(2024, 10), (2024, 11), (2024, 12), (2025, 1)]),
    (2, "I-II", "I Year", "2024-25", dt.date(2025, 3, 1), dt.date(2025, 6, 30), dt.date(2025, 7, 7), dt.date(2025, 8, 14),
     [(2025, 3), (2025, 4), (2025, 5), (2025, 6)]),
    (3, "II-I", "II Year", "2025-26", dt.date(2025, 8, 1), dt.date(2025, 11, 30), dt.date(2025, 12, 8), dt.date(2026, 1, 22),
     [(2025, 8), (2025, 9), (2025, 10), (2025, 11)]),
    (4, "II-II", "II Year", "2025-26", dt.date(2026, 1, 5), dt.date(2026, 4, 30), dt.date(2026, 5, 11), dt.date(2026, 6, 18),
     [(2026, 1), (2026, 2), (2026, 3), (2026, 4)]),
]
write_csv("DimSemester.csv",
          ["SemesterID", "SemesterName", "YearOfStudy", "AcademicYear", "StartDate", "EndDate", "ExamStartDate", "ResultDate"],
          [(s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7]) for s in SEMS])

# ------------------------------------------------------------------ grades
GRADES = [("O", 10, 90, 100, 1, "Outstanding"), ("A+", 9, 80, 89, 2, "Excellent"), ("A", 8, 70, 79, 3, "Very Good"),
          ("B+", 7, 60, 69, 4, "Good"), ("B", 6, 50, 59, 5, "Above Average"), ("C", 5, 40, 49, 6, "Average"),
          ("F", 0, 0, 39, 7, "Fail"), ("Ab", 0, 0, 0, 8, "Absent")]
write_csv("DimGrade.csv", ["Grade", "GradePoint", "MinMarks", "MaxMarks", "SortOrder", "Remarks"], GRADES)


def grade_of(total):
    for g, gp, lo, hi, _, _ in GRADES[:6]:
        if total >= lo:
            return g, gp
    return "F", 0


# ------------------------------------------------------------------ courses
# (name, type, credits, category, difficulty offset)
SEM1 = [("Matrices and Calculus", "Theory", 4, "BS", -7), ("Applied Physics", "Theory", 4, "BS", -3),
        ("Programming for Problem Solving", "Theory", 3, "ES", -2), ("Basic Electrical Engineering", "Theory", 3, "ES", -2),
        ("English for Skill Enhancement", "Theory", 2, "HS", 6), ("Engineering Graphics", "Theory", 3, "ES", 0),
        ("Applied Physics Lab", "Lab", 1.5, "BS", 12), ("Programming for Problem Solving Lab", "Lab", 1.5, "ES", 11)]
SEM2 = [("Ordinary Differential Equations and Vector Calculus", "Theory", 4, "BS", -6), ("Engineering Chemistry", "Theory", 4, "BS", -1),
        ("Data Structures", "Theory", 3, "ES", -4), ("Basic Electronics Engineering", "Theory", 3, "ES", -2),
        ("Environmental Science", "Theory", 2, "HS", 7), ("Python Programming", "Theory", 3, "ES", 1),
        ("Engineering Chemistry Lab", "Lab", 1.5, "BS", 12), ("Data Structures Lab", "Lab", 1.5, "ES", 10)]
DEPT_COURSES = {
    "CSE": (
        [("Discrete Mathematics", "Theory", 3, "PC", -4), ("Digital Logic Design", "Theory", 3, "PC", -1),
         ("Object Oriented Programming through Java", "Theory", 3, "PC", 0), ("Computer Organization and Architecture", "Theory", 3, "PC", -3),
         ("Database Management Systems", "Theory", 3, "PC", 1), ("Probability and Statistics", "Theory", 4, "BS", -6),
         ("Java Programming Lab", "Lab", 1.5, "PC", 11), ("DBMS Lab", "Lab", 1.5, "PC", 12)],
        [("Operating Systems", "Theory", 3, "PC", -1), ("Design and Analysis of Algorithms", "Theory", 3, "PC", -6),
         ("Software Engineering", "Theory", 3, "PC", 3), ("Computer Networks", "Theory", 3, "PC", -2),
         ("Formal Languages and Automata Theory", "Theory", 3, "PC", -7), ("Business Economics and Financial Analysis", "Theory", 3, "HS", 5),
         ("Operating Systems Lab", "Lab", 1.5, "PC", 11), ("Computer Networks Lab", "Lab", 1.5, "PC", 11)]),
    "CSM": (
        [("Discrete Mathematics", "Theory", 3, "PC", -4), ("Mathematical Foundations for AI", "Theory", 4, "BS", -6),
         ("Object Oriented Programming through Java", "Theory", 3, "PC", 0), ("Database Management Systems", "Theory", 3, "PC", 1),
         ("Computer Organization and Architecture", "Theory", 3, "PC", -3), ("Introduction to Artificial Intelligence", "Theory", 3, "PC", 1),
         ("Java Programming Lab", "Lab", 1.5, "PC", 11), ("DBMS Lab", "Lab", 1.5, "PC", 12)],
        [("Operating Systems", "Theory", 3, "PC", -1), ("Design and Analysis of Algorithms", "Theory", 3, "PC", -6),
         ("Machine Learning", "Theory", 3, "PC", -2), ("Computer Networks", "Theory", 3, "PC", -2),
         ("Software Engineering", "Theory", 3, "PC", 3), ("Business Economics and Financial Analysis", "Theory", 3, "HS", 5),
         ("Machine Learning Lab", "Lab", 1.5, "PC", 10), ("Operating Systems Lab", "Lab", 1.5, "PC", 11)]),
    "ECE": (
        [("Electronic Devices and Circuits", "Theory", 3, "PC", -3), ("Network Analysis and Synthesis", "Theory", 3, "PC", -4),
         ("Signals and Systems", "Theory", 3, "PC", -6), ("Digital Logic Design", "Theory", 3, "PC", -1),
         ("Probability Theory and Stochastic Processes", "Theory", 4, "BS", -7), ("Electromagnetic Fields and Waves", "Theory", 3, "PC", -8),
         ("Electronic Devices and Circuits Lab", "Lab", 1.5, "PC", 11), ("Digital Logic Design Lab", "Lab", 1.5, "PC", 12)],
        [("Analog and Digital Communications", "Theory", 3, "PC", -4), ("Linear and Digital IC Applications", "Theory", 3, "PC", -2),
         ("Electronic Circuit Analysis", "Theory", 3, "PC", -3), ("Control Systems", "Theory", 3, "PC", -5),
         ("Computer Organization and Operating Systems", "Theory", 3, "PC", 0), ("Business Economics and Financial Analysis", "Theory", 3, "HS", 5),
         ("Analog and Digital Communications Lab", "Lab", 1.5, "PC", 11), ("IC Applications Lab", "Lab", 1.5, "PC", 11)]),
    "EEE": (
        [("Electrical Circuit Analysis", "Theory", 3, "PC", -4), ("Electromagnetic Fields", "Theory", 3, "PC", -8),
         ("Electrical Machines - I", "Theory", 3, "PC", -3), ("Analog Electronics", "Theory", 3, "PC", -2),
         ("Numerical Methods and Complex Variables", "Theory", 4, "BS", -7), ("Power Systems - I", "Theory", 3, "PC", -1),
         ("Electrical Machines - I Lab", "Lab", 1.5, "PC", 11), ("Electrical Circuits Lab", "Lab", 1.5, "PC", 12)],
        [("Electrical Machines - II", "Theory", 3, "PC", -4), ("Power Systems - II", "Theory", 3, "PC", -3),
         ("Control Systems", "Theory", 3, "PC", -5), ("Digital Electronics", "Theory", 3, "PC", 0),
         ("Measurements and Instrumentation", "Theory", 3, "PC", 1), ("Business Economics and Financial Analysis", "Theory", 3, "HS", 5),
         ("Electrical Machines - II Lab", "Lab", 1.5, "PC", 11), ("Control Systems Lab", "Lab", 1.5, "PC", 11)]),
    "MECH": (
        [("Thermodynamics", "Theory", 3, "PC", -7), ("Mechanics of Solids", "Theory", 3, "PC", -5),
         ("Material Science and Metallurgy", "Theory", 3, "PC", 0), ("Production Technology", "Theory", 3, "PC", 1),
         ("Probability, Statistics and Complex Variables", "Theory", 4, "BS", -7), ("Kinematics of Machinery", "Theory", 3, "PC", -3),
         ("Production Technology Lab", "Lab", 1.5, "PC", 12), ("Mechanics of Solids Lab", "Lab", 1.5, "PC", 11)],
        [("Fluid Mechanics and Hydraulic Machines", "Theory", 3, "PC", -5), ("Dynamics of Machinery", "Theory", 3, "PC", -4),
         ("Applied Thermodynamics", "Theory", 3, "PC", -6), ("Machine Drawing", "Theory", 3, "PC", 2),
         ("Metrology and Machine Tools", "Theory", 3, "PC", 1), ("Business Economics and Financial Analysis", "Theory", 3, "HS", 5),
         ("Fluid Mechanics and Hydraulic Machines Lab", "Lab", 1.5, "PC", 11), ("Metrology Lab", "Lab", 1.5, "PC", 12)]),
}

COURSES = []   # dicts
for d in DEPTS:
    did, code = d[0], d[1]
    per_sem = [SEM1, SEM2, DEPT_COURSES[code][0], DEPT_COURSES[code][1]]
    for sem_idx, lst in enumerate(per_sem, start=1):
        for i, (name, ctype, cr, cat, diff) in enumerate(lst, start=1):
            COURSES.append(dict(CourseID=f"{code}-{sem_idx}{i:02d}", CourseCode=f"{code[:2]}{sem_idx}{i:02d}{'L' if ctype == 'Lab' else ''}",
                                CourseName=name, DepartmentID=did, SemesterID=sem_idx, CourseType=ctype,
                                Credits=cr, Category=cat, diff=diff))
write_csv("DimCourse.csv",
          ["CourseID", "CourseCode", "CourseName", "DepartmentID", "SemesterID", "CourseType", "Credits", "Category"],
          [(c["CourseID"], c["CourseCode"], c["CourseName"], c["DepartmentID"], c["SemesterID"], c["CourseType"], c["Credits"], c["Category"]) for c in COURSES])

# ------------------------------------------------------------------ faculty
FAC_FIRST_M = ["Srinivas", "Ramesh", "Venkatesh", "Ravi Kumar", "Suresh", "Prasad", "Naresh", "Kishore", "Mohan", "Rajesh", "Anand", "Vijay", "Sridhar", "Murali", "Chandra Sekhar"]
FAC_FIRST_F = ["Lavanya", "Sunitha", "Padmaja", "Radhika", "Swapna", "Kalyani", "Aruna", "Jyothi", "Sujatha", "Hima Bindu", "Rajeswari", "Vani"]
INITIALS = list("BCGKLMNPRSTVY")
FACULTY = []
fid = 1
for d in DEPTS:
    for k in range(8):
        g = "F" if random.random() < 0.4 else "M"
        desig = "Professor" if k == 0 else ("Associate Professor" if k <= 2 else "Assistant Professor")
        exp = {"Professor": random.randint(18, 28), "Associate Professor": random.randint(10, 17)}.get(desig, random.randint(2, 9))
        qual = "Ph.D" if desig != "Assistant Professor" or random.random() < 0.25 else "M.Tech"
        title = "Dr." if qual == "Ph.D" else ("Mrs." if g == "F" else "Mr.")
        first = random.choice(FAC_FIRST_F if g == "F" else FAC_FIRST_M)
        FACULTY.append(dict(FacultyID=f"F{fid:03d}", FacultyName=f"{title} {random.choice(INITIALS)}. {first}", DepartmentID=d[0],
                            Designation=desig, Qualification=qual, ExperienceYears=exp, Gender=g,
                            effect=random.gauss(0.6 if qual == "Ph.D" else 0, 2.2)))
        fid += 1
write_csv("DimFaculty.csv", ["FacultyID", "FacultyName", "DepartmentID", "Designation", "Qualification", "ExperienceYears", "Gender"],
          [(f["FacultyID"], f["FacultyName"], f["DepartmentID"], f["Designation"], f["Qualification"], f["ExperienceYears"], f["Gender"]) for f in FACULTY])

# course -> faculty (rotate through own department's 8 faculty)
COURSE_FAC = {}
for d in DEPTS:
    pool = [f for f in FACULTY if f["DepartmentID"] == d[0]]
    dcourses = [c for c in COURSES if c["DepartmentID"] == d[0]]
    for i, c in enumerate(dcourses):
        COURSE_FAC[c["CourseID"]] = pool[(i * 3 + c["SemesterID"]) % 8]

# ------------------------------------------------------------------ students
MALE = ["Arjun", "Sai Kiran", "Rahul", "Vamshi", "Karthik", "Praneeth", "Nikhil", "Rohit", "Harsha", "Abhinav", "Srikanth", "Varun",
        "Manoj", "Teja", "Akhil", "Ravi Teja", "Charan", "Yashwanth", "Sandeep", "Mahesh", "Pavan", "Ajay", "Vishal", "Aditya",
        "Siddharth", "Naveen", "Bharath", "Rakesh", "Anil", "Uday", "Dinesh", "Gopi", "Hemanth", "Jaswanth", "Lokesh", "Sathvik",
        "Rithvik", "Manikanta", "Shiva", "Tarun", "Imran", "Faizan", "Joel", "Pranay", "Sumanth"]
FEMALE = ["Sneha", "Priya", "Divya", "Keerthi", "Lakshmi", "Swathi", "Anusha", "Harika", "Bhavana", "Sravani", "Pooja", "Meghana",
          "Nandini", "Ramya", "Sahithi", "Deepika", "Akshaya", "Mounika", "Tejaswini", "Varshini", "Navya", "Shreya", "Kavya",
          "Sindhu", "Vaishnavi", "Manasa", "Likhitha", "Hasini", "Pranathi", "Supriya", "Ayesha", "Sana", "Grace", "Bhavya", "Ishitha"]
SURNAMES = ["Reddy", "Rao", "Naidu", "Sharma", "Varma", "Goud", "Yadav", "Chowdary", "Kumar", "Patel", "Raju", "Shetty", "Gupta",
            "Shaik", "Kondapalli", "Bandi", "Pothula", "Thota", "Gadde", "Katta", "Boddu", "Chilukuri", "Mallela", "Pinnamaneni",
            "Jakkula", "Sirikonda", "Mekala", "Ponnala", "Vemula", "Anumula"]
DISTRICTS = [("Hyderabad", 18), ("Rangareddy", 14), ("Medchal-Malkajgiri", 12), ("Sangareddy", 6), ("Warangal", 8), ("Karimnagar", 7),
             ("Khammam", 6), ("Nalgonda", 7), ("Nizamabad", 5), ("Mahabubnagar", 5), ("Siddipet", 4), ("Adilabad", 2),
             ("Guntur", 2), ("Krishna", 2), ("Visakhapatnam", 2)]
CATEGORIES = [("OC", 38), ("BC-A", 7), ("BC-B", 11), ("BC-D", 10), ("BC-E", 5), ("SC", 14), ("ST", 6), ("EWS", 9)]
INCOME = [("Below 2.5 L", 28), ("2.5 L - 5 L", 31), ("5 L - 10 L", 26), ("Above 10 L", 15)]


def wpick(pairs):
    return random.choices([p[0] for p in pairs], weights=[p[1] for p in pairs])[0]


STUDENTS = []
for d in DEPTS:
    did, code, _, jcode, _, _, _, fshare, (rlo, rhi) = d
    for n in range(1, 61):
        g = "Female" if random.random() < fshare else "Male"
        first = random.choice(FEMALE if g == "Female" else MALE)
        mgmt = random.random() < 0.28
        inter = clip(random.gauss(80.5 if mgmt else 86, 7.5), 58, 99.2)
        z_inter = (inter - 84) / 8
        dept_bonus = {"CSE": 0.45, "CSM": 0.35, "ECE": 0.15, "EEE": -0.15, "MECH": -0.3}[code]
        # floor the low tail: real cohorts rarely have students failing most subjects in every semester
        ability = max(-1.6, 0.6 * z_inter + 0.8 * random.gauss(0, 1) + dept_bonus)
        rank = None if mgmt else int(clip(rlo + (rhi - rlo) * (1 - clip((inter - 62) / 37, 0, 1)) + random.gauss(0, (rhi - rlo) * 0.12), 900, 120000))
        hostel = random.random() < 0.34
        medium = "Telugu" if random.random() < 0.13 else "English"
        disengaged = random.random() < 0.07
        STUDENTS.append(dict(
            StudentID=f"24QR1A{jcode}{n:02d}" if n < 100 else f"24QR1A{jcode}A{n-100}",
            StudentName=f"{first} {random.choice(SURNAMES)}", Gender=g,
            DateOfBirth=dt.date(2006, 1, 1) + dt.timedelta(days=random.randint(-200, 420)),
            DepartmentID=did, Section="A" if n <= 30 else "B", BatchYear=2024,
            AdmissionType="Management" if mgmt else "Convenor (EAPCET)", EAPCETRank=rank,
            IntermediatePct=round(inter, 1), SSCGPA=round(clip(7.6 + 0.9 * z_inter + random.gauss(0, 0.5), 7.0, 10.0), 1),
            Category=wpick(CATEGORIES), Residence="Hostel" if hostel else "Day Scholar",
            HomeDistrict=wpick(DISTRICTS), SchoolMedium=medium, ParentIncomeBand=wpick(INCOME),
            ability=ability, disengaged=disengaged,
            att_base=clip(82.5 + 5 * ability + (2.5 if hostel else 0) - (16 if disengaged else 0) + random.gauss(0, 4.5), 48, 97)))
write_csv("DimStudent.csv",
          ["StudentID", "StudentName", "Gender", "DateOfBirth", "DepartmentID", "Section", "BatchYear", "AdmissionType",
           "EAPCETRank", "IntermediatePct", "SSCGPA", "Category", "Residence", "HomeDistrict", "SchoolMedium", "ParentIncomeBand"],
          [(s["StudentID"], s["StudentName"], s["Gender"], s["DateOfBirth"], s["DepartmentID"], s["Section"], s["BatchYear"],
            s["AdmissionType"], "" if s["EAPCETRank"] is None else s["EAPCETRank"], s["IntermediatePct"], s["SSCGPA"], s["Category"],
            s["Residence"], s["HomeDistrict"], s["SchoolMedium"], s["ParentIncomeBand"]) for s in STUDENTS])

# ------------------------------------------------------------------ facts
SEM_EFFECT = {1: -2.0, 2: 0.0, 3: -1.0, 4: 1.0}
marks_rows, att_rows, asg_rows = [], [], []
MARKS, ATT, ASG = [], [], []   # dict copies for aggregates
mid = aid = asid = 1
for s in STUDENTS:
    dcourses = [c for c in COURSES if c["DepartmentID"] == s["DepartmentID"]]
    # students slowly improve or decline across semesters
    trend = random.gauss(0, 1.2)
    for c in dcourses:
        sem = SEMS[c["SemesterID"] - 1]
        lab = c["CourseType"] == "Lab"
        # ---- attendance (monthly)
        att_target = clip(s["att_base"] + random.gauss(0, 3.5) + (4 if lab else 0) - (1.5 if c["SemesterID"] == 4 else 0), 30, 100)
        held_tot = att_tot = 0
        for (y, m) in sem[8]:
            held = 4 if lab else random.randint(10, 14)
            p = clip(att_target / 100 + random.gauss(0, 0.06) - (0.04 if m in (12, 5) else 0), 0, 1)
            attended = sum(1 for _ in range(held) if random.random() < p)
            att_rows.append((f"A{aid:06d}", s["StudentID"], c["CourseID"], c["SemesterID"], dt.date(y, m, 1), held, attended))
            ATT.append(dict(sid=s["StudentID"], dept=s["DepartmentID"], sem=c["SemesterID"], month=f"{y}-{m:02d}", held=held, att=attended))
            aid += 1
            held_tot += held
            att_tot += attended
        att_pct = 100 * att_tot / held_tot
        # ---- marks
        fac = COURSE_FAC[c["CourseID"]]
        pct = (64.5 + 10 * s["ability"] + c["diff"] + fac["effect"] + 0.32 * (att_pct - 80)
               + SEM_EFFECT[c["SemesterID"]] + trend * (c["SemesterID"] - 2.5) + random.gauss(0, 7))
        if s["SchoolMedium"] == "Telugu" and c["SemesterID"] == 1:
            pct -= 3
        internal = int(clip(round(40 * pct / 100 + 5 + random.gauss(0, 2.5)), 6, 40))
        external = int(clip(round(60 * pct / 100 - 4 + random.gauss(0, 4)), 0, 60))
        absent = random.random() < (0.004 + (0.03 if att_pct < 65 else 0))
        if absent:
            external = 0
        total = internal + external
        if absent:
            grade, gp, result = "Ab", 0, "Fail"
        elif external >= 21 and total >= 40:
            (grade, gp), result = grade_of(total), "Pass"
        else:
            grade, gp, result = "F", 0, "Fail"
        marks_rows.append((f"M{mid:05d}", s["StudentID"], c["CourseID"], fac["FacultyID"], c["SemesterID"], sem[7],
                           internal, external, total, grade, gp, result))
        MARKS.append(dict(sid=s["StudentID"], dept=s["DepartmentID"], cid=c["CourseID"], fid=fac["FacultyID"], sem=c["SemesterID"],
                          ctype=c["CourseType"], cr=c["Credits"], total=total, grade=grade, gp=gp, result=result))
        mid += 1
        # ---- assignments (theory only, 2 per course)
        if not lab:
            for no, (y, m, day) in enumerate([(sem[8][1][0], sem[8][1][1], 15), (sem[8][3][0], sem[8][3][1], 10)], start=1):
                due = dt.date(y, m, day)
                p_sub = 1 / (1 + math.exp(-(1.7 + 1.1 * s["ability"] + (att_pct - 80) / 9)))
                if random.random() < p_sub:
                    on_time = random.random() < clip(0.78 + 0.1 * s["ability"], 0.3, 0.97)
                    sub = due - dt.timedelta(days=random.randint(0, 5)) if on_time else due + dt.timedelta(days=random.randint(1, 8))
                    status = "On Time" if on_time else "Late"
                    score = int(clip(round(6.6 + 1.4 * s["ability"] + random.gauss(0, 1.1) - (0 if on_time else 1)), 2, 10))
                else:
                    sub, status, score = "", "Not Submitted", ""
                asg_rows.append((f"AS{asid:05d}", s["StudentID"], c["CourseID"], c["SemesterID"], no, due, sub, status, 10, score))
                ASG.append(dict(sid=s["StudentID"], dept=s["DepartmentID"], status=status, score=score))
                asid += 1

write_csv("FactMarks.csv", ["MarkID", "StudentID", "CourseID", "FacultyID", "SemesterID", "ResultDate", "InternalMarks",
                            "ExternalMarks", "TotalMarks", "Grade", "GradePoint", "Result"], marks_rows)
write_csv("FactAttendance.csv", ["AttendanceID", "StudentID", "CourseID", "SemesterID", "MonthStartDate", "ClassesConducted",
                                 "ClassesAttended"], att_rows)
write_csv("FactAssignments.csv", ["AssignmentID", "StudentID", "CourseID", "SemesterID", "AssignmentNo", "DueDate",
                                  "SubmissionDate", "Status", "MaxScore", "Score"], asg_rows)

# ================================================================== aggregates for wireframes
# These mirror the DAX measures in the handout so students can cross-check.
dept_code = {d[0]: d[1] for d in DEPTS}
course_by_id = {c["CourseID"]: c for c in COURSES}
fac_by_id = {f["FacultyID"]: f for f in FACULTY}


def gpa(rows):
    cr = sum(r["cr"] for r in rows)
    return sum(r["gp"] * r["cr"] for r in rows) / cr if cr else 0


def pct(n, d):
    return round(100 * n / d, 1) if d else 0


stu = {}
for s in STUDENTS:
    sid = s["StudentID"]
    m = [r for r in MARKS if r["sid"] == sid]
    stu[sid] = dict(s=s, marks=m)
for r in ATT:
    st = stu[r["sid"]]
    st["held"] = st.get("held", 0) + r["held"]
    st["att"] = st.get("att", 0) + r["att"]
for r in ASG:
    st = stu[r["sid"]]
    st["asg_n"] = st.get("asg_n", 0) + 1
    st["asg_sub"] = st.get("asg_sub", 0) + (r["status"] != "Not Submitted")
for sid, st in stu.items():
    st["cgpa"] = gpa(st["marks"])
    st["attp"] = 100 * st["att"] / st["held"]
    st["backlogs"] = sum(1 for r in st["marks"] if r["result"] == "Fail")
    st["subp"] = 100 * st["asg_sub"] / st["asg_n"]
    # Risk score rules - identical to the DAX calculated column in the handout
    score = (35 if st["cgpa"] < 6 else 0) + (30 if st["attp"] < 75 else 0) + (25 if st["backlogs"] >= 3 else 0) + (10 if st["subp"] < 70 else 0)
    st["risk"] = score
    st["riskcat"] = "High" if score >= 70 else ("Medium" if score >= 30 else "Low")
    c = st["cgpa"]
    st["cls"] = ("First Class with Distinction" if c >= 7.5 else "First Class" if c >= 6.5 else "Second Class" if c >= 5.5
                 else "Pass Class" if c >= 5.0 else "Below Pass")

S = list(stu.values())
agg = {}
agg["kpi"] = dict(
    students=len(S), avgCgpa=round(statistics.mean(x["cgpa"] for x in S), 2),
    passPct=pct(sum(r["result"] == "Pass" for r in MARKS), len(MARKS)),
    backlogs=sum(r["result"] == "Fail" for r in MARKS),
    allClearPct=pct(sum(x["backlogs"] == 0 for x in S), len(S)),
    attPct=pct(sum(r["att"] for r in ATT), sum(r["held"] for r in ATT)),
    below75=sum(x["attp"] < 75 for x in S),
    highRisk=sum(x["riskcat"] == "High" for x in S), mediumRisk=sum(x["riskcat"] == "Medium" for x in S),
    subPct=pct(sum(r["status"] != "Not Submitted" for r in ASG), len(ASG)),
    onTimePct=pct(sum(r["status"] == "On Time" for r in ASG), len(ASG)),
    avgMarks=round(statistics.mean(r["total"] for r in MARKS), 1))
agg["semNames"] = [s[1] for s in SEMS]
agg["gpaBySem"] = [round(gpa([r for r in MARKS if r["sem"] == k]), 2) for k in range(1, 5)]
agg["passBySem"] = [pct(sum(r["result"] == "Pass" for r in MARKS if r["sem"] == k), sum(1 for r in MARKS if r["sem"] == k)) for k in range(1, 5)]
agg["deptGpaBySem"] = {d[1]: [round(gpa([r for r in MARKS if r["sem"] == k and r["dept"] == d[0]]), 2) for k in range(1, 5)] for d in DEPTS}
agg["dept"] = []
for d in DEPTS:
    ds = [x for x in S if x["s"]["DepartmentID"] == d[0]]
    dm = [r for r in MARKS if r["dept"] == d[0]]
    da = [r for r in ATT if r["dept"] == d[0]]
    agg["dept"].append(dict(code=d[1], name=d[2], students=len(ds), avgCgpa=round(statistics.mean(x["cgpa"] for x in ds), 2),
                            passPct=pct(sum(r["result"] == "Pass" for r in dm), len(dm)), backlogs=sum(r["result"] == "Fail" for r in dm),
                            attPct=pct(sum(r["att"] for r in da), sum(r["held"] for r in da)),
                            highRisk=sum(x["riskcat"] == "High" for x in ds), mediumRisk=sum(x["riskcat"] == "Medium" for x in ds),
                            lowRisk=sum(x["riskcat"] == "Low" for x in ds), allClearPct=pct(sum(x["backlogs"] == 0 for x in ds), len(ds))))
agg["grades"] = [[g[0], sum(r["grade"] == g[0] for r in MARKS)] for g in GRADES]
agg["typePass"] = {t: pct(sum(r["result"] == "Pass" for r in MARKS if r["ctype"] == t), sum(1 for r in MARKS if r["ctype"] == t)) for t in ("Theory", "Lab")}
cstats = []
for c in COURSES:
    cm = [r for r in MARKS if r["cid"] == c["CourseID"]]
    cstats.append(dict(id=c["CourseID"], name=c["CourseName"], dept=dept_code[c["DepartmentID"]], sem=SEMS[c["SemesterID"] - 1][1],
                       type=c["CourseType"], passPct=pct(sum(r["result"] == "Pass" for r in cm), len(cm)),
                       avg=round(statistics.mean(r["total"] for r in cm), 1), fails=sum(r["result"] == "Fail" for r in cm),
                       faculty=fac_by_id[COURSE_FAC[c["CourseID"]]["FacultyID"]]["FacultyName"]))
agg["hardestCourses"] = sorted([c for c in cstats if c["type"] == "Theory"], key=lambda c: c["passPct"])[:10]
# common first-year subject pass % across departments (same CourseName)
common = {}
for c in cstats:
    if c["sem"] in ("I-I", "I-II") and c["type"] == "Theory":
        common.setdefault(c["name"], []).append(c["passPct"])
agg["commonSubjects"] = sorted([[k, round(statistics.mean(v), 1)] for k, v in common.items()], key=lambda x: x[1])
months = []
for sem in SEMS:
    for (y, m) in sem[8]:
        key = f"{y}-{m:02d}"
        rows = [r for r in ATT if r["month"] == key]
        months.append([dt.date(y, m, 1).strftime("%b %y"), pct(sum(r["att"] for r in rows), sum(r["held"] for r in rows))])
agg["attByMonth"] = months
bands = [("< 65%", 0, 65), ("65-75%", 65, 75), ("75-85%", 75, 85), (">= 85%", 85, 101)]
agg["attBands"] = [[b[0], sum(b[1] <= x["attp"] < b[2] for x in S),
                    round(statistics.mean([x["cgpa"] for x in S if b[1] <= x["attp"] < b[2]] or [0]), 2)] for b in bands]
agg["scatter"] = [[round(x["attp"], 1), round(x["cgpa"], 2), dept_code[x["s"]["DepartmentID"]]] for x in S]
agg["asgStatus"] = [[k, sum(r["status"] == k for r in ASG)] for k in ("On Time", "Late", "Not Submitted")]
agg["riskList"] = [dict(id=x["s"]["StudentID"], name=x["s"]["StudentName"], dept=dept_code[x["s"]["DepartmentID"]],
                        cgpa=round(x["cgpa"], 2), att=round(x["attp"], 1), backlogs=x["backlogs"], sub=round(x["subp"], 1),
                        risk=x["risk"], cat=x["riskcat"])
                   for x in sorted(S, key=lambda x: (-x["risk"], x["cgpa"]))[:15]]
agg["toppers"] = [dict(id=x["s"]["StudentID"], name=x["s"]["StudentName"], dept=dept_code[x["s"]["DepartmentID"]],
                       cgpa=round(x["cgpa"], 2), att=round(x["attp"], 1)) for x in sorted(S, key=lambda x: -x["cgpa"])[:10]]


def group(field, order=None):
    keys = order or sorted({x["s"][field] for x in S})
    return [[k, sum(x["s"][field] == k for x in S), round(statistics.mean([x["cgpa"] for x in S if x["s"][field] == k]), 2)] for k in keys]


agg["byGender"] = group("Gender", ["Male", "Female"])
agg["byAdmission"] = group("AdmissionType", ["Convenor (EAPCET)", "Management"])
agg["byResidence"] = group("Residence", ["Hostel", "Day Scholar"])
agg["byMedium"] = group("SchoolMedium", ["English", "Telugu"])
agg["byIncome"] = group("ParentIncomeBand", [i[0] for i in INCOME])
agg["byCategory"] = group("Category", [c[0] for c in CATEGORIES])
ib = [("< 70", 0, 70), ("70-80", 70, 80), ("80-90", 80, 90), (">= 90", 90, 101)]
agg["byInter"] = [[b[0], sum(b[1] <= x["s"]["IntermediatePct"] < b[2] for x in S),
                   round(statistics.mean([x["cgpa"] for x in S if b[1] <= x["s"]["IntermediatePct"] < b[2]] or [0]), 2)] for b in ib]
agg["classAwarded"] = [[k, sum(x["cls"] == k for x in S)] for k in
                       ("First Class with Distinction", "First Class", "Second Class", "Pass Class", "Below Pass")]

# sample student for the Student 360 drill-through wireframe: a medium-risk student
pick = next(x for x in sorted(S, key=lambda x: x["s"]["StudentID"]) if x["riskcat"] == "Medium" and x["backlogs"] >= 1)
ps = pick["s"]
sem_att = []
for k in range(1, 5):
    rows = [r for r in ATT if r["sid"] == ps["StudentID"] and r["sem"] == k]
    sem_att.append(pct(sum(r["att"] for r in rows), sum(r["held"] for r in rows)))
agg["student360"] = dict(
    id=ps["StudentID"], name=ps["StudentName"], dept=dept_code[ps["DepartmentID"]], section=ps["Section"], gender=ps["Gender"],
    admission=ps["AdmissionType"], inter=ps["IntermediatePct"], residence=ps["Residence"], district=ps["HomeDistrict"],
    cgpa=round(pick["cgpa"], 2), att=round(pick["attp"], 1), backlogs=pick["backlogs"], sub=round(pick["subp"], 1),
    risk=pick["risk"], cat=pick["riskcat"],
    rank=1 + sum(1 for x in S if x["s"]["DepartmentID"] == ps["DepartmentID"] and x["cgpa"] > pick["cgpa"]),
    sgpa=[round(gpa([r for r in pick["marks"] if r["sem"] == k]), 2) for k in range(1, 5)],
    deptSgpa=agg["deptGpaBySem"][dept_code[ps["DepartmentID"]]], semAtt=sem_att,
    sem4=[dict(course=course_by_id[r["cid"]]["CourseName"], type=r["ctype"], cr=r["cr"], total=r["total"], grade=r["grade"],
               result=r["result"]) for r in pick["marks"] if r["sem"] == 4],
    failed=[dict(course=course_by_id[r["cid"]]["CourseName"], sem=SEMS[r["sem"] - 1][1], total=r["total"], grade=r["grade"])
            for r in pick["marks"] if r["result"] == "Fail"])

with open(os.path.join(WF, "data.js"), "w", encoding="utf-8") as f:
    f.write("// Generated by scripts/generate_data.py - aggregates that match the DAX measures in the handout\n")
    f.write("window.SSA = " + json.dumps(agg, ensure_ascii=False, indent=1) + ";\n")
print("\nKPIs:", json.dumps(agg["kpi"]))
print("Dept:", json.dumps([(d["code"], d["avgCgpa"], d["passPct"], d["attPct"], d["highRisk"]) for d in agg["dept"]]))
print("GPA by sem:", agg["gpaBySem"], "Pass by sem:", agg["passBySem"])
print("Grades:", agg["grades"])
print("Att bands:", agg["attBands"])
print("Class:", agg["classAwarded"])
print("Student360:", agg["student360"]["id"], agg["student360"]["name"], agg["student360"]["cgpa"], agg["student360"]["cat"])

