# Student Success Analytics: A Data-Driven View of Academic Performance

A complete **Power BI mini project kit** for B.Tech III-year students. It includes a realistic dataset, a project report template (Chapters 1–9), a 14-lab step-by-step manual with all the DAX, HTML wireframes for every report page, and a data model diagram.

![Data model](images/data_model.png)

## What's inside

| Folder / file | Contents |
|---|---|
| [`Student_Success_Analytics_Handout.html`](Student_Success_Analytics_Handout.html) | The handout: report chapters 1–9, lab manual (Labs 1–14), data dictionary, expected values, viva questions. Also available as a [PDF](Student_Success_Analytics_Handout.pdf). |
| [`Power BI report/`](Power%20BI%20report/) | **Finished reference report** (Power BI Project, `.pbip`): model, 42 DAX measures, RLS roles and all 7 pages. See its [README](Power%20BI%20report/README.md) for how to open it |
| [`data/`](data/) | 9 CSV files (~63,000 rows): students, departments, courses, faculty, semesters, grades, marks, monthly attendance, assignments |
| [`wireframes/`](wireframes/) | 7 interactive HTML wireframes, one per Power BI page |
| [`images/`](images/) | Data model diagram and screenshots of every wireframe |
| [`theme/SSA_theme.json`](theme/SSA_theme.json) | Power BI report theme (colours match the wireframes) |
| [`scripts/`](scripts/) | `generate_data.py` regenerates the dataset (Python 3, standard library only); `build_powerbi_report.py` regenerates the Power BI project; `render_images.ps1` re-creates the PNGs |

## View online

If GitHub Pages is enabled for this repository, open:

- Handout: `https://<your-username>.github.io/<repo-name>/`
- Wireframes: `https://<your-username>.github.io/<repo-name>/wireframes/`

## Quick start for students

1. Click **Code → Download ZIP** and extract it to a short path such as `C:\SSA\`.
2. Open `Student_Success_Analytics_Handout.html` in a browser.
3. Install **Power BI Desktop** and follow **Appendix A – Lab Manual** (Labs 1–14).
4. Check your numbers against **Appendix C – Expected Values** (for example: 300 students, average CGPA 6.96, pass 94.7%).
5. Compare with the finished report: open `Power BI report/Student_Success_Analytics.pbip` and click **Refresh**.

## The report (7 pages)

| Page | Purpose |
|---|---|
| 1. Home | Navigation tiles to every page |
| 2. Executive Overview | KPIs, SGPA trend by department, grade distribution |
| 3. Department & Course | Department scorecard, SGPA heat map, hardest subjects |
| 4. Attendance & Engagement | 75% rule, attendance vs CGPA, assignment discipline |
| 5. At-Risk Students | Early-warning risk score and action list |
| 6. Demographics & Admission | Background factors vs CGPA |
| 7. Student 360 | Drill-through profile of one student |

## About the data

The dataset is **synthetic but realistic**: one B.Tech batch (2024), 5 departments × 60 students, 4 semesters, modelled on JNTU-style R22 rules (internal 40 + external 60; pass = external ≥ 21 and total ≥ 40). All names and roll numbers are fictitious, so it is safe to share and reuse.

To regenerate the data:

```bash
python scripts/generate_data.py
```

## Tools

Power BI Desktop · Power Query (M) · DAX · Python 3 (data generation) · HTML/CSS/JS (wireframes)
