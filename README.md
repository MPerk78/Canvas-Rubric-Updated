# Canvas-Rubric-Updated
A Streamlit application for extracting and analyzing Canvas LMS data within the University of Colorado Colorado Springs College of Education. This combines individual instructors with admin API for data pulls and analyses

Developed by **Mark A. Perkins, Ph.D.**

---

## Features

### Instructor Rubric Pull

- Import instructor Canvas API tokens
- Download rubric assessment data
- View summary statistics
- Filter by institution, year, term, course, assignment, and instructor
- Export filtered data

### Admin Rubric Pull

- Use Canvas administrator credentials
- Select one or more academic terms
- Include descendant subaccounts
- Export rubric assessment data across the College of Education
- Includes:
  - Institution
  - Term
  - Term Code
  - Course
  - Instructor
  - Assignment
  - Rubric Item
  - Score
  - Points Possible
  - Student ID

### Comments Exporter

- Export assignment comments
- Identify instructor vs. student comments
- Remove student names from exported comments
- Download Excel or CSV output

---

## Requirements

- Python 3.11+
- Streamlit
- Canvas API Token
- Canvas API permissions appropriate to the selected mode

Install dependencies:

```bash
pip install -r requirements.txt
```

---

## Running the Application

```bash
streamlit run canvas_tools_combined.py
```

---

## Login

Application credentials are stored using Streamlit Secrets.

Example:

```toml
username = "your_username"
password = "your_password"
```

---

## Repository Contents

```
canvas_tools_combined.py
requirements.txt
COED.PNG
Canvas_Rubric_Instructions.pdf
README.md
```

---

## License

Property of Mark A. Perkins, Ph.D.

University of Colorado Colorado Springs

For educational and institutional use.
