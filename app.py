from flask import Flask, render_template, request, redirect, session, jsonify
import pandas as pd
import os
import json

app = Flask(__name__)
app.secret_key = "secret123"

# Add custom Jinja2 filter to parse JSON in templates
@app.template_filter('from_json')
def from_json_filter(json_str):
    try:
        return json.loads(json_str)
    except:
        return []

# Add enumerate to Jinja2 globals
app.jinja_env.globals.update(enumerate=enumerate)

FILE = "students.xlsx"
# Dynamic subjects - now input by users instead of predefined
SEMESTERS = [str(i) for i in range(1, 9)]
YEARS = ['2025', '2026', '2027']
BRANCHES = ['CSE', 'ISE', 'EEE', 'ECE', 'CSE-CC', 'CSE-BC BS', 'CSE- CY', 'CSE- IY']
EXAMS = ['IA-1', 'IA-2', 'IA-3']
COLUMNS = [
    'exam', 'semester', 'branch', 'year', 'usn', 'name',
    'subjects', 'marks',
    'total', 'average', 'grade'
]

if not os.path.exists(FILE):
    df = pd.DataFrame(columns=COLUMNS)
    try:
        df.to_excel(FILE, index=False)
    except PermissionError as exc:
        raise RuntimeError(
            "Cannot create students.xlsx. Close the file if it is open in another program or fix permissions."
        ) from exc


def init_df():
    df = pd.read_excel(FILE, engine='openpyxl')
    for col in COLUMNS:
        if col not in df.columns:
            if col in ['exam', 'semester', 'branch', 'year', 'usn', 'name', 'grade', 'subjects', 'marks']:
                df[col] = ""
            else:
                df[col] = 0
    return df[COLUMNS]


def load_df():
    try:
        df = init_df()
    except PermissionError as exc:
        raise RuntimeError(
            "Cannot access students.xlsx. Close the file if it is open in another program or fix permissions."
        ) from exc

    if 'semester' in df.columns:
        df['semester'] = (
            df['semester']
            .fillna('')
            .astype(str)
            .str.replace(r'\.0+$', '', regex=True)
            .str.strip()
        )
    if 'branch' in df.columns:
        df['branch'] = df['branch'].fillna('').astype(str).str.strip()
    if 'year' in df.columns:
        df['year'] = (
            df['year']
            .fillna('')
            .astype(str)
            .str.replace(r'\.0+$', '', regex=True)
            .str.strip()
        )
    if 'exam' in df.columns:
        df['exam'] = df['exam'].fillna('').astype(str).str.strip()
    return df


def save_df(df):
    try:
        df.to_excel(FILE, index=False)
        # Add filters to the Excel sheet
        from openpyxl import load_workbook
        wb = load_workbook(FILE)
        ws = wb.active
        # Add AutoFilter to the header row
        if len(df) > 0:
            ws.auto_filter.ref = f"A1:{chr(64 + len(df.columns))}{len(df) + 1}"
        wb.save(FILE)
    except PermissionError as exc:
        raise RuntimeError(
            "Cannot write students.xlsx. Close the file if it is open in another program or fix permissions."
        ) from exc


def grade(marks):
    if any(m < 9 for m in marks):  # < 9 out of 25 is fail
        return "Fail"
    scale = 25  # Now marks are out of 25
    avg = sum(marks) / len(marks) / scale * 100
    if avg >= 85:
        return "Distinction"
    elif avg >= 70:
        return "First Class"
    elif avg >= 50:
        return "Pass"
    else:
        return "Fail"

@app.route('/')
def home():
    return render_template("home.html")

@app.route('/student', methods=['GET','POST'])
def student():
    if request.method == 'POST':
        exam = request.form.get('exam', EXAMS[0])
        semester = request.form.get('semester', SEMESTERS[0])
        branch = request.form.get('branch', '').strip()
        year = request.form.get('year', '').strip()
        usn = request.form.get('usn', '').strip().upper()
        name = request.form.get('name', '')
        
        # Get dynamic subjects and marks
        subjects = []
        marks = []
        for i in range(1, 7):
            subject = request.form.get(f'sub{i}', '').strip()
            mark = int(request.form.get(f'm{i}', '0'))
            if subject:  # Only add if subject name is provided
                subjects.append(subject)
                marks.append(mark)

        df = load_df()
        # Check for duplicate USN in same semester and year
        if not df[(df['usn'] == usn) & (df['semester'] == semester) & (df['year'] == year)].empty:
            return render_template(
                "student.html",
                exams=EXAMS,
                semesters=SEMESTERS,
                branches=BRANCHES,
                years=YEARS,
                error="Entry already exists for this USN in the selected semester and year."
            )

        total = sum(marks)
        scale = 25 * len(marks)  # Each subject is out of 25
        avg = total / scale * 100
        g = grade(marks)

        # Store subjects as JSON string
        df.loc[len(df)] = [exam, semester, branch, year, usn, name, json.dumps(subjects), json.dumps(marks), total, avg, g]
        save_df(df)

        return redirect('/thankyou')

    return render_template("student.html", exams=EXAMS, semesters=SEMESTERS, branches=BRANCHES, years=YEARS)

@app.route('/faculty_login', methods=['GET','POST'])
def faculty_login():
    error = None
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()
        if username == "admin" and password == "admin123":
            session['logged_in'] = True
            return redirect('/faculty')
        error = "Invalid username or password."
    return render_template("login.html", error=error)

@app.route('/thankyou')
def thankyou():
    return render_template("thankyou.html")

@app.route('/faculty', methods=['GET', 'POST'])
def faculty():
    if not session.get('logged_in'):
        return redirect('/faculty_login')

    semester_selected = request.values.get('semester', '')
    exam_selected = request.values.get('exam', '')
    branch_selected = request.values.get('branch', '')
    year_selected = request.values.get('year', '')
    top_n = request.values.get('top_n', '1')  # New parameter for top N selection

    df = load_df().fillna("")
    filtered = pd.DataFrame(columns=df.columns)
    filters_applied = False

    overall_avg = None
    toppers = []
    subject_avg = {}
    subject_toppers = {}
    
    if semester_selected and exam_selected and branch_selected and year_selected:
        filters_applied = True
        filtered = df[(df['semester'] == semester_selected) & (df['exam'] == exam_selected) & (df['branch'] == branch_selected) & (df['year'] == year_selected)]
        filtered = filtered.sort_values(by='average', ascending=False, kind='stable')

        if len(filtered) > 0:
            overall_avg = float(filtered['average'].mean())
            
            # Get top N students
            n = int(top_n)
            top_students = filtered.head(n)
            toppers = top_students.to_dict(orient='records')

        # Don't reset index - keep original indices for /student_details/<idx>
        # filtered = filtered.reset_index(drop=True)

    data = filtered.to_dict(orient='records')

    return render_template(
        "faculty.html",
        data=data,
        toppers=toppers,
        overall_avg=overall_avg,
        semesters=SEMESTERS,
        exams=EXAMS,
        branches=BRANCHES,
        years=YEARS,
        semester_selected=semester_selected,
        exam_selected=exam_selected,
        branch_selected=branch_selected,
        year_selected=year_selected,
        filters_applied=filters_applied,
        total_records=len(filtered),
        top_n=top_n,
        subject_avg=subject_avg,
        subject_toppers=subject_toppers
    )

@app.route('/delete/<int:i>')
def delete(i):
    df = load_df()
    df = df.drop(i).reset_index(drop=True)
    save_df(df)
    return redirect('/faculty')

# 🔥 CLEAR ALL DATA
@app.route('/clear')
def clear():
    df = pd.DataFrame(columns=COLUMNS)
    save_df(df)
    return redirect('/faculty')

@app.route('/logout')
def logout():
    session.pop('logged_in', None)
    return redirect('/')


@app.route('/student_details/<int:idx>')
def student_details(idx):
    df = load_df().fillna("")
    if 0 <= idx < len(df):
        row = df.iloc[idx]
        try:
            subjects = json.loads(row['subjects'])
            marks = json.loads(row['marks'])
        except:
            subjects = []
            marks = []
        
        student_data = {
            'exam': str(row['exam']),
            'semester': str(row['semester']),
            'branch': str(row['branch']),
            'year': str(row['year']),
            'usn': str(row['usn']),
            'name': str(row['name']),
            'subjects': subjects,
            'marks': marks,
            'total': int(row['total']),
            'average': float(row['average']),
            'grade': str(row['grade'])
        }
        return jsonify(student_data)
    return jsonify({'error': 'Student not found'}), 404

@app.route('/edit/<int:i>', methods=['GET', 'POST'])
def edit(i):
    if not session.get('logged_in'):
        return redirect('/faculty_login')
    
    df = load_df().fillna("")
    if i >= len(df):
        return redirect('/faculty')
    
    if request.method == 'POST':
        exam = request.form.get('exam', EXAMS[0])
        semester = request.form.get('semester', SEMESTERS[0])
        branch = request.form.get('branch', '').strip()
        year = request.form.get('year', '').strip()
        usn = request.form.get('usn', '').strip().upper()
        name = request.form.get('name', '')
        
        # Get dynamic subjects and marks
        subjects = []
        marks = []
        for j in range(1, 7):
            subject = request.form.get(f'sub{j}', '').strip()
            mark = int(request.form.get(f'm{j}', '0'))
            if subject:
                subjects.append(subject)
                marks.append(mark)
        
        total = sum(marks)
        scale = 25 * len(marks)
        avg = total / scale * 100 if scale > 0 else 0
        g = grade(marks)
        
        df.loc[i] = [exam, semester, branch, year, usn, name, json.dumps(subjects), json.dumps(marks), total, avg, g]
        save_df(df)
        
        return redirect('/faculty')
    
    # GET request - show edit form
    s = df.iloc[i]
    try:
        subjects = json.loads(s['subjects'])
        marks = json.loads(s['marks'])
    except:
        subjects = []
        marks = []
    
    return render_template("edit.html", s=s, subjects=subjects, marks=marks, exams=EXAMS, semesters=SEMESTERS, branches=BRANCHES, years=YEARS)

if __name__ == '__main__':
    app.run(debug=True)