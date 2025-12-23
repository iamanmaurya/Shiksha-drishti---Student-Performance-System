import json
import pandas as pd
import platform
import subprocess
from flask import Flask, request, jsonify
from flask_sqlalchemy import SQLAlchemy
from flask_cors import CORS
import os

app = Flask(__name__)
CORS(app)

# Database & Excel Configuration
basedir = os.path.abspath(os.path.dirname(__file__))
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(basedir, 'students.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
EXCEL_FILE = os.path.join(basedir, 'Student_Data.xlsx')

# --- Database Model ---
class Student(db.Model):
    id = db.Column(db.String(50), primary_key=True)
    enrollment_number = db.Column(db.String(50), unique=True, nullable=False)
    student_name = db.Column(db.String(100), nullable=False)
    password = db.Column(db.String(100), nullable=False)
    course = db.Column(db.String(50))
    semester = db.Column(db.String(20))
    subjects_json = db.Column(db.Text, nullable=False, default="[]")
    attendance_marks = db.Column(db.Float, default=0.0)
    internship_marks = db.Column(db.Float, default=0.0)
    project_marks = db.Column(db.Float, default=0.0)
    timestamp = db.Column(db.String(50))

    def to_dict(self):
        data = {c.name: getattr(self, c.name) for c in self.__table__.columns}
        data['subjects'] = json.loads(self.subjects_json)
        return data

with app.app_context():
    db.create_all()

# --- Excel Sync Logic ---
def sync_with_excel():
    students = Student.query.all()
    data_list = []
    
    for s in students:
        subjects = json.loads(s.subjects_json)
        subj_str = ", ".join([f"{sub['name']} (E:{sub['exam']}+I:{sub['internal']})" for sub in subjects])
        theory_total = sum([sub['exam'] + sub['internal'] for sub in subjects])
        grand_total = theory_total + s.attendance_marks + s.internship_marks + s.project_marks
        
        data_list.append({
            'Enrollment': s.enrollment_number, 'Name': s.student_name, 'Course': s.course,
            'Semester': s.semester, 'Subjects': subj_str, 'Attendance': s.attendance_marks,
            'Internship': s.internship_marks, 'Project': s.project_marks, 'Grand Total': grand_total
        })

    if data_list:
        pd.DataFrame(data_list).to_excel(EXCEL_FILE, index=False)
    elif os.path.exists(EXCEL_FILE):
        os.remove(EXCEL_FILE)

# --- Routes ---
@app.route('/')
def index():
    with open('index.html', 'r', encoding='utf-8') as f:
        return f.read()

@app.route('/api/students', methods=['GET'])
def get_students():
    return jsonify([s.to_dict() for s in Student.query.all()])

@app.route('/api/students', methods=['POST'])
def add_student():
    data = request.json
    if Student.query.filter_by(enrollment_number=data['enrollment_number']).first():
        return jsonify({'error': 'Enrollment exists'}), 400
    
    subjects = data.get('subjects', [])
    data['subjects_json'] = json.dumps(subjects)
    del data['subjects']
    
    db.session.add(Student(**data))
    db.session.commit()
    sync_with_excel()
    return jsonify({'message': 'Saved'}), 201

@app.route('/api/students/<id>', methods=['DELETE'])
def delete_student(id):
    student = Student.query.get(id)
    if student:
        db.session.delete(student)
        db.session.commit()
        sync_with_excel()
    return jsonify({'message': 'Deleted'})

# --- NEW: OPEN EXCEL ROUTE ---
@app.route('/api/open-excel', methods=['GET'])
def open_excel():
    if not os.path.exists(EXCEL_FILE):
        return jsonify({'error': 'Excel file not created yet (Add a student first)'}), 404
    
    try:
        # Operating System check karke file open karega
        if platform.system() == "Windows":
            os.startfile(EXCEL_FILE)
        elif platform.system() == "Darwin": # macOS
            subprocess.call(["open", EXCEL_FILE])
        else: # Linux
            subprocess.call(["xdg-open", EXCEL_FILE])
        return jsonify({'message': 'Opening Excel...'})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    with app.app_context():
        sync_with_excel()
    app.run(debug=True)