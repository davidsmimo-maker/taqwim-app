import os
import sqlite3
import re
from flask import Flask, render_template, request, redirect, url_for, flash
import openpyxl

app = Flask(__name__)
app.secret_key = 'taqwim_secret_key'
DB_NAME = 'database.db'

def get_db():
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS classes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            class_id INTEGER,
            nom TEXT NOT NULL,
            prenom TEXT NOT NULL,
            participation REAL DEFAULT 5.0,
            behavior REAL DEFAULT 5.0,
            notebook REAL DEFAULT 5.0,
            homework REAL DEFAULT 5.0,
            FOREIGN KEY (class_id) REFERENCES classes (id)
        )
    ''')
    conn.commit()
    conn.close()

init_db()

def clean_class_title(raw_title, sheet_name):
    if not raw_title:
        return f"الفوج {sheet_name}"
    
    fوج_match = re.search(r'الفوج التربوي\s*[:\-]\s*([^مادة]+)', raw_title)
    mada_match = re.search(r'مادة\s*[:\-]\s*(.*)', raw_title)
    
    fوج = fوج_match.group(1).strip() if fوج_match else ""
    mada = mada_match.group(1).strip() if mada_match else ""
    
    # Clean extra whitespace
    fوج = re.sub(r'\s+', ' ', فوج)
    mada = re.sub(r'\s+', ' ', mada)
    
    if فوج and mada:
        return f"{fوج} ({mada})"
    elif فوج:
        return فوج
    elif mada:
        return f"مادة {mada}"
        
    return f"الفوج {sheet_name}"

@app.route('/')
def index():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('SELECT * FROM classes')
    classes = cursor.fetchall()
    
    selected_class_id = request.args.get('class_id', type=int)
    search_query = request.args.get('q', '')
    
    students = []
    if selected_class_id:
        if search_query:
            cursor.execute('''
                SELECT * FROM students 
                WHERE class_id = ? AND (nom LIKE ? OR prenom LIKE ?)
            ''', (selected_class_id, f'%{search_query}%', f'%{search_query}%'))
        else:
            cursor.execute('SELECT * FROM students WHERE class_id = ? ORDER BY nom, prenom', (selected_class_id,))
        students = cursor.fetchall()
    elif classes:
        selected_class_id = classes[0]['id']
        if search_query:
            cursor.execute('''
                SELECT * FROM students 
                WHERE class_id = ? AND (nom LIKE ? OR prenom LIKE ?)
            ''', (selected_class_id, f'%{search_query}%', f'%{search_query}%'))
        else:
            cursor.execute('SELECT * FROM students WHERE class_id = ? ORDER BY nom, prenom', (selected_class_id,))
        students = cursor.fetchall()
        
    conn.close()
    return render_template('index.html', classes=classes, students=students, selected_class_id=selected_class_id, search_query=search_query)

@app.route('/upload', methods=['GET', 'POST'])
def upload():
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('لا يوجد ملف مرفق', 'danger')
            return redirect(request.url)
        file = request.files['file']
        if file.filename == '':
            flash('لم يتم اختيار أي ملف', 'danger')
            return redirect(request.url)
        
        if file and file.filename.endswith('.xlsx'):
            filepath = os.path.join('temp.xlsx')
            file.save(filepath)
            
            try:
                wb = openpyxl.load_workbook(filepath, data_only=True)
                conn = get_db()
                cursor = conn.cursor()
                
                total_classes_imported = 0
                total_students_imported = 0
                
                for sheet_name in wb.sheetnames:
                    if sheet_name.lower() == 'worksheet':
                        continue
                        
                    sheet = wb[sheet_name]
                    
                    raw_title = ""
                    for r in range(1, 7):
                        val = sheet.cell(row=r, column=1).value
                        if val and ('الفوج التربوي' in str(val) or 'مادة' in str(val)):
                            raw_title = str(val).strip()
                            break
                    
                    class_title = clean_class_title(raw_title, sheet_name)
                    
                    cursor.execute('INSERT INTO classes (name) VALUES (?)', (class_title,))
                    class_id = cursor.lastrowid
                    total_classes_imported += 1
                    
                    header_row = 7
                    nom_col = 2
                    prenom_col = 3
                    
                    for r in range(1, 12):
                        for c in range(1, 10):
                            v = str(sheet.cell(row=r, column=c).value).strip().lower()
                            if v in ['nom', 'اللقب']:
                                nom_col = c
                                header_row = r
                            elif v in ['prenom', 'الاسم']:
                                prenom_col = c
                        if nom_col and prenom_col:
                            break
                    
                    sheet_count = 0
                    for row in sheet.iter_rows(min_row=header_row + 1):
                        if len(row) >= max(nom_col, prenom_col):
                            nom_val = row[nom_col - 1].value
                            prenom_val = row[prenom_col - 1].value
                            
                            if nom_val and prenom_val:
                                nom_str = str(nom_val).strip()
                                prenom_str = str(prenom_val).strip()
                                
                                skip_words = ['رقم التعريف', 'matricule', 'اللقب', 'nom', 'الاسم', 'prenom', 'تاريخ الميلاد']
                                if nom_str.lower() in skip_words or prenom_str.lower() in skip_words or not nom_str:
                                    continue
                                    
                                cursor.execute('''
                                    INSERT INTO students (class_id, nom, prenom, participation, behavior, notebook, homework)
                                    VALUES (?, ?, ?, 5.0, 5.0, 5.0, 5.0)
                                ''', (class_id, nom_str, prenom_str))
                                sheet_count += 1
                                total_students_imported += 1
                                
                    if sheet_count == 0:
                        cursor.execute('DELETE FROM classes WHERE id = ?', (class_id,))
                        total_classes_imported -= 1
                        
                conn.commit()
                conn.close()
                os.remove(filepath)
                
                flash(f'تم استيراد {total_classes_imported} أقسام بنجاح بإجمالي {total_students_imported} تلميذ!', 'success')
                return redirect(url_for('index'))
                
            except Exception as e:
                if os.path.exists(filepath):
                    os.remove(filepath)
                flash(f'حدث خطأ أثناء قراءة الملف: {str(e)}', 'danger')
                return redirect(request.url)
        else:
            flash('الرجاء رفع ملف Excel بصيغة .xlsx صالح', 'danger')
            
    return render_template('upload.html')

@app.route('/add_student/<int:class_id>', methods=['POST'])
def add_student(class_id):
    nom = request.form.get('nom', '').strip()
    prenom = request.form.get('prenom', '').strip()
    if nom and prenom:
        conn = get_db()
        cursor = conn.cursor()
        cursor.execute('''
            INSERT INTO students (class_id, nom, prenom, participation, behavior, notebook, homework)
            VALUES (?, ?, ?, 5.0, 5.0, 5.0, 5.0)
        ''', (class_id, nom, prenom))
        conn.commit()
        conn.close()
        flash('تم إضافة التلميذ بنجاح', 'success')
    else:
        flash('يرجى إدخال اللقب والاسم', 'danger')
    return redirect(url_for('index', class_id=class_id))

@app.route('/edit_student/<int:student_id>', methods=['POST'])
def edit_student(student_id):
    nom = request.form.get('nom', '').strip()
    prenom = request.form.get('prenom', '').strip()
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('SELECT class_id FROM students WHERE id = ?', (student_id,))
    s = cursor.fetchone()
    if s and nom and prenom:
        cursor.execute('UPDATE students SET nom = ?, prenom = ? WHERE id = ?', (nom, prenom, student_id))
        conn.commit()
        flash('تم تحديث بيانات التلميذ بنجاح', 'success')
    conn.close()
    return redirect(url_for('student_detail', student_id=student_id))

@app.route('/delete_student/<int:student_id>', methods=['POST'])
def delete_student(student_id):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('SELECT class_id FROM students WHERE id = ?', (student_id,))
    s = cursor.fetchone()
    class_id = s['class_id'] if s else None
    
    cursor.execute('DELETE FROM students WHERE id = ?', (student_id,))
    conn.commit()
    conn.close()
    flash('تم حذف التلميذ بنجاح', 'warning')
    if class_id:
        return redirect(url_for('index', class_id=class_id))
    return redirect(url_for('index'))

@app.route('/delete_class/<int:class_id>', methods=['POST'])
def delete_class(class_id):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('DELETE FROM students WHERE class_id = ?', (class_id,))
    cursor.execute('DELETE FROM classes WHERE id = ?', (class_id,))
    conn.commit()
    conn.close()
    flash('تم حذف القسم وجميع تلاميذه بنجاح', 'danger')
    return redirect(url_for('index'))

@app.route('/update_point/<int:student_id>', methods=['POST'])
def update_point(student_id):
    field = request.form.get('field')
    delta = request.form.get('delta', type=float)
    mode = request.form.get('mode', 'delta')
    
    valid_fields = ['participation', 'behavior', 'notebook', 'homework']
    if field not in valid_fields:
        return {'status': 'error', 'message': 'حقل غير صالح'}, 400
        
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute(f'SELECT {field} FROM students WHERE id = ?', (student_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return {'status': 'error', 'message': 'التلميذ غير موجود'}, 404
        
    current_val = row[field]
    if mode == 'delta':
        new_val = current_val + delta
    else:
        new_val = delta
        
    new_val = max(0.0, min(5.0, new_val))
    
    cursor.execute(f'UPDATE students SET {field} = ? WHERE id = ?', (new_val, student_id))
    conn.commit()
    
    cursor.execute('SELECT participation, behavior, notebook, homework FROM students WHERE id = ?', (student_id,))
    s = cursor.fetchone()
    total = s['participation'] + s['behavior'] + s['notebook'] + s['homework']
    
    conn.close()
    
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.accept_mimetypes.accept_json:
        return {'status': 'success', 'new_val': new_val, 'total': total}
        
    return redirect(request.referrer or url_for('index'))

@app.route('/student/<int:student_id>')
def student_detail(student_id):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('SELECT s.*, c.name as class_name FROM students s JOIN classes c ON s.class_id = c.id WHERE s.id = ?', (student_id,))
    student = cursor.fetchone()
    conn.close()
    
    if not student:
        flash('التلميذ غير موجود', 'danger')
        return redirect(url_for('index'))
        
    total = student['participation'] + student['behavior'] + student['notebook'] + student['homework']
    return render_template('student.html', student=student, total=total)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
