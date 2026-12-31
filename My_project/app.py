import os
import sqlite3
import re
from flask import Flask, render_template, request, redirect, url_for, flash, session
import openpyxl

app = Flask(__name__)
app.secret_key = 'taqwim_secret_key_v2'
DB_NAME = 'database.db'

# Translations dictionary
TRANSLATIONS = {
    'ar': {
        'title': 'برنامج نقاط التقويم المدرسي',
        'import_excel': 'استيراد ملف Excel',
        'search_placeholder': 'ابحث عن تلميذ...',
        'class_label': 'الفوج:',
        'add_student': 'إضافة تلميذ',
        'students_list': 'قائمة التلاميذ وتثمين التقويم (المجموع / 20)',
        'total_students': 'عدد التلاميذ:',
        'participation': 'المشاركة',
        'behavior': 'السلوك',
        'notebook': 'الكراس',
        'homework': 'الواجبات',
        'total': 'المجموع',
        'actions': 'إجراءات',
        'evaluation': 'التقييم',
        'delete': 'حذف',
        'edit': 'تعديل',
        'settings': 'الإعدادات',
        'report': 'تقرير الإحصائيات (PDF)',
        'dark_mode': 'الوضع الداكن',
        'light_mode': 'الوضع الفاتح',
        'language': 'اللغة',
        'prof_name': 'اسم الأستاذ',
        'subject': 'المادة',
        'school_name': 'اسم الثانوية',
        'school_year': 'السنة الدراسية',
        'save': 'حفظ التغييرات',
        'back': 'العودة',
    },
    'fr': {
        'title': "Programme d'Évaluation Scolaire",
        'import_excel': 'Importer Excel',
        'search_placeholder': 'Rechercher un élève...',
        'class_label': 'Classe:',
        'add_student': 'Ajouter un élève',
        'students_list': 'Liste des élèves et Évaluation (Total / 20)',
        'total_students': "Nombre d'élèves:",
        'participation': 'Participation',
        'behavior': 'Comportement',
        'notebook': 'Cahier',
        'homework': 'Devoirs',
        'total': 'Total',
        'actions': 'Actions',
        'evaluation': 'Évaluation',
        'delete': 'Supprimer',
        'edit': 'Modifier',
        'settings': 'Paramètres',
        'report': 'Rapport Statistique (PDF)',
        'dark_mode': 'Mode Sombre',
        'light_mode': 'Mode Clair',
        'language': 'Langue',
        'prof_name': "Nom de l'Enseignant",
        'subject': 'Matière',
        'school_name': 'Nom du Lycée',
        'school_year': 'Année Scolaire',
        'save': 'Enregistrer',
        'back': 'Retour',
    },
    'en': {
        'title': 'School Evaluation Program',
        'import_excel': 'Import Excel',
        'search_placeholder': 'Search student...',
        'class_label': 'Class:',
        'add_student': 'Add Student',
        'students_list': 'Students List & Evaluation (Total / 20)',
        'total_students': 'Total Students:',
        'participation': 'Participation',
        'behavior': 'Behavior',
        'notebook': 'Notebook',
        'homework': 'Homework',
        'total': 'Total',
        'actions': 'Actions',
        'evaluation': 'Evaluate',
        'delete': 'Delete',
        'edit': 'Edit',
        'settings': 'Settings',
        'report': 'Statistics Report (PDF)',
        'dark_mode': 'Dark Mode',
        'light_mode': 'Light Mode',
        'language': 'Language',
        'prof_name': 'Teacher Name',
        'subject': 'Subject',
        'school_name': 'High School Name',
        'school_year': 'School Year',
        'save': 'Save Changes',
        'back': 'Back',
    }
}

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
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS settings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            prof_name TEXT,
            subject TEXT,
            school_name TEXT,
            school_year TEXT,
            language TEXT DEFAULT 'ar',
            theme TEXT DEFAULT 'light'
        )
    ''')
    cursor.execute('SELECT COUNT(*) FROM settings')
    if cursor.fetchone()[0] == 0:
        cursor.execute('''
            INSERT INTO settings (prof_name, subject, school_name, school_year, language, theme)
            VALUES (?, ?, ?, ?, ?, ?)
        ''', ('الأستاذ', 'المادة', 'ثانوية', '2026-2027', 'ar', 'light'))
    conn.commit()
    conn.close()

init_db()

def get_settings():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('SELECT * FROM settings LIMIT 1')
    s = cursor.fetchone()
    conn.close()
    return s

def clean_class_title(raw_title, sheet_name):
    if not raw_title:
        return f"الفوج {sheet_name}"
    
    fawj_match = re.search(r'الفوج التربوي\s*[:\-]\s*([^مادة]+)', raw_title)
    mada_match = re.search(r'مادة\s*[:\-]\s*(.*)', raw_title)
    
    fawj = fawj_match.group(1).strip() if fawj_match else ""
    mada = mada_match.group(1).strip() if mada_match else ""
    
    fawj = re.sub(r'\s+', ' ', fawj)
    mada = re.sub(r'\s+', ' ', mada)
    
    if fawj and mada:
        return f"{fawj} ({mada})"
    elif fawj:
        return fawj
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
    selected_class = None
    if selected_class_id:
        cursor.execute('SELECT * FROM classes WHERE id = ?', (selected_class_id,))
        selected_class = cursor.fetchone()
        
        if search_query:
            cursor.execute('''
                SELECT * FROM students 
                WHERE class_id = ? AND (nom LIKE ? OR prenom LIKE ?)
            ''', (selected_class_id, f'%{search_query}%', f'%{search_query}%'))
        else:
            cursor.execute('SELECT * FROM students WHERE class_id = ? ORDER BY nom, prenom', (selected_class_id,))
        students = cursor.fetchall()
    elif classes:
        selected_class = classes[0]
        selected_class_id = selected_class['id']
        if search_query:
            cursor.execute('''
                SELECT * FROM students 
                WHERE class_id = ? AND (nom LIKE ? OR prenom LIKE ?)
            ''', (selected_class_id, f'%{search_query}%', f'%{search_query}%'))
        else:
            cursor.execute('SELECT * FROM students WHERE class_id = ? ORDER BY nom, prenom', (selected_class_id,))
        students = cursor.fetchall()
        
    settings = get_settings()
    lang = settings['language'] if settings else 'ar'
    t = TRANSLATIONS.get(lang, TRANSLATIONS['ar'])
    
    conn.close()
    return render_template('index.html', classes=classes, students=students, selected_class_id=selected_class_id, 
                           selected_class=selected_class, search_query=search_query, settings=settings, t=t, lang=lang)

@app.route('/settings', methods=['GET', 'POST'])
def settings_page():
    conn = get_db()
    cursor = conn.cursor()
    if request.method == 'POST':
        prof_name = request.form.get('prof_name', '').strip()
        subject = request.form.get('subject', '').strip()
        school_name = request.form.get('school_name', '').strip()
        school_year = request.form.get('school_year', '').strip()
        language = request.form.get('language', 'ar')
        theme = request.form.get('theme', 'light')
        
        cursor.execute('''
            UPDATE settings SET prof_name = ?, subject = ?, school_name = ?, school_year = ?, language = ?, theme = ?
            WHERE id = 1
        ''', (prof_name, subject, school_name, school_year, language, theme))
        conn.commit()
        flash('تم حفظ الإعدادات بنجاح', 'success')
        return redirect(url_for('settings_page'))
        
    cursor.execute('SELECT * FROM settings LIMIT 1')
    settings = cursor.fetchone()
    conn.close()
    lang = settings['language'] if settings else 'ar'
    t = TRANSLATIONS.get(lang, TRANSLATIONS['ar'])
    return render_template('settings.html', settings=settings, t=t, lang=lang)

@app.route('/edit_class/<int:class_id>', methods=['POST'])
def edit_class(class_id):
    name = request.form.get('name', '').strip()
    if name:
        conn = get_db()
        cursor = conn.cursor()
        cursor.execute('UPDATE classes SET name = ? WHERE id = ?', (name, class_id))
        conn.commit()
        conn.close()
        flash('تم تحديث اسم القسم بنجاح', 'success')
    return redirect(url_for('index', class_id=class_id))

@app.route('/report/<int:class_id>')
def report(class_id):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('SELECT * FROM classes WHERE id = ?', (class_id,))
    c_class = cursor.fetchone()
    
    cursor.execute('SELECT * FROM students WHERE class_id = ? ORDER BY nom, prenom', (class_id,))
    students = cursor.fetchall()
    settings = get_settings()
    conn.close()
    
    if not c_class:
        flash('القسم غير موجود', 'danger')
        return redirect(url_for('index'))
        
    lang = settings['language'] if settings else 'ar'
    t = TRANSLATIONS.get(lang, TRANSLATIONS['ar'])
    
    # Calculate statistics
    total_students = len(students)
    student_data = []
    total_sum = 0
    for s in students:
        tot = s['participation'] + s['behavior'] + s['notebook'] + s['homework']
        total_sum += tot
        student_data.append({'s': s, 'total': tot})
        
    avg_total = (total_sum / total_students) if total_students > 0 else 0
    
    return render_template('report.html', c_class=c_class, student_data=student_data, avg_total=avg_total, total_students=total_students, settings=settings, t=t, lang=lang)

@app.route('/upload', methods=['GET', 'POST'])
def upload():
    settings = get_settings()
    lang = settings['language'] if settings else 'ar'
    t = TRANSLATIONS.get(lang, TRANSLATIONS['ar'])
    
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
            
    return render_template('upload.html', settings=settings, t=t, lang=lang)

@app.route('/add_class', methods=['POST'])
def add_class():
    name = request.form.get('name', '').strip()
    if name:
        conn = get_db()
        cursor = conn.cursor()
        cursor.execute('INSERT INTO classes (name) VALUES (?)', (name,))
        class_id = cursor.lastrowid
        conn.commit()
        conn.close()
        flash('تم إضافة القسم بنجاح', 'success')
        return redirect(url_for('index', class_id=class_id))
    flash('يرجى إدخال اسم القسم', 'danger')
    return redirect(url_for('index'))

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
    settings = get_settings()
    conn.close()
    
    if not student:
        flash('التلميذ غير موجود', 'danger')
        return redirect(url_for('index'))
        
    total = student['participation'] + student['behavior'] + student['notebook'] + student['homework']
    lang = settings['language'] if settings else 'ar'
    t = TRANSLATIONS.get(lang, TRANSLATIONS['ar'])
    return render_template('student.html', student=student, total=total, settings=settings, t=t, lang=lang)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
