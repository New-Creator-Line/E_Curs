"""
Сервис пакетного импорта и экспорта данных (CSV, JSON, XML) на чистом SQL.
Реализует Листинг 3.10 (Batch вставка) и межсистемный обмен данными.
"""

import io
import csv
import json
import xml.etree.ElementTree as ET
from db.db_manager import get_connection, release_connection, execute_query

def import_questions_from_json(test_id, json_data):
    """Импорт вопросов из JSON с пакетной вставкой."""
    if isinstance(json_data, str):
        data = json.loads(json_data)
    else:
        data = json_data
        
    conn = get_connection()
    count = 0
    try:
        with conn.cursor() as cur:
            for item in data:
                q_text = item.get('question_text', '').strip()
                diff = int(item.get('difficulty', 1))
                pts = int(item.get('points', 5))
                if not q_text:
                    continue
                    
                cur.execute(
                    "INSERT INTO questions (test_id, question_text, difficulty, points) VALUES (%s, %s, %s, %s) RETURNING question_id;",
                    (test_id, q_text, diff, pts)
                )
                q_id = cur.fetchone()[0]
                count += 1
                
                # Варианты ответов
                for opt in item.get('options', []):
                    opt_text = opt.get('option_text', '').strip()
                    is_corr = bool(opt.get('is_correct', False))
                    if opt_text:
                        cur.execute(
                            "INSERT INTO answer_options (question_id, option_text, is_correct) VALUES (%s, %s, %s);",
                            (q_id, opt_text, is_corr)
                        )
        conn.commit()
        return count
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        release_connection(conn)

def import_questions_from_csv(test_id, csv_text):
    """
    Импорт вопросов из CSV (Листинг 3.10).
    Формат колонок: question_text,difficulty,points,option1,is_correct1,option2,is_correct2...
    """
    reader = csv.reader(io.StringIO(csv_text.strip()), delimiter=';')
    conn = get_connection()
    count = 0
    try:
        with conn.cursor() as cur:
            for row in reader:
                if not row or row[0].startswith('#') or row[0].lower() == 'question_text':
                    continue
                q_text = row[0].strip()
                diff = int(row[1]) if len(row) > 1 and row[1].isdigit() else 1
                pts = int(row[2]) if len(row) > 2 and row[2].isdigit() else 5
                
                cur.execute(
                    "INSERT INTO questions (test_id, question_text, difficulty, points) VALUES (%s, %s, %s, %s) RETURNING question_id;",
                    (test_id, q_text, diff, pts)
                )
                q_id = cur.fetchone()[0]
                count += 1
                
                # Читаем пары: option_text, is_correct
                idx = 3
                while idx < len(row) - 1:
                    opt_text = row[idx].strip()
                    is_corr = row[idx+1].strip().lower() in ('1', 'true', 'да', 'yes')
                    if opt_text:
                        cur.execute(
                            "INSERT INTO answer_options (question_id, option_text, is_correct) VALUES (%s, %s, %s);",
                            (q_id, opt_text, is_corr)
                        )
                    idx += 2
        conn.commit()
        return count
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        release_connection(conn)

def import_questions_from_xml(test_id, xml_text):
    """Импорт вопросов из XML структуры."""
    root = ET.fromstring(xml_text.strip())
    conn = get_connection()
    count = 0
    try:
        with conn.cursor() as cur:
            for q_elem in root.findall('question'):
                q_text = q_elem.findtext('text', '').strip()
                diff = int(q_elem.attrib.get('difficulty', 1))
                pts = int(q_elem.attrib.get('points', 5))
                if not q_text:
                    continue
                    
                cur.execute(
                    "INSERT INTO questions (test_id, question_text, difficulty, points) VALUES (%s, %s, %s, %s) RETURNING question_id;",
                    (test_id, q_text, diff, pts)
                )
                q_id = cur.fetchone()[0]
                count += 1
                
                options_elem = q_elem.find('options')
                if options_elem is not None:
                    for opt_elem in options_elem.findall('option'):
                        opt_text = (opt_elem.text or '').strip()
                        is_corr = opt_elem.attrib.get('correct', 'false').lower() == 'true'
                        if opt_text:
                            cur.execute(
                                "INSERT INTO answer_options (question_id, option_text, is_correct) VALUES (%s, %s, %s);",
                                (q_id, opt_text, is_corr)
                            )
        conn.commit()
        return count
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        release_connection(conn)

def export_students_grades_data():
    sql = """
        SELECT u.user_id, u.full_name, u.email, s.group_name,
               c.title AS course_title, comp.name AS competency_name, lvl.name AS level_name,
               se.status AS enrollment_status, se.completed_modules, c.modules_count,
               ROUND((se.completed_modules::numeric * 100.0 / NULLIF(c.modules_count, 0)), 1) AS progress_percent,
               se.enrolled_at, se.last_activity
        FROM student_enrollments se
        JOIN users u ON se.student_id = u.user_id
        JOIN students s ON u.user_id = s.user_id
        JOIN courses c ON se.course_id = c.course_id
        JOIN competencies comp ON c.competency_id = comp.competency_id
        JOIN levels lvl ON c.level_id = lvl.level_id
        ORDER BY s.group_name, u.full_name;
    """
    return execute_query(sql, fetch_all=True)

def export_to_csv():
    rows = export_students_grades_data()
    output = io.StringIO()
    writer = csv.writer(output, delimiter=';')
    writer.writerow(['ID', 'ФИО Студента', 'E-mail', 'Группа', 'Курс', 'Компетенция', 'Уровень', 'Статус', 'Пройдено модулей', 'Всего модулей', 'Прогресс %', 'Дата зачисления'])
    for r in rows:
        writer.writerow([
            r['user_id'], r['full_name'], r['email'], r['group_name'],
            r['course_title'], r['competency_name'], r['level_name'],
            r['enrollment_status'], r['completed_modules'], r['modules_count'],
            r['progress_percent'], str(r['enrolled_at'])[:19]
        ])
    return output.getvalue().encode('utf-8-sig')

def export_to_json():
    rows = export_students_grades_data()
    # Конвертируем datetime в str
    for r in rows:
        r['enrolled_at'] = str(r['enrolled_at'])
        r['last_activity'] = str(r['last_activity'])
        r['progress_percent'] = float(r['progress_percent']) if r['progress_percent'] is not None else 0.0
    return json.dumps(rows, ensure_ascii=False, indent=2).encode('utf-8')

def export_to_xml():
    rows = export_students_grades_data()
    root = ET.Element('students_grades_report')
    for r in rows:
        item = ET.SubElement(root, 'record')
        for k, v in r.items():
            child = ET.SubElement(item, k)
            child.text = str(v)
    return ET.tostring(root, encoding='utf-8', xml_declaration=True)
