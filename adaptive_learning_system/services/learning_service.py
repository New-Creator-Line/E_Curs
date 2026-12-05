"""
Сервис мониторинга учебного процесса и освоения модулей на чистом SQL.
Реализует расчет доли пройденных модулей по формуле (2.4).
"""

from db.db_manager import execute_query

def get_student_enrollments(student_id):
    """
    Получение списка назначенных курсов студента с расчетом прогресса (2.4):
    D = (completed_modules / modules_count) * 100%
    """
    sql = """
        SELECT se.enrollment_id, se.student_id, se.course_id, se.status,
               se.completed_modules, c.modules_count,
               se.enrolled_at, se.last_activity,
               c.title AS course_title, c.description AS course_description,
               comp.name AS competency_name, lvl.name AS level_name,
               u.full_name AS mentor_name,
               ROUND((se.completed_modules::numeric * 100.0 / NULLIF(c.modules_count, 0)), 1) AS progress_percent
        FROM student_enrollments se
        JOIN courses c ON se.course_id = c.course_id
        JOIN competencies comp ON c.competency_id = comp.competency_id
        JOIN levels lvl ON c.level_id = lvl.level_id
        JOIN mentors m ON c.mentor_id = m.user_id
        JOIN users u ON m.user_id = u.user_id
        WHERE se.student_id = %s
        ORDER BY se.last_activity DESC;
    """
    return execute_query(sql, (student_id,), fetch_all=True)

def advance_course_progress(student_id, course_id):
    """
    Изучение очередного модуля. Увеличивает completed_modules на 1.
    Если достигнуто 100%, переводит статус в 'completed'.
    """
    # Получим общее количество модулей
    course = execute_query("SELECT modules_count FROM courses WHERE course_id = %s;", (course_id,), fetch_one=True)
    if not course:
        raise ValueError("Курс не найден.")
    modules_count = course['modules_count']
    
    enroll = execute_query(
        "SELECT enrollment_id, completed_modules, status FROM student_enrollments WHERE student_id = %s AND course_id = %s;",
        (student_id, course_id), fetch_one=True
    )
    if not enroll:
        raise ValueError("Студент не зачислен на данный курс.")
        
    current_completed = enroll['completed_modules']
    new_completed = min(current_completed + 1, modules_count)
    new_status = 'completed' if new_completed >= modules_count else 'in_progress'
    
    update_sql = """
        UPDATE student_enrollments
        SET completed_modules = %s, status = %s, last_activity = NOW()
        WHERE student_id = %s AND course_id = %s
        RETURNING enrollment_id, completed_modules, status;
    """
    res = execute_query(update_sql, (new_completed, new_status, student_id, course_id), fetch_one=True, commit=True)
    
    execute_query("INSERT INTO audit_logs (user_id, action, details) VALUES (%s, %s, %s);",
                  (student_id, 'MODULE_COMPLETED', 
                   f'{{"course_id": {course_id}, "completed_modules": {new_completed}, "status": "{new_status}"}}'), commit=True)
                   
    res['modules_count'] = modules_count
    res['progress_percent'] = round(new_completed * 100.0 / modules_count, 1) if modules_count > 0 else 100.0
    return res
