"""
Сервис бизнес-аналитики и расчет метрик дашборда на чистом SQL.
Реализует Листинг 3.4 и агрегатные оконные функции.
"""

from db.db_manager import execute_query

def get_kpi_metrics():
    """Сводные ключевые показатели эффективности (KPI)."""
    students_count = execute_query("SELECT COUNT(*) AS cnt FROM students;", fetch_one=True)['cnt']
    courses_count = execute_query("SELECT COUNT(*) AS cnt FROM courses WHERE status = 'active';", fetch_one=True)['cnt']
    enrollments_count = execute_query("SELECT COUNT(*) AS cnt FROM student_enrollments;", fetch_one=True)['cnt']
    completed_count = execute_query("SELECT COUNT(*) AS cnt FROM student_enrollments WHERE status = 'completed';", fetch_one=True)['cnt']
    orders_count = execute_query("SELECT COUNT(*) AS cnt FROM orders WHERE status = 'paid';", fetch_one=True)['cnt']
    
    finance = execute_query("""
        SELECT COALESCE(SUM(total_amount_byn), 0) AS total_byn
        FROM orders WHERE status = 'paid';
    """, fetch_one=True)
    
    avg_score = execute_query("SELECT ROUND(COALESCE(AVG(percentage), 0), 1) AS avg_p FROM test_results;", fetch_one=True)['avg_p']
    
    conversion_rate = round(completed_count * 100.0 / enrollments_count, 1) if enrollments_count > 0 else 0.0
    
    return {
        'students_count': students_count,
        'courses_count': courses_count,
        'enrollments_count': enrollments_count,
        'completed_count': completed_count,
        'orders_count': orders_count,
        'total_revenue_byn': float(finance['total_byn']),
        'avg_score_percent': float(avg_score),
        'conversion_rate': conversion_rate
    }

def get_competency_level_analytics():
    """
    Аналитический SQL-запрос для расчета сводных метрик по матрице компетенций и уровней (Листинг 3.4).
    """
    sql = """
        SELECT
            c.competency_id,
            c.name AS competency_name,
            l.level_id,
            l.name AS level_name,
            l.rank_no,
            COUNT(tr.result_id) AS total_attempts,
            COALESCE(ROUND(AVG(tr.percentage), 2), 0) AS avg_score_percent,
            COUNT(DISTINCT se.student_id) AS enrolled_students,
            COALESCE(SUM(CASE WHEN se.status = 'completed' THEN 1 ELSE 0 END), 0) AS completed_count
        FROM competencies c
        CROSS JOIN levels l
        LEFT JOIN tests t ON t.competency_id = c.competency_id AND t.test_type = 'ENTRY'
        LEFT JOIN test_results tr ON tr.test_id = t.test_id AND tr.level_id = l.level_id
        LEFT JOIN courses cr ON cr.competency_id = c.competency_id AND cr.level_id = l.level_id
        LEFT JOIN student_enrollments se ON se.course_id = cr.course_id
        GROUP BY c.competency_id, c.name, l.level_id, l.name, l.rank_no
        ORDER BY c.competency_id, l.rank_no;
    """
    rows = execute_query(sql, fetch_all=True)
    # Преобразование Decimal в float для JSON
    for r in rows:
        r['avg_score_percent'] = float(r['avg_score_percent'])
        r['total_attempts'] = int(r['total_attempts'])
        r['enrolled_students'] = int(r['enrolled_students'])
        r['completed_count'] = int(r['completed_count'])
    return rows

def get_course_popularity():
    """Популярность курсов по числу зачислений и выручке."""
    sql = """
        SELECT c.course_id, c.title, comp.name AS comp_name, lvl.name AS lvl_name,
               COUNT(se.enrollment_id) AS total_students,
               COALESCE(SUM(oi.price_byn), 0) AS revenue_byn
        FROM courses c
        JOIN competencies comp ON c.competency_id = comp.competency_id
        JOIN levels lvl ON c.level_id = lvl.level_id
        LEFT JOIN student_enrollments se ON c.course_id = se.course_id
        LEFT JOIN order_items oi ON c.course_id = oi.course_id
        GROUP BY c.course_id, c.title, comp.name, lvl.name
        ORDER BY total_students DESC, revenue_byn DESC;
    """
    rows = execute_query(sql, fetch_all=True)
    for r in rows:
        r['revenue_byn'] = float(r['revenue_byn'])
        r['total_students'] = int(r['total_students'])
    return rows

def get_recent_audit_logs(limit=25):
    sql = """
        SELECT a.log_id, a.user_id, u.email, u.full_name, a.action, a.details, a.created_at
        FROM audit_logs a
        LEFT JOIN users u ON a.user_id = u.user_id
        ORDER BY a.created_at DESC
        LIMIT %s;
    """
    return execute_query(sql, (limit,), fetch_all=True)
