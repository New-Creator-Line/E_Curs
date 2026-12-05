"""
Сервис курсов и модулей на чистом SQL.
Полноценный CRUD для менторов и администраторов, фильтрация, поиск, сортировка.
"""

from db.db_manager import execute_query

def get_courses(competency_id=None, level_id=None, search=None, sort_by='course_id', status='active'):
    conditions = []
    params = []
    
    if status:
        conditions.append("c.status = %s")
        params.append(status)
    if competency_id:
        conditions.append("c.competency_id = %s")
        params.append(int(competency_id))
    if level_id:
        conditions.append("c.level_id = %s")
        params.append(int(level_id))
    if search:
        conditions.append("(c.title ILIKE %s OR c.description ILIKE %s)")
        params.extend([f"%{search}%", f"%{search}%"])
        
    where_clause = "WHERE " + " AND ".join(conditions) if conditions else ""
    
    allowed_sorts = {
        'course_id': 'c.course_id ASC',
        'title': 'c.title ASC',
        'price_asc': 'c.price_byn ASC',
        'price_desc': 'c.price_byn DESC',
        'created_at': 'c.created_at DESC'
    }
    order_clause = f"ORDER BY {allowed_sorts.get(sort_by, 'c.course_id ASC')}"
    
    sql = f"""
        SELECT c.course_id, c.title, c.description, c.price_byn, c.modules_count, c.status, c.created_at,
               comp.competency_id, comp.name AS competency_name,
               lvl.level_id, lvl.name AS level_name,
               u.full_name AS mentor_name, m.position AS mentor_position
        FROM courses c
        JOIN competencies comp ON c.competency_id = comp.competency_id
        JOIN levels lvl ON c.level_id = lvl.level_id
        JOIN mentors m ON c.mentor_id = m.user_id
        JOIN users u ON m.user_id = u.user_id
        {where_clause}
        {order_clause};
    """
    return execute_query(sql, tuple(params), fetch_all=True)

def get_course_by_id(course_id):
    sql = """
        SELECT c.course_id, c.title, c.description, c.price_byn, c.modules_count, c.status, c.created_at,
               comp.competency_id, comp.name AS competency_name,
               lvl.level_id, lvl.name AS level_name,
               u.full_name AS mentor_name, m.position AS mentor_position
        FROM courses c
        JOIN competencies comp ON c.competency_id = comp.competency_id
        JOIN levels lvl ON c.level_id = lvl.level_id
        JOIN mentors m ON c.mentor_id = m.user_id
        JOIN users u ON m.user_id = u.user_id
        WHERE c.course_id = %s;
    """
    course = execute_query(sql, (course_id,), fetch_one=True)
    if not course:
        return None
    modules = execute_query(
        "SELECT module_id, order_num, title, description FROM course_modules WHERE course_id = %s ORDER BY order_num;",
        (course_id,), fetch_all=True
    )
    course['modules'] = modules
    return course

def create_course(title, description, competency_id, level_id, mentor_id, price_byn, modules):
    modules_count = len(modules) if modules else 1
    sql = """
        INSERT INTO courses (title, description, competency_id, level_id, mentor_id, price_byn, modules_count, status)
        VALUES (%s, %s, %s, %s, %s, %s, %s, 'active')
        RETURNING course_id;
    """
    res = execute_query(sql, (title, description, competency_id, level_id, mentor_id, price_byn, modules_count), 
                        fetch_one=True, commit=True)
    course_id = res['course_id']
    
    if modules:
        for idx, mod in enumerate(modules, start=1):
            m_title = mod.get('title', f'Модуль {idx}')
            m_desc = mod.get('description', '')
            execute_query(
                "INSERT INTO course_modules (course_id, order_num, title, description) VALUES (%s, %s, %s, %s);",
                (course_id, idx, m_title, m_desc), commit=True
            )
    return course_id

def update_course(course_id, title, description, price_byn, status):
    sql = """
        UPDATE courses 
        SET title = %s, description = %s, price_byn = %s, status = %s
        WHERE course_id = %s
        RETURNING course_id;
    """
    return execute_query(sql, (title, description, price_byn, status, course_id), fetch_one=True, commit=True)

def delete_course(course_id):
    # Каскадное удаление модулей и корзин, проверка заказов
    return execute_query("DELETE FROM courses WHERE course_id = %s RETURNING course_id;", 
                         (course_id,), fetch_one=True, commit=True)
