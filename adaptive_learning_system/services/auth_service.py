"""
Сервис аутентификации и управления пользователями на чистом SQL.
Защита паролей алгоритмом BCrypt, ролевая модель RBAC.
"""

import re
import bcrypt
from db.db_manager import execute_query

EMAIL_REGEX = re.compile(r'^[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+$')

def register_user(email, raw_password, full_name, role='STUDENT', group_name=None, lang='ru'):
    email = email.strip().lower()
    if not EMAIL_REGEX.match(email):
        raise ValueError("Некорректный синтаксис e-mail адреса.")
    if len(raw_password) < 8:
        raise ValueError("Пароль должен содержать не менее 8 символов.")
    if role not in ('STUDENT', 'MENTOR', 'ADMIN'):
        raise ValueError("Недопустимая роль пользователя.")
    if lang not in ('ru', 'en'):
        lang = 'ru'
        
    # Проверка уникальности
    existing = execute_query("SELECT user_id FROM users WHERE email = %s;", (email,), fetch_one=True)
    if existing:
        raise ValueError(f"Пользователь с адресом {email} уже зарегистрирован.")
        
    # Хэширование пароля BCrypt с адаптивной солью
    pw_hash = bcrypt.hashpw(raw_password.encode('utf-8'), bcrypt.gensalt(12)).decode('utf-8')
    
    # 100% чистый параметризованный SQL
    insert_sql = """
        INSERT INTO users (email, password_hash, full_name, role, preferred_language, is_active)
        VALUES (%s, %s, %s, %s, %s, TRUE)
        RETURNING user_id, email, full_name, role, preferred_language;
    """
    user = execute_query(insert_sql, (email, pw_hash, full_name.strip(), role, lang), fetch_one=True, commit=True)
    user_id = user['user_id']
    
    # Специализация ролей
    if role == 'STUDENT':
        execute_query("INSERT INTO students (user_id, group_name) VALUES (%s, %s);", 
                      (user_id, group_name or '420604'), commit=True)
    elif role == 'MENTOR':
        execute_query("INSERT INTO mentors (user_id, position, department, specialization) VALUES (%s, %s, %s, %s);",
                      (user_id, 'Преподаватель', 'Кафедра ИТАС', 'Информационные системы'), commit=True)
                      
    # Аудит
    execute_query("INSERT INTO audit_logs (user_id, action, details) VALUES (%s, %s, %s);",
                  (user_id, 'USER_REGISTERED', f'{{"email": "{email}", "role": "{role}"}}'), commit=True)
                  
    return user

def authenticate_user(email, raw_password):
    email = email.strip().lower()
    sql = """
        SELECT user_id, email, password_hash, full_name, role, preferred_language, is_active
        FROM users
        WHERE email = %s;
    """
    user = execute_query(sql, (email,), fetch_one=True)
    if not user:
        return None
    if not user['is_active']:
        raise ValueError("Учетная запись заблокирована администратором.")
        
    stored_hash = user['password_hash']
    if not bcrypt.checkpw(raw_password.encode('utf-8'), stored_hash.encode('utf-8')):
        return None
        
    # Аудит входа
    execute_query("INSERT INTO audit_logs (user_id, action, details) VALUES (%s, %s, %s);",
                  (user['user_id'], 'USER_LOGIN', f'{{"email": "{email}"}}'), commit=True)
                  
    # Убираем хэш перед возвратом
    del user['password_hash']
    return user

def update_user_language(user_id, lang):
    if lang not in ('ru', 'en'):
        lang = 'ru'
    execute_query("UPDATE users SET preferred_language = %s WHERE user_id = %s;", (lang, user_id), commit=True)
    return True

def get_all_users():
    sql = """
        SELECT u.user_id, u.email, u.full_name, u.role, u.preferred_language, u.is_active, u.created_at,
               s.group_name, m.position, m.department
        FROM users u
        LEFT JOIN students s ON u.user_id = s.user_id
        LEFT JOIN mentors m ON u.user_id = m.user_id
        ORDER BY u.user_id;
    """
    return execute_query(sql, fetch_all=True)

def toggle_user_active(user_id):
    sql = "UPDATE users SET is_active = NOT is_active WHERE user_id = %s RETURNING user_id, is_active;"
    res = execute_query(sql, (user_id,), fetch_one=True, commit=True)
    return res

def change_user_role(user_id, new_role):
    if new_role not in ('STUDENT', 'MENTOR', 'ADMIN'):
        raise ValueError("Недопустимая роль.")
    sql = "UPDATE users SET role = %s WHERE user_id = %s RETURNING user_id, role;"
    res = execute_query(sql, (new_role, user_id), fetch_one=True, commit=True)
    return res
