"""
Главный HTTP веб-сервер АИС Адаптивного обучения.
Реализует REST API контроллеры и диспетчеризацию статических ресурсов.
В соответствии с требованиями кафедры ИТАС:
- Все запросы выполняются на чистом SQL через JDBC/DB-драйвер
- Защита от SQL-инъекций (параметризованные запросы)
- Хэширование BCrypt, ролевая модель RBAC
- Никаких ORM
"""

import os
import sys
import json
import time
import hmac
import hashlib
import base64
import socket
import urllib.parse
import subprocess
from http.server import HTTPServer, BaseHTTPRequestHandler
from http import cookies

# Добавим корневую папку в sys.path
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from db.db_manager import (
    initialize_database, execute_query, DATABASE_URL,
    DB_HOST, DB_PORT, DB_NAME, DB_USER, DB_PASSWORD, DB_SSLMODE
)
from services.auth_service import (
    register_user, authenticate_user, update_user_language, 
    get_all_users, toggle_user_active, change_user_role
)
from services.adaptive_service import (
    get_competencies, get_levels, update_level_thresholds,
    get_entry_test_for_competency, evaluate_adaptive_test, get_student_test_results
)
from services.course_service import (
    get_courses, get_course_by_id, create_course, update_course, delete_course
)
from services.cart_service import (
    add_to_cart, remove_from_cart, clear_cart, get_cart_details,
    get_currencies, update_currency_rate, get_discounts, create_discount
)
from services.order_service import checkout_order, get_order_history, get_all_orders
from services.learning_service import get_student_enrollments, advance_course_progress
from services.analytics_service import (
    get_kpi_metrics, get_competency_level_analytics, get_course_popularity, get_recent_audit_logs
)
from services.import_export_service import (
    import_questions_from_json, import_questions_from_csv, import_questions_from_xml,
    export_to_csv, export_to_json, export_to_xml
)
from services.report_service import (
    generate_pdf_certificate, generate_grades_excel, generate_analytical_docx
)
from services.email_service import notify_registration, notify_order_paid, notify_course_completed

# Подписанные stateless-сессии (HMAC-SHA256) для работы как локально, так и в Vercel Serverless
SESSION_SECRET = os.environ.get('SESSION_SECRET', 'ais-bsuir-itas-2026-session-secret').encode('utf-8')
SESSION_TTL_SECONDS = 7 * 24 * 3600

def create_session_token(user_dict):
    """Создать подписанный токен сессии для HttpOnly cookie."""
    payload = {
        'user_id': user_dict['user_id'],
        'email': user_dict['email'],
        'full_name': user_dict['full_name'],
        'role': user_dict['role'],
        'preferred_language': user_dict.get('preferred_language', 'ru'),
        'exp': int(time.time()) + SESSION_TTL_SECONDS
    }
    raw = json.dumps(payload, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    b64 = base64.urlsafe_b64encode(raw).decode('ascii').rstrip('=')
    sig = hmac.new(SESSION_SECRET, b64.encode('ascii'), hashlib.sha256).hexdigest()
    return f"{b64}.{sig}"

def verify_session_token(token):
    """Проверить подпись и срок действия токена сессии."""
    if not token or '.' not in token:
        return None
    try:
        b64, sig = token.rsplit('.', 1)
        expected_sig = hmac.new(SESSION_SECRET, b64.encode('ascii'), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected_sig):
            return None
        padded = b64 + '=' * (-len(b64) % 4)
        payload = json.loads(base64.urlsafe_b64decode(padded).decode('utf-8'))
        if payload.get('exp', 0) < time.time():
            return None
        return payload
    except Exception:
        return None

def _hidden_subprocess_kwargs():
    """Параметры запуска дочерних процессов в Windows без всплывающих окон консоли."""
    if os.name != 'nt':
        return {}
    si = subprocess.STARTUPINFO()
    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    si.wShowWindow = 0  # SW_HIDE
    return {
        'creationflags': getattr(subprocess, 'CREATE_NO_WINDOW', 0x08000000),
        'startupinfo': si,
    }

def _find_postgres_bin():
    """Найти каталог с бинарными файлами PostgreSQL (pg_ctl / postgres / initdb)."""
    import shutil
    env_bin = os.environ.get('PG_BIN')
    if env_bin and os.path.isdir(env_bin):
        return env_bin
    pg_ctl_path = shutil.which('pg_ctl')
    if pg_ctl_path:
        return os.path.dirname(pg_ctl_path)
    for ver in ('17', '16', '15', '14', '13'):
        candidate = rf'C:\Program Files\PostgreSQL\{ver}\bin'
        if os.path.isdir(candidate):
            return candidate
    return None

def _get_cluster_dir():
    """Путь к локальному кластеру PostgreSQL (по умолчанию в корне репозитория)."""
    return os.environ.get('PG_CLUSTER_DIR') or os.path.join(os.path.dirname(BASE_DIR), 'db_cluster')

def stop_postgres_cluster():
    """Корректно остановить локальный кластер PostgreSQL без окон консоли."""
    pg_bin = _find_postgres_bin()
    cluster_dir = _get_cluster_dir()
    pg_ctl = os.path.join(pg_bin, 'pg_ctl.exe' if os.name == 'nt' else 'pg_ctl') if pg_bin else ''
    if pg_ctl and os.path.exists(pg_ctl) and os.path.exists(cluster_dir):
        try:
            subprocess.run(
                [pg_ctl, '-D', cluster_dir, '-m', 'fast', 'stop'],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=10,
                **_hidden_subprocess_kwargs()
            )
        except Exception:
            pass

def ensure_postgres_cluster():
    """Проверяет подключение к PostgreSQL и при необходимости запускает локальный кластер."""
    import psycopg2
    os.environ['PGCLIENTENCODING'] = 'UTF8'
    hidden_kw = _hidden_subprocess_kwargs()

    def can_connect():
        try:
            if DATABASE_URL:
                conn = psycopg2.connect(dsn=DATABASE_URL, client_encoding='UTF8', connect_timeout=2)
            else:
                kwargs = dict(
                    host=DB_HOST, port=DB_PORT, user=DB_USER, dbname=DB_NAME,
                    password=DB_PASSWORD, client_encoding='UTF8', connect_timeout=2
                )
                if DB_SSLMODE:
                    kwargs['sslmode'] = DB_SSLMODE
                conn = psycopg2.connect(**kwargs)
            cur = conn.cursor()
            cur.execute("SELECT 1;")
            conn.close()
            return True
        except Exception:
            return False

    if not can_connect():
        if DATABASE_URL:
            raise RuntimeError("Не удалось подключиться к PostgreSQL по DATABASE_URL. Проверьте строку подключения.")
        pg_bin = _find_postgres_bin()
        if not pg_bin:
            raise RuntimeError(
                f"PostgreSQL недоступен на {DB_HOST}:{DB_PORT}, а локальные утилиты PostgreSQL не найдены. "
                "Запустите PostgreSQL и задайте DB_HOST/DB_PORT/DB_USER/DB_PASSWORD или DATABASE_URL."
            )
        exe_ext = '.exe' if os.name == 'nt' else ''
        pg_ctl_exe = os.path.join(pg_bin, 'pg_ctl' + exe_ext)
        postgres_exe = os.path.join(pg_bin, 'postgres' + exe_ext)
        initdb_exe = os.path.join(pg_bin, 'initdb' + exe_ext)
        cluster_dir = _get_cluster_dir()

        print(f"Подключение к PostgreSQL на порту {DB_PORT} отсутствует. Запуск сервиса в фоне...")
        if not os.path.exists(cluster_dir):
            print(f"Инициализация нового кластера данных PostgreSQL в {cluster_dir}...")
            subprocess.run(
                [initdb_exe, '-D', cluster_dir, '-U', DB_USER, '-A', 'trust', '-E', 'UTF8'],
                check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, **hidden_kw
            )

        pid_file = os.path.join(cluster_dir, 'postmaster.pid')
        if os.path.exists(pid_file):
            try: os.remove(pid_file)
            except Exception: pass

        log_path = os.path.join(cluster_dir, 'postgres_server.log')
        if os.path.exists(pg_ctl_exe):
            subprocess.run(
                [pg_ctl_exe, '-D', cluster_dir, '-l', log_path, '-o', f'-p {DB_PORT}', 'start'],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, **hidden_kw
            )
        else:
            log_fp = open(log_path, 'a', encoding='utf-8')
            subprocess.Popen(
                [postgres_exe, '-D', cluster_dir, '-p', str(DB_PORT)],
                stdout=log_fp, stderr=log_fp, close_fds=True, **hidden_kw
            )

        for _ in range(30):
            if can_connect():
                print(f"PostgreSQL успешно запущен в фоне на порту {DB_PORT}!")
                break
            time.sleep(0.5)

    # Инициализация схемы и сидов
    initialize_database()

class AdaptiveAppHandler(BaseHTTPRequestHandler):
    def get_current_user(self):
        cookie_header = self.headers.get('Cookie')
        if not cookie_header:
            return None
        c = cookies.SimpleCookie()
        try:
            c.load(cookie_header)
            token = c.get('session_token')
            if token:
                return verify_session_token(token.value)
        except Exception:
            pass
        return None

    def send_json(self, data, status=200, cookie_token=None):
        payload = json.dumps(data, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(payload)))
        secure_flag = '; Secure' if os.environ.get('VERCEL') else ''
        if cookie_token is not None:
            if cookie_token == '':
                self.send_header('Set-Cookie', f'session_token=; Path=/; HttpOnly; SameSite=Lax{secure_flag}; Expires=Thu, 01 Jan 1970 00:00:00 GMT')
            else:
                self.send_header('Set-Cookie', f'session_token={cookie_token}; Path=/; HttpOnly; SameSite=Lax{secure_flag}')
        self.end_headers()
        self.wfile.write(payload)

    def send_file(self, content_bytes, content_type, filename=None):
        self.send_response(200)
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Length', str(len(content_bytes)))
        if filename:
            safe_name = urllib.parse.quote(filename)
            self.send_header('Content-Disposition', f'attachment; filename="{safe_name}"; filename*=UTF-8\'\'{safe_name}')
        self.end_headers()
        self.wfile.write(content_bytes)

    def send_error_json(self, message, status=400):
        self.send_json({'error': str(message), 'success': False}, status=status)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)
        user = self.get_current_user()

        try:
            # 0. Проверка работоспособности (Healthcheck для Vercel/Docker)
            if path == '/api/health':
                execute_query("SELECT 1;", fetch_one=True)
                self.send_json({
                    'status': 'ok',
                    'db': 'connected',
                    'mode': 'vercel' if os.environ.get('VERCEL') else 'local'
                })

            # 1. API Аутентификации
            elif path == '/api/auth/me':
                if user:
                    self.send_json({'user': user, 'authenticated': True})
                else:
                    self.send_json({'user': None, 'authenticated': False})

            # 2. Компетенции и Уровни
            elif path == '/api/competencies':
                self.send_json(get_competencies())

            elif path == '/api/levels':
                self.send_json(get_levels())

            # 3. Курсы
            elif path == '/api/courses':
                comp_id = qs.get('competency_id', [None])[0]
                lvl_id = qs.get('level_id', [None])[0]
                search = qs.get('search', [None])[0]
                sort_by = qs.get('sort_by', ['course_id'])[0]
                courses = get_courses(competency_id=comp_id, level_id=lvl_id, search=search, sort_by=sort_by)
                # Конвертация datetime и Decimal в float
                for c in courses:
                    c['price_byn'] = float(c['price_byn'])
                    c['created_at'] = str(c['created_at'])
                self.send_json(courses)

            elif path.startswith('/api/courses/'):
                c_id = int(path.split('/')[-1])
                course = get_course_by_id(c_id)
                if course:
                    course['price_byn'] = float(course['price_byn'])
                    course['created_at'] = str(course['created_at'])
                    self.send_json(course)
                else:
                    self.send_error_json('Курс не найден', 404)

            # 4. Тесты
            elif path.startswith('/api/tests/entry/'):
                comp_id = int(path.split('/')[-1])
                test = get_entry_test_for_competency(comp_id)
                if test:
                    self.send_json(test)
                else:
                    self.send_error_json('Входной тест для данной компетенции не найден', 404)

            elif path == '/api/tests/my-results':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                results = get_student_test_results(user['user_id'])
                for r in results: r['taken_at'] = str(r['taken_at'])
                self.send_json(results)

            # 5. Корзина
            elif path == '/api/cart':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                curr = qs.get('currency', ['BYN'])[0]
                promo = qs.get('promo', [None])[0]
                cart_data = get_cart_details(user['user_id'], currency_code=curr, promo_code=promo)
                self.send_json(cart_data)

            # 6. Заказы
            elif path == '/api/orders/my':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                orders = get_order_history(user['user_id'])
                for o in orders:
                    o['created_at'] = str(o['created_at'])
                    o['total_amount_original'] = float(o['total_amount_original'])
                    o['total_amount_byn'] = float(o['total_amount_byn'])
                    for item in o.get('items', []):
                        item['price_byn'] = float(item['price_byn'])
                self.send_json(orders)

            elif path == '/api/orders/all':
                if not user or user.get('role') != 'ADMIN': return self.send_error_json('Доступ запрещен', 403)
                orders = get_all_orders()
                for o in orders:
                    o['created_at'] = str(o['created_at'])
                    o['total_amount_original'] = float(o['total_amount_original'])
                    o['total_amount_byn'] = float(o['total_amount_byn'])
                self.send_json(orders)

            # 7. Валюты и скидки
            elif path == '/api/currencies':
                currs = get_currencies()
                for c in currs:
                    c['exchange_rate_to_byn'] = float(c['exchange_rate_to_byn'])
                    c['updated_at'] = str(c['updated_at'])
                self.send_json(currs)

            elif path == '/api/discounts':
                discs = get_discounts()
                for d in discs:
                    d['valid_from'] = str(d['valid_from'])
                    d['valid_to'] = str(d['valid_to'])
                self.send_json(discs)

            # 8. Учебный процесс
            elif path == '/api/learning/my-enrollments':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                enrolls = get_student_enrollments(user['user_id'])
                for e in enrolls:
                    e['enrolled_at'] = str(e['enrolled_at'])
                    e['last_activity'] = str(e['last_activity'])
                    e['progress_percent'] = float(e['progress_percent']) if e['progress_percent'] is not None else 0.0
                self.send_json(enrolls)

            # 9. Пользователи (Админ)
            elif path == '/api/users':
                if not user or user.get('role') != 'ADMIN': return self.send_error_json('Доступ запрещен', 403)
                users_list = get_all_users()
                for u in users_list: u['created_at'] = str(u['created_at'])
                self.send_json(users_list)

            # 10. Аналитика (Админ)
            elif path == '/api/analytics/kpi':
                if not user or user.get('role') not in ('ADMIN', 'MENTOR'): return self.send_error_json('Доступ запрещен', 403)
                self.send_json(get_kpi_metrics())

            elif path == '/api/analytics/matrix':
                if not user or user.get('role') not in ('ADMIN', 'MENTOR'): return self.send_error_json('Доступ запрещен', 403)
                self.send_json(get_competency_level_analytics())

            elif path == '/api/analytics/popularity':
                if not user or user.get('role') not in ('ADMIN', 'MENTOR'): return self.send_error_json('Доступ запрещен', 403)
                self.send_json(get_course_popularity())

            elif path == '/api/analytics/audit-logs':
                if not user or user.get('role') != 'ADMIN': return self.send_error_json('Доступ запрещен', 403)
                logs = get_recent_audit_logs()
                for l in logs: l['created_at'] = str(l['created_at'])
                self.send_json(logs)

            # 11. Генерация отчетов (PDF, Excel, Word)
            elif path.startswith('/api/reports/certificate/'):
                course_id = int(path.split('/')[-1])
                student_name = user['full_name'] if user else "Савостикова Екатерина Дмитриевна"
                course = get_course_by_id(course_id)
                course_title = course['title'] if course else "Адаптивный курс по базам данных"
                pdf_bytes = generate_pdf_certificate(student_name, course_title)
                self.send_file(pdf_bytes, 'application/pdf', f'certificate_course_{course_id}.pdf')

            elif path == '/api/reports/excel':
                xlsx_bytes = generate_grades_excel()
                self.send_file(xlsx_bytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'grades_report.xlsx')

            elif path == '/api/reports/word':
                docx_bytes = generate_analytical_docx()
                self.send_file(docx_bytes, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'analytical_report.docx')

            # 12. Экспорт (CSV, JSON, XML)
            elif path == '/api/export/csv':
                csv_bytes = export_to_csv()
                self.send_file(csv_bytes, 'text/csv; charset=utf-8', 'students_grades.csv')

            elif path == '/api/export/json':
                json_bytes = export_to_json()
                self.send_file(json_bytes, 'application/json; charset=utf-8', 'students_grades.json')

            elif path == '/api/export/xml':
                xml_bytes = export_to_xml()
                self.send_file(xml_bytes, 'application/xml; charset=utf-8', 'students_grades.xml')

            # 13. Статические файлы фронтенда
            else:
                self.serve_static(path)

        except Exception as e:
            self.send_error_json(str(e), 500)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        user = self.get_current_user()

        content_len = int(self.headers.get('Content-Length', 0))
        raw_body = self.rfile.read(content_len).decode('utf-8') if content_len > 0 else '{}'
        try:
            body = json.loads(raw_body) if self.headers.get('Content-Type', '').startswith('application/json') else {}
        except Exception:
            body = {}

        try:
            # Аутентификация
            if path == '/api/auth/register':
                email = body.get('email', '')
                password = body.get('password', '')
                full_name = body.get('full_name', '')
                role = body.get('role', 'STUDENT')
                group_name = body.get('group_name', '420604')
                new_user = register_user(email, password, full_name, role, group_name)
                # Отправка уведомления на e-mail
                notify_registration(email, full_name)
                # Авторизуем нового пользователя
                token = create_session_token(new_user)
                self.send_json({'success': True, 'user': new_user}, cookie_token=token)

            elif path == '/api/auth/login':
                email = body.get('email', '')
                password = body.get('password', '')
                auth_user = authenticate_user(email, password)
                if auth_user:
                    token = create_session_token(auth_user)
                    self.send_json({'success': True, 'user': auth_user}, cookie_token=token)
                else:
                    self.send_error_json('Неверный адрес электронной почты или пароль', 401)

            elif path == '/api/auth/logout':
                self.send_json({'success': True}, cookie_token='')

            elif path == '/api/auth/lang':
                lang = body.get('lang', 'ru')
                new_token = None
                if user:
                    update_user_language(user['user_id'], lang)
                    user['preferred_language'] = lang
                    new_token = create_session_token(user)
                self.send_json({'success': True, 'lang': lang}, cookie_token=new_token)

            # Сдача входного теста
            elif path == '/api/tests/evaluate':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                test_id = int(body.get('test_id'))
                answers = body.get('answers', {})
                eval_result = evaluate_adaptive_test(user['user_id'], test_id, answers)
                self.send_json(eval_result)

            # Корзина
            elif path == '/api/cart/add':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                course_id = int(body.get('course_id'))
                added = add_to_cart(user['user_id'], course_id)
                self.send_json({'success': True, 'added': added})

            elif path == '/api/cart/remove':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                course_id = int(body.get('course_id'))
                removed = remove_from_cart(user['user_id'], course_id)
                self.send_json({'success': True, 'removed': removed})

            elif path == '/api/cart/clear':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                clear_cart(user['user_id'])
                self.send_json({'success': True})

            # Оформление заказа (транзакция Листинг 3.3)
            elif path == '/api/cart/checkout':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                promo = body.get('promo_code')
                curr = body.get('currency_code', 'BYN')
                order_res = checkout_order(user['user_id'], promo, curr)
                # Отправка email
                notify_order_paid(user['email'], order_res['order_id'], order_res['total_original'], order_res['currency_code'])
                self.send_json({'success': True, 'order': order_res})

            # Продвижение по модулю
            elif path == '/api/learning/advance':
                if not user: return self.send_error_json('Требуется авторизация', 401)
                course_id = int(body.get('course_id'))
                adv_res = advance_course_progress(user['user_id'], course_id)
                if adv_res.get('status') == 'completed':
                    c_info = get_course_by_id(course_id)
                    notify_course_completed(user['email'], c_info['title'] if c_info else "Курс")
                self.send_json(adv_res)

            # CRUD курсов (Ментор / Админ)
            elif path == '/api/courses':
                if not user or user.get('role') not in ('MENTOR', 'ADMIN'):
                    return self.send_error_json('Доступ запрещен', 403)
                cid = create_course(
                    title=body.get('title'),
                    description=body.get('description', ''),
                    competency_id=int(body.get('competency_id', 1)),
                    level_id=int(body.get('level_id', 1)),
                    mentor_id=user['user_id'],
                    price_byn=float(body.get('price_byn', 100.0)),
                    modules=body.get('modules', [])
                )
                self.send_json({'success': True, 'course_id': cid})

            # Управление пользователями (Админ)
            elif path == '/api/users/toggle-active':
                if not user or user.get('role') != 'ADMIN': return self.send_error_json('Доступ запрещен', 403)
                uid = int(body.get('user_id'))
                res = toggle_user_active(uid)
                self.send_json({'success': True, 'result': res})

            elif path == '/api/users/change-role':
                if not user or user.get('role') != 'ADMIN': return self.send_error_json('Доступ запрещен', 403)
                uid = int(body.get('user_id'))
                role = body.get('role')
                res = change_user_role(uid, role)
                self.send_json({'success': True, 'result': res})

            # Управление скидками (Админ)
            elif path == '/api/discounts':
                if not user or user.get('role') != 'ADMIN': return self.send_error_json('Доступ запрещен', 403)
                res = create_discount(
                    body.get('promo_code'),
                    int(body.get('discount_percent')),
                    body.get('valid_from', '2026-01-01'),
                    body.get('valid_to', '2027-12-31')
                )
                self.send_json({'success': True, 'discount': res})

            # Импорт вопросов (JSON, CSV, XML)
            elif path.startswith('/api/import/questions/'):
                if not user or user.get('role') not in ('ADMIN', 'MENTOR'): return self.send_error_json('Доступ запрещен', 403)
                test_id = int(path.split('/')[-1])
                fmt = body.get('format', 'json').lower()
                content = body.get('content', '')
                
                if fmt == 'json':
                    count = import_questions_from_json(test_id, content if isinstance(content, list) else json.loads(content))
                elif fmt == 'csv':
                    count = import_questions_from_csv(test_id, content)
                elif fmt == 'xml':
                    count = import_questions_from_xml(test_id, content)
                else:
                    return self.send_error_json('Неизвестный формат импорта', 400)
                    
                self.send_json({'success': True, 'imported_count': count})

            else:
                self.send_error_json('Маршрут не найден', 404)

        except Exception as e:
            self.send_error_json(str(e), 500)

    def do_PUT(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        user = self.get_current_user()

        content_len = int(self.headers.get('Content-Length', 0))
        raw_body = self.rfile.read(content_len).decode('utf-8') if content_len > 0 else '{}'
        body = json.loads(raw_body) if raw_body else {}

        try:
            if path.startswith('/api/levels/'):
                if not user or user.get('role') != 'ADMIN': return self.send_error_json('Доступ запрещен', 403)
                lvl_id = int(path.split('/')[-1])
                res = update_level_thresholds(lvl_id, int(body.get('min_percent')), int(body.get('max_percent')))
                self.send_json({'success': True, 'level': res})

            elif path.startswith('/api/currencies/'):
                if not user or user.get('role') != 'ADMIN': return self.send_error_json('Доступ запрещен', 403)
                code = path.split('/')[-1].upper()
                res = update_currency_rate(code, float(body.get('rate')))
                res['exchange_rate_to_byn'] = float(res['exchange_rate_to_byn'])
                self.send_json({'success': True, 'currency': res})

            elif path.startswith('/api/courses/'):
                if not user or user.get('role') not in ('MENTOR', 'ADMIN'): return self.send_error_json('Доступ запрещен', 403)
                cid = int(path.split('/')[-1])
                res = update_course(
                    cid,
                    title=body.get('title'),
                    description=body.get('description'),
                    price_byn=float(body.get('price_byn')),
                    status=body.get('status', 'active')
                )
                self.send_json({'success': True, 'course': res})

            else:
                self.send_error_json('Маршрут не найден', 404)

        except Exception as e:
            self.send_error_json(str(e), 500)

    def do_DELETE(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        user = self.get_current_user()

        try:
            if path.startswith('/api/courses/'):
                if not user or user.get('role') not in ('MENTOR', 'ADMIN'): return self.send_error_json('Доступ запрещен', 403)
                cid = int(path.split('/')[-1])
                delete_course(cid)
                self.send_json({'success': True, 'deleted': cid})
            else:
                self.send_error_json('Маршрут не найден', 404)
        except Exception as e:
            self.send_error_json(str(e), 500)

    def serve_static(self, path):
        if path == '/' or path == '':
            path = '/index.html'
        file_path = os.path.join(BASE_DIR, 'static', path.lstrip('/'))
        if not os.path.exists(file_path) or os.path.isdir(file_path):
            file_path = os.path.join(BASE_DIR, 'static', 'index.html')

        ext = os.path.splitext(file_path)[1].lower()
        content_types = {
            '.html': 'text/html; charset=utf-8',
            '.css': 'text/css; charset=utf-8',
            '.js': 'application/javascript; charset=utf-8',
            '.json': 'application/json; charset=utf-8',
            '.png': 'image/png',
            '.jpg': 'image/jpeg',
            '.svg': 'image/svg+xml'
        }
        ctype = content_types.get(ext, 'application/octet-stream')
        with open(file_path, 'rb') as f:
            data = f.read()
        self.send_file(data, ctype)

def run_server(port=8000):
    print("="*70)
    print("  АИС АДАПТИВНОГО ОБУЧЕНИЯ (БГУИР, Кафедра ИТАС, 2026)")
    print("  Реляционная СУБД: PostgreSQL 16 (Чистый SQL, без ORM)")
    print("="*70)
    
    # 1. Запуск и сидирование PostgreSQL
    ensure_postgres_cluster()
    
    # 2. Запуск HTTP-сервера
    server_address = ('', port)
    httpd = HTTPServer(server_address, AdaptiveAppHandler)
    print(f"\nВеб-приложение успешно запущено и доступно по адресу:")
    print(f"  --> http://localhost:{port}")
    print(f"  --> http://127.0.0.1:{port}\n")
    print("Демонстрационные учетные записи:")
    print("  • Студент:       smirnov@bsuir.by / Student123!")
    print("  • Ментор:        lappo@bsuir.by   / Mentor123!")
    print("  • Администратор: admin@bsuir.by   / Admin123!")
    print("="*70)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nОстановка веб-сервера...")
        httpd.server_close()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8000))
    run_server(port)
