import os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as patches

os.makedirs('reports_img', exist_ok=True)
plt.rcParams['font.sans-serif'] = 'DejaVu Sans'

# 1. Физическая схема БД (fig_3_1_db_physical.png)
def make_fig_3_1():
    fig, ax = plt.subplots(figsize=(12, 8), dpi=150)
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8)
    ax.axis('off')
    
    # Title
    ax.text(6, 7.7, "Физическая схема базы данных АИС адаптивного обучения (PostgreSQL 16)", 
            ha='center', va='center', fontsize=12, fontweight='bold', color='#1a2a3a')
    
    # Draw sample tables
    tables = [
        {"name": "users", "x": 0.5, "y": 4.8, "w": 3.0, "h": 2.4, 
         "fields": ["user_id (BIGSERIAL, PK)", "email (VARCHAR(120), UQ)", "password_hash (VARCHAR(255))", "full_name (VARCHAR(150))", "role (VARCHAR(20), CHK)", "preferred_language (VARCHAR(5))", "is_active (BOOLEAN)"]},
        {"name": "students", "x": 0.5, "y": 2.2, "w": 3.0, "h": 1.6, 
         "fields": ["user_id (BIGINT, PK, FK)", "group_name (VARCHAR(100))", "enrolled_at (TIMESTAMP)"]},
        {"name": "levels", "x": 4.5, "y": 5.4, "w": 3.0, "h": 1.8, 
         "fields": ["level_id (SERIAL, PK)", "name (VARCHAR(50), UQ)", "rank_no (INT, CHK)", "min_percent (SMALLINT)", "max_percent (SMALLINT)"]},
        {"name": "courses", "x": 4.5, "y": 2.0, "w": 3.0, "h": 2.8, 
         "fields": ["course_id (BIGSERIAL, PK)", "title (VARCHAR(200))", "competency_id (INT, FK)", "level_id (INT, FK)", "mentor_id (BIGINT, FK)", "price_byn (NUMERIC)", "modules_count (SMALLINT)", "status (VARCHAR(20))"]},
        {"name": "tests", "x": 8.5, "y": 5.0, "w": 3.0, "h": 2.2, 
         "fields": ["test_id (BIGSERIAL, PK)", "title (VARCHAR(200))", "test_type (VARCHAR(20))", "competency_id (INT, FK)", "pass_percent (SMALLINT)", "time_limit_min (SMALLINT)"]},
        {"name": "orders", "x": 8.5, "y": 2.0, "w": 3.0, "h": 2.4, 
         "fields": ["order_id (BIGSERIAL, PK)", "student_id (BIGINT, FK)", "discount_id (INT, FK)", "currency_code (VARCHAR(3), FK)", "total_amount_byn (NUMERIC)", "status (VARCHAR(20))", "created_at (TIMESTAMP)"]},
        {"name": "audit_logs", "x": 4.5, "y": 0.3, "w": 3.0, "h": 1.3, 
         "fields": ["log_id (BIGSERIAL, PK)", "user_id (BIGINT, FK)", "action (VARCHAR(100))", "details (JSONB)"]}
    ]
    
    for t in tables:
        # Header box
        header = patches.FancyBboxPatch((t["x"], t["y"] + t["h"] - 0.4), t["w"], 0.4, 
                                        boxstyle="square,pad=0", ec="#2b4c7e", fc="#2b4c7e")
        ax.add_patch(header)
        ax.text(t["x"] + t["w"]/2, t["y"] + t["h"] - 0.2, t["name"].upper(), 
                ha='center', va='center', color='white', fontweight='bold', fontsize=9)
        
        # Body box
        body = patches.FancyBboxPatch((t["x"], t["y"]), t["w"], t["h"] - 0.4, 
                                      boxstyle="square,pad=0", ec="#2b4c7e", fc="#f4f8fb")
        ax.add_patch(body)
        
        # Fields text
        y_cursor = t["y"] + t["h"] - 0.65
        for f in t["fields"]:
            is_pk = "PK" in f
            col = "#8b0000" if is_pk else "#222222"
            weight = "bold" if is_pk else "normal"
            ax.text(t["x"] + 0.1, y_cursor, f, ha='left', va='center', color=col, fontweight=weight, fontsize=7)
            y_cursor -= 0.25

    # Connectors
    ax.annotate("", xy=(2.0, 3.8), xytext=(2.0, 4.8), arrowprops=dict(arrowstyle="->", color="#555", lw=1.5))
    ax.annotate("", xy=(4.5, 3.4), xytext=(3.5, 3.0), arrowprops=dict(arrowstyle="->", color="#555", lw=1.5))
    ax.annotate("", xy=(6.0, 4.8), xytext=(6.0, 5.4), arrowprops=dict(arrowstyle="->", color="#555", lw=1.5))
    ax.annotate("", xy=(8.5, 3.2), xytext=(7.5, 3.2), arrowprops=dict(arrowstyle="->", color="#555", lw=1.5))
    
    fig.tight_layout()
    fig.savefig('reports_img/fig_3_1_db_physical.png', dpi=150)
    plt.close(fig)

# 2. Архитектура клиент-серверного взаимодействия (fig_3_2_arch.png)
def make_fig_3_2():
    fig, ax = plt.subplots(figsize=(10, 5), dpi=150)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 5)
    ax.axis('off')
    
    ax.text(5, 4.6, "Архитектура взаимодействия веб-клиента, REST API и СУБД PostgreSQL", 
            ha='center', va='center', fontsize=11, fontweight='bold', color='#1a2a3a')
    
    # Layer 1: Client
    b1 = patches.FancyBboxPatch((0.5, 1.2), 2.5, 2.6, boxstyle="round,pad=0.1", ec="#1b6ca8", fc="#e8f4fd", lw=1.5)
    ax.add_patch(b1)
    ax.text(1.75, 3.4, "Веб-клиент (SPA)", ha='center', va='center', fontweight='bold', fontsize=10, color="#1b6ca8")
    ax.text(1.75, 2.8, "HTML5 / Bootstrap 5\nVanilla JS (ES6+)\nChart.js (Аналитика)\nМультиязычность (RU/EN)", 
            ha='center', va='center', fontsize=8, color="#333")
    
    # Layer 2: Server
    b2 = patches.FancyBboxPatch((3.8, 0.8), 2.6, 3.4, boxstyle="round,pad=0.1", ec="#2e7d32", fc="#edf7ed", lw=1.5)
    ax.add_patch(b2)
    ax.text(5.1, 3.8, "Сервер приложений", ha='center', va='center', fontweight='bold', fontsize=10, color="#2e7d32")
    ax.text(5.1, 3.3, "Python 3 / HTTP REST API", ha='center', va='center', fontsize=8, fontweight='bold', color="#222")
    ax.text(5.1, 2.1, "• Auth / BCrypt (salt=12)\n• Adaptive Engine\n• Cart & Currency (BYN/USD)\n• Transaction Manager\n• ReportLab / openpyxl\n• Import / Export Service", 
            ha='center', va='center', fontsize=7.5, color="#333")
    ax.text(5.1, 1.1, "Чистый параметризованный SQL\n(БЕЗ ORM, PreparedStatement)", 
            ha='center', va='center', fontsize=7, fontweight='bold', color="#c62828")

    # Layer 3: Database
    b3 = patches.FancyBboxPatch((7.2, 1.2), 2.4, 2.6, boxstyle="round,pad=0.1", ec="#d32f2f", fc="#fdf2f2", lw=1.5)
    ax.add_patch(b3)
    ax.text(8.4, 3.4, "СУБД PostgreSQL 16", ha='center', va='center', fontweight='bold', fontsize=10, color="#d32f2f")
    ax.text(8.4, 2.6, "• 18 таблиц (3НФ)\n• ACID & Read Committed\n• Хранилище JSONB\n• B-Tree индексы\n• Пакетная вставка (Batch)", 
            ha='center', va='center', fontsize=8, color="#333")

    # Arrows
    ax.annotate("HTTP / JSON (REST)", xy=(3.8, 2.7), xytext=(3.0, 2.7),
                arrowprops=dict(arrowstyle="<->", color="#1565c0", lw=2),
                fontsize=7, ha='center', va='bottom')
    ax.annotate("TCP / psycopg2\n(Чистый SQL)", xy=(7.2, 2.7), xytext=(6.4, 2.7),
                arrowprops=dict(arrowstyle="<->", color="#c62828", lw=2),
                fontsize=7, ha='center', va='bottom')
                
    fig.tight_layout()
    fig.savefig('reports_img/fig_3_2_arch.png', dpi=150)
    plt.close(fig)

# 3. UI Figures for Chapter 4
def make_fig_4_1():
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 4.5)
    ax.axis('off')
    
    # Background card
    card = patches.FancyBboxPatch((1.5, 0.4), 5.0, 3.7, boxstyle="round,pad=0.15", ec="#cbd5e1", fc="#ffffff", lw=1.5)
    ax.add_patch(card)
    
    ax.text(4.0, 3.6, "АИС Адаптивного обучения", ha='center', va='center', fontsize=12, fontweight='bold', color='#1e3a8a')
    ax.text(4.0, 3.2, "Вход в систему тестирования и обучения", ha='center', va='center', fontsize=9, color='#64748b')
    
    # Inputs
    inp1 = patches.FancyBboxPatch((2.0, 2.4), 4.0, 0.45, boxstyle="round,pad=0.05", ec="#94a3b8", fc="#f8fafc")
    ax.add_patch(inp1)
    ax.text(2.2, 2.62, "E-mail: smirnov@bsuir.by", ha='left', va='center', fontsize=8.5, color='#334155')
    
    inp2 = patches.FancyBboxPatch((2.0, 1.7), 4.0, 0.45, boxstyle="round,pad=0.05", ec="#94a3b8", fc="#f8fafc")
    ax.add_patch(inp2)
    ax.text(2.2, 1.92, "Пароль: ••••••••••••", ha='left', va='center', fontsize=8.5, color='#334155')
    
    # Button
    btn = patches.FancyBboxPatch((2.0, 1.0), 4.0, 0.45, boxstyle="round,pad=0.05", ec="#2563eb", fc="#2563eb")
    ax.add_patch(btn)
    ax.text(4.0, 1.22, "Войти в систему (BCrypt проверка)", ha='center', va='center', fontsize=9, fontweight='bold', color='white')
    
    ax.text(4.0, 0.65, "Тестовые входы: Студент | Преподаватель (Ментор) | Администратор", ha='center', va='center', fontsize=7.5, color='#475569')
    
    fig.tight_layout()
    fig.savefig('reports_img/fig_4_1_auth.png', dpi=150)
    plt.close(fig)

def make_fig_4_2():
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 4.5)
    ax.axis('off')
    
    card = patches.FancyBboxPatch((0.5, 0.3), 7.0, 3.9, boxstyle="round,pad=0.1", ec="#cbd5e1", fc="#ffffff", lw=1.5)
    ax.add_patch(card)
    
    ax.text(0.8, 3.8, "Входное адаптивное тестирование: Реляционные базы данных", ha='left', va='center', fontsize=10.5, fontweight='bold', color='#1e3a8a')
    ax.text(7.2, 3.8, "Осталось: 14:28", ha='right', va='center', fontsize=9, fontweight='bold', color='#dc2626')
    
    # Progress
    prog_bg = patches.Rectangle((0.8, 3.4), 6.4, 0.15, fc="#e2e8f0")
    prog_fg = patches.Rectangle((0.8, 3.4), 4.2, 0.15, fc="#2563eb")
    ax.add_patch(prog_bg)
    ax.add_patch(prog_fg)
    
    ax.text(0.8, 3.0, "Вопрос 4 из 6 (Сложность: Продвинутая | 25 баллов):", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#334155')
    ax.text(0.8, 2.65, "Какой тип индекса в PostgreSQL наиболее эффективен для поиска по диапазонам чисел?", ha='left', va='center', fontsize=8, color='#1e293b')
    
    options = [
        "A) HASH (хеш-индекс)",
        "B) B-Tree (сбалансированное дерево) [Выбрано]",
        "C) GIN (обобщенный инвертированный индекс)",
        "D) BRIN (блочный диапазонный индекс)"
    ]
    y_pos = 2.2
    for i, opt in enumerate(options):
        selected = "[Выбрано]" in opt
        bg_col = "#dbeafe" if selected else "#f8fafc"
        bd_col = "#2563eb" if selected else "#cbd5e1"
        b = patches.FancyBboxPatch((0.8, y_pos - 0.12), 6.4, 0.35, boxstyle="round,pad=0.03", ec=bd_col, fc=bg_col)
        ax.add_patch(b)
        ax.text(1.0, y_pos + 0.05, opt, ha='left', va='center', fontsize=8, color='#1e293b', fontweight='bold' if selected else 'normal')
        y_pos -= 0.42
        
    btn_next = patches.FancyBboxPatch((5.4, 0.5), 1.8, 0.38, boxstyle="round,pad=0.05", ec="#16a34a", fc="#16a34a")
    ax.add_patch(btn_next)
    ax.text(6.3, 0.69, "Ответить и продолжить →", ha='center', va='center', fontsize=8, fontweight='bold', color='white')
    
    fig.tight_layout()
    fig.savefig('reports_img/fig_4_2_test.png', dpi=150)
    plt.close(fig)

def make_fig_4_3():
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 4.5)
    ax.axis('off')
    
    card = patches.FancyBboxPatch((0.8, 0.4), 6.4, 3.7, boxstyle="round,pad=0.1", ec="#cbd5e1", fc="#ffffff", lw=1.5)
    ax.add_patch(card)
    
    ax.text(4.0, 3.7, "Результат адаптивного входного тестирования", ha='center', va='center', fontsize=11, fontweight='bold', color='#1e3a8a')
    
    # Score circle / box
    res_box = patches.FancyBboxPatch((1.2, 2.4), 5.6, 0.9, boxstyle="round,pad=0.08", ec="#16a34a", fc="#f0fdf4")
    ax.add_patch(res_box)
    ax.text(4.0, 2.95, "Набрано: 110 из 110 баллов (100%)", ha='center', va='center', fontsize=10, fontweight='bold', color='#15803d')
    ax.text(4.0, 2.6, "Присвоен уровень квалификации: ПРОДВИНУТЫЙ (Senior Track)", ha='center', va='center', fontsize=9, fontweight='bold', color='#1e293b')
    
    ax.text(1.2, 2.05, "Автоматически подобранные курсы для Вашего уровня:", ha='left', va='center', fontsize=9, fontweight='bold', color='#334155')
    
    c_box = patches.FancyBboxPatch((1.2, 0.8), 5.6, 1.05, boxstyle="round,pad=0.05", ec="#3b82f6", fc="#eff6ff")
    ax.add_patch(c_box)
    ax.text(1.4, 1.55, "• Оптимизация высоконагруженных БД PostgreSQL (6 модулей)", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#1d4ed8')
    ax.text(1.4, 1.25, "Преподаватель: доцент Лаппо А. И. | Стоимость: 220.00 BYN", ha='left', va='center', fontsize=8, color='#475569')
    
    btn_add = patches.FancyBboxPatch((4.8, 0.95), 1.8, 0.35, boxstyle="round,pad=0.03", ec="#2563eb", fc="#2563eb")
    ax.add_patch(btn_add)
    ax.text(5.7, 1.12, "В корзину", ha='center', va='center', fontsize=8, fontweight='bold', color='white')

    fig.tight_layout()
    fig.savefig('reports_img/fig_4_3_result.png', dpi=150)
    plt.close(fig)

def make_fig_4_4():
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 4.5)
    ax.axis('off')
    
    card = patches.FancyBboxPatch((0.5, 0.4), 7.0, 3.8, boxstyle="round,pad=0.1", ec="#cbd5e1", fc="#ffffff", lw=1.5)
    ax.add_patch(card)
    
    ax.text(0.8, 3.8, "Корзина курсов и оформление обучения", ha='left', va='center', fontsize=11, fontweight='bold', color='#1e3a8a')
    
    # Currency switch
    ax.text(4.8, 3.8, "Валюта: [ BYN | RUB | USD* ]", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#2563eb')
    
    # Cart item
    item_box = patches.FancyBboxPatch((0.8, 2.3), 6.4, 1.1, boxstyle="round,pad=0.05", ec="#e2e8f0", fc="#f8fafc")
    ax.add_patch(item_box)
    ax.text(1.0, 3.0, "Оптимизация высоконагруженных БД PostgreSQL (Продвинутый)", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#1e293b')
    ax.text(1.0, 2.6, "Базовая цена: 220.00 BYN | Применен промокод 'ITAS20' (-20%)", ha='left', va='center', fontsize=8, color='#16a34a')
    
    # Summary
    sum_box = patches.FancyBboxPatch((0.8, 1.0), 6.4, 1.1, boxstyle="round,pad=0.05", ec="#cbd5e1", fc="#eff6ff")
    ax.add_patch(sum_box)
    ax.text(1.0, 1.75, "Промокод: ITAS20 (Скидка 20% применена успешно)", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#15803d')
    ax.text(1.0, 1.4, "Итого к оплате в BYN: 176.00 BYN", ha='left', va='center', fontsize=9, color='#334155')
    ax.text(1.0, 1.15, "Конвертированная сумма (USD): 55.00 USD (Курс 1 USD = 3.20 BYN)", ha='left', va='center', fontsize=9, fontweight='bold', color='#1d4ed8')
    
    btn_pay = patches.FancyBboxPatch((5.0, 0.55), 2.2, 0.38, boxstyle="round,pad=0.05", ec="#16a34a", fc="#16a34a")
    ax.add_patch(btn_pay)
    ax.text(6.1, 0.74, "Оплатить (Транзакция ACID)", ha='center', va='center', fontsize=8, fontweight='bold', color='white')
    
    fig.tight_layout()
    fig.savefig('reports_img/fig_4_4_catalog_cart.png', dpi=150)
    plt.close(fig)

def make_fig_4_5():
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 4.5)
    ax.axis('off')
    
    card = patches.FancyBboxPatch((0.5, 0.4), 7.0, 3.8, boxstyle="round,pad=0.1", ec="#cbd5e1", fc="#ffffff", lw=1.5)
    ax.add_patch(card)
    
    ax.text(0.8, 3.8, "Личный кабинет студента: Мои курсы и сертификаты", ha='left', va='center', fontsize=11, fontweight='bold', color='#1e3a8a')
    
    c1 = patches.FancyBboxPatch((0.8, 1.8), 6.4, 1.6, boxstyle="round,pad=0.05", ec="#3b82f6", fc="#f8fafc")
    ax.add_patch(c1)
    ax.text(1.0, 3.0, "Оптимизация высоконагруженных БД PostgreSQL", ha='left', va='center', fontsize=9, fontweight='bold', color='#1e293b')
    ax.text(1.0, 2.65, "Статус: Завершен (100% модулей освоено)", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#16a34a')
    
    # Progress bar
    pbg = patches.Rectangle((1.0, 2.3), 6.0, 0.15, fc="#e2e8f0")
    pfg = patches.Rectangle((1.0, 2.3), 6.0, 0.15, fc="#16a34a")
    ax.add_patch(pbg)
    ax.add_patch(pfg)
    ax.text(1.0, 2.05, "Пройдено модулей: 6 из 6. Итоговый тест: 95% (Сдан)", ha='left', va='center', fontsize=8, color='#475569')
    
    btn_cert = patches.FancyBboxPatch((4.6, 0.8), 2.6, 0.45, boxstyle="round,pad=0.05", ec="#dc2626", fc="#dc2626")
    ax.add_patch(btn_cert)
    ax.text(5.9, 1.02, "Скачать сертификат (PDF) 📄", ha='center', va='center', fontsize=8.5, fontweight='bold', color='white')
    
    ax.text(0.8, 1.0, "Официальный сертификат сгенерирован ReportLab\nс цифровой печатью и номером бланка.", ha='left', va='center', fontsize=8, color='#64748b')

    fig.tight_layout()
    fig.savefig('reports_img/fig_4_5_progress_cert.png', dpi=150)
    plt.close(fig)

def make_fig_4_6():
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 4.5)
    ax.axis('off')
    
    card = patches.FancyBboxPatch((0.5, 0.4), 7.0, 3.8, boxstyle="round,pad=0.1", ec="#cbd5e1", fc="#ffffff", lw=1.5)
    ax.add_patch(card)
    
    ax.text(0.8, 3.8, "Панель преподавателя (Ментора): Лаппо А. И.", ha='left', va='center', fontsize=11, fontweight='bold', color='#1e3a8a')
    
    # Courses list
    ax.text(0.8, 3.3, "Курируемые курсы и успеваемость студентов:", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#334155')
    
    table_data = [
        ["ФИО студента", "Группа", "Курс", "Модули", "Балл теста", "Статус"],
        ["Смирнов А. В.", "420604", "Оптимизация PostgreSQL", "6/6", "100%", "Завершен"],
        ["Савостикова Е. Д.", "420604", "Оптимизация PostgreSQL", "6/6", "98%", "Завершен"],
        ["Ковалев М. С.", "420604", "Реляционные БД", "4/5", "82%", "Обучение"]
    ]
    
    y = 2.9
    for row_idx, r in enumerate(table_data):
        bg = "#e2e8f0" if row_idx == 0 else ("#f8fafc" if row_idx % 2 == 1 else "#ffffff")
        b = patches.Rectangle((0.8, y - 0.05), 6.4, 0.3, fc=bg, ec="#cbd5e1", lw=0.5)
        ax.add_patch(b)
        x_offsets = [0.9, 2.3, 3.1, 4.8, 5.5, 6.3]
        for col_idx, cell in enumerate(r):
            ax.text(x_offsets[col_idx], y + 0.1, cell, ha='left', va='center', 
                    fontsize=7, fontweight='bold' if row_idx == 0 else 'normal', color='#1e293b')
        y -= 0.32

    btn_excel = patches.FancyBboxPatch((4.6, 0.7), 2.6, 0.45, boxstyle="round,pad=0.05", ec="#16a34a", fc="#16a34a")
    ax.add_patch(btn_excel)
    ax.text(5.9, 0.92, "Экспорт ведомости в Excel 📊", ha='center', va='center', fontsize=8.5, fontweight='bold', color='white')
    
    fig.tight_layout()
    fig.savefig('reports_img/fig_4_6_mentor.png', dpi=150)
    plt.close(fig)

def make_fig_4_7():
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 4.5)
    ax.axis('off')
    
    card = patches.FancyBboxPatch((0.5, 0.4), 7.0, 3.8, boxstyle="round,pad=0.1", ec="#cbd5e1", fc="#ffffff", lw=1.5)
    ax.add_patch(card)
    
    ax.text(0.8, 3.8, "Панель администратора: Аналитический дашборд", ha='left', va='center', fontsize=11, fontweight='bold', color='#1e3a8a')
    
    # 4 KPI cards
    kpis = [
        {"title": "Обучающихся", "val": "24", "col": "#2563eb"},
        {"title": "Курсов активно", "val": "9", "col": "#16a34a"},
        {"title": "Заказов (ACID)", "val": "18", "col": "#d97706"},
        {"title": "Выручка", "val": "3 168 BYN", "col": "#7c3aed"}
    ]
    x_kpi = 0.8
    for k in kpis:
        kb = patches.FancyBboxPatch((x_kpi, 2.7), 1.5, 0.8, boxstyle="round,pad=0.04", ec=k["col"], fc="#f8fafc", lw=1.2)
        ax.add_patch(kb)
        ax.text(x_kpi + 0.75, 3.25, k["title"], ha='center', va='center', fontsize=7.5, color='#64748b')
        ax.text(x_kpi + 0.75, 2.95, k["val"], ha='center', va='center', fontsize=10, fontweight='bold', color=k["col"])
        x_kpi += 1.63
        
    # Chart area
    chart_bg = patches.Rectangle((0.8, 1.1), 3.0, 1.3, fc="#f1f5f9", ec="#cbd5e1")
    ax.add_patch(chart_bg)
    ax.text(2.3, 2.25, "Распределение уровней", ha='center', va='center', fontsize=7.5, fontweight='bold', color='#334155')
    
    # Mini bar chart
    levels = ["Базовый", "Средний", "Продв."]
    counts = [5, 11, 8]
    for idx, (l, c) in enumerate(zip(levels, counts)):
        bar = patches.Rectangle((1.0 + idx * 0.9, 1.2), 0.6, (c / 15.0) * 0.8, fc="#3b82f6")
        ax.add_patch(bar)
        ax.text(1.3 + idx * 0.9, 1.15, l[:4], ha='center', va='top', fontsize=6.5, color='#475569')

    # Word report button
    btn_word = patches.FancyBboxPatch((4.4, 1.3), 3.0, 0.45, boxstyle="round,pad=0.05", ec="#2563eb", fc="#2563eb")
    ax.add_patch(btn_word)
    ax.text(5.9, 1.52, "Аналитическая справка Word 📑", ha='center', va='center', fontsize=8, fontweight='bold', color='white')
    
    ax.text(5.9, 1.9, "Автоматическая выгрузка сводки\nв .docx по регламенту кафедры", ha='center', va='center', fontsize=7.5, color='#64748b')

    fig.tight_layout()
    fig.savefig('reports_img/fig_4_7_admin_dashboard.png', dpi=150)
    plt.close(fig)

def make_fig_4_8():
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 4.5)
    ax.axis('off')
    
    card = patches.FancyBboxPatch((0.5, 0.4), 7.0, 3.8, boxstyle="round,pad=0.1", ec="#cbd5e1", fc="#ffffff", lw=1.5)
    ax.add_patch(card)
    
    ax.text(0.8, 3.8, "Модуль пакетного импорта и экспорта банка тестов", ha='left', va='center', fontsize=11, fontweight='bold', color='#1e3a8a')
    
    # Export box
    exp_b = patches.FancyBboxPatch((0.8, 2.0), 3.0, 1.4, boxstyle="round,pad=0.05", ec="#3b82f6", fc="#f8fafc")
    ax.add_patch(exp_b)
    ax.text(2.3, 3.1, "Экспорт банка тестов", ha='center', va='center', fontsize=9, fontweight='bold', color='#1d4ed8')
    ax.text(2.3, 2.7, "Выгрузка вопросов и вариантов:", ha='center', va='center', fontsize=7.5, color='#475569')
    
    b_csv = patches.FancyBboxPatch((1.0, 2.15), 0.75, 0.35, boxstyle="round,pad=0.02", ec="#16a34a", fc="#16a34a")
    ax.add_patch(b_csv)
    ax.text(1.37, 2.32, "CSV", ha='center', va='center', fontsize=7.5, fontweight='bold', color='white')

    b_json = patches.FancyBboxPatch((1.9, 2.15), 0.75, 0.35, boxstyle="round,pad=0.02", ec="#d97706", fc="#d97706")
    ax.add_patch(b_json)
    ax.text(2.27, 2.32, "JSON", ha='center', va='center', fontsize=7.5, fontweight='bold', color='white')

    b_xml = patches.FancyBboxPatch((2.8, 2.15), 0.75, 0.35, boxstyle="round,pad=0.02", ec="#7c3aed", fc="#7c3aed")
    ax.add_patch(b_xml)
    ax.text(3.17, 2.32, "XML", ha='center', va='center', fontsize=7.5, fontweight='bold', color='white')

    # Import box
    imp_b = patches.FancyBboxPatch((4.2, 0.9), 3.0, 2.5, boxstyle="round,pad=0.05", ec="#16a34a", fc="#f8fafc")
    ax.add_patch(imp_b)
    ax.text(5.7, 3.1, "Пакетный импорт вопросов", ha='center', va='center', fontsize=9, fontweight='bold', color='#15803d')
    ax.text(5.7, 2.7, "Выберите файл со структурой\n(Листинг 3.10):", ha='center', va='center', fontsize=7.5, color='#475569')
    
    file_b = patches.Rectangle((4.4, 1.8), 2.6, 0.5, fc="#ffffff", ec="#cbd5e1")
    ax.add_patch(file_b)
    ax.text(4.5, 2.05, "bank_tests_db.csv", ha='left', va='center', fontsize=7.5, color='#334155')

    btn_imp = patches.FancyBboxPatch((4.7, 1.1), 2.0, 0.4, boxstyle="round,pad=0.04", ec="#16a34a", fc="#16a34a")
    ax.add_patch(btn_imp)
    ax.text(5.7, 1.3, "Загрузить в БД", ha='center', va='center', fontsize=8, fontweight='bold', color='white')

    fig.tight_layout()
    fig.savefig('reports_img/fig_4_8_import_export.png', dpi=150)
    plt.close(fig)

make_fig_3_1()
make_fig_3_2()
make_fig_4_1()
make_fig_4_2()
make_fig_4_3()
make_fig_4_4()
make_fig_4_5()
make_fig_4_6()
make_fig_4_7()
make_fig_4_8()
print("All 10 figures created successfully in reports_img!")
