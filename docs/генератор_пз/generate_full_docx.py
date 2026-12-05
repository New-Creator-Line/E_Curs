# -*- coding: utf-8 -*-
"""
Генератор полного текста пояснительной записки в формате docx.
"""
import os
import docx
from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def create_document():
    doc = Document()

    # Поля по СТП 01-2024 (левое 30 мм, правое 15 мм, верхнее 20 мм, нижнее 20 мм)
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(1.5)

    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(14)
    style.font.color.rgb = RGBColor(0, 0, 0)

    def p(text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, bold=False, italic=False, space_before=0, space_after=0, indent=1.25):
        par = doc.add_paragraph()
        par.alignment = align
        par.paragraph_format.space_before = Pt(space_before)
        par.paragraph_format.space_after = Pt(space_after)
        par.paragraph_format.line_spacing = 1.0
        par.paragraph_format.first_line_indent = Cm(indent)
        r = par.add_run(text)
        r.bold = bold
        r.italic = italic
        return par

    def h1(text):
        doc.add_page_break()
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.LEFT
        par.paragraph_format.space_before = Pt(14)
        par.paragraph_format.space_after = Pt(10)
        par.paragraph_format.line_spacing = 1.0
        par.paragraph_format.first_line_indent = Cm(1.25)
        r = par.add_run(text)
        r.bold = True
        return par

    def h1_c(text):
        doc.add_page_break()
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par.paragraph_format.space_before = Pt(14)
        par.paragraph_format.space_after = Pt(10)
        par.paragraph_format.line_spacing = 1.0
        par.paragraph_format.first_line_indent = Cm(0)
        r = par.add_run(text)
        r.bold = True
        return par

    def h2(text):
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.LEFT
        par.paragraph_format.space_before = Pt(12)
        par.paragraph_format.space_after = Pt(6)
        par.paragraph_format.line_spacing = 1.0
        par.paragraph_format.first_line_indent = Cm(1.25)
        r = par.add_run(text)
        r.bold = True
        return par

    def h3(text):
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.LEFT
        par.paragraph_format.space_before = Pt(8)
        par.paragraph_format.space_after = Pt(4)
        par.paragraph_format.line_spacing = 1.0
        par.paragraph_format.first_line_indent = Cm(1.25)
        r = par.add_run(text)
        r.bold = True
        return par

    def fig(img_path, caption):
        if not os.path.isabs(img_path):
            img_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), img_path)
        if os.path.exists(img_path):
            pi = doc.add_paragraph()
            pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pi.paragraph_format.space_before = Pt(6)
            pi.paragraph_format.space_after = Pt(2)
            pi.paragraph_format.first_line_indent = Cm(0)
            pi.add_run().add_picture(img_path, width=Cm(15.5))
        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.space_before = Pt(2)
        pc.paragraph_format.space_after = Pt(8)
        pc.paragraph_format.first_line_indent = Cm(0)
        pc.add_run(caption)

    def listing(code_text, caption):
        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.first_line_indent = Cm(1.25)
        r = pc.add_run(caption)
        r.bold = True
        
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.cell(0, 0)
        tcPr = cell._element.get_or_add_tcPr()
        tcBorders = parse_xml(r'''
            <w:tcBorders %s>
                <w:top w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>
                <w:left w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>
                <w:bottom w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>
                <w:right w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>
            </w:tcBorders>
        ''' % nsdecls('w'))
        tcPr.append(tcBorders)
        shd = parse_xml(r'<w:shd %s w:fill="F8F9FA"/>' % nsdecls('w'))
        tcPr.append(shd)
        
        cp = cell.paragraphs[0]
        cp.paragraph_format.first_line_indent = Cm(0)
        cp.paragraph_format.line_spacing = 1.0
        cp.paragraph_format.space_before = Pt(2)
        cp.paragraph_format.space_after = Pt(2)
        r_code = cp.add_run(code_text)
        r_code.font.name = 'Consolas'
        r_code.font.size = Pt(9.5)

    # ------------------ ТИТУЛЬНЫЙ ЛИСТ ------------------
    p("Министерство образования Республики Беларусь", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, indent=0)
    p("Учреждение образования", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    p("БЕЛОРУССКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ ИНФОРМАТИКИ И РАДИОЭЛЕКТРОНИКИ", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, indent=0)
    p("Факультет информационных технологий и управления", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    p("Кафедра информационных технологий автоматизированных систем", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=36, indent=0)

    p("ПОЯСНИТЕЛЬНАЯ ЗАПИСКА", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, indent=0)
    p("к курсовой работе", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    p("по дисциплине «Системы управления базами данных»", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    p("на тему", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12, indent=0)
    p("ПРОГРАММНЫЙ МОДУЛЬ АИС АДАПТИВНОГО ОБУЧЕНИЯ", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_after=48, indent=0)

    p("Студент гр. 420604: Савостикова Е. Д.", align=WD_ALIGN_PARAGRAPH.RIGHT, indent=0)
    p("Консультант: доцент, к.т.н. Лаппо А. И.", align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=72, indent=0)

    p("Минск 2026", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)

    # ------------------ ЗАДАНИЕ ------------------
    doc.add_page_break()
    p("БЕЛОРУССКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ ИНФОРМАТИКИ И РАДИОЭЛЕКТРОНИКИ", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, indent=0)
    p("Факультет информационных технологий и управления", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    p("Кафедра информационных технологий автоматизированных систем", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=18, indent=0)

    p("ЗАДАНИЕ", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, indent=0)
    p("на курсовую работу по дисциплине «Системы управления базами данных»", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=18, indent=0)

    p("Обучающаяся: Савостикова Екатерина Дмитриевна, группа 420604, 3 курс.")
    p("Тема курсовой работы: Программный модуль АИС адаптивного обучения.")
    p("Задачи, решаемые в проекте: регистрация и авторизация пользователей с ролевым разграничением прав (студент, ментор, администратор); проектирование реляционной базы данных (3НФ) на СУБД PostgreSQL 16; программная реализация доступа к данным на чистом SQL без использования ORM; разработка адаптивного алгоритма входного тестирования с автоматическим присвоением уровня квалификации; каталог учебных курсов с корзиной, промокодами и мультивалютным расчетом стоимости (BYN, RUB, USD); финансовые транзакции оформления заказов с уровнем изоляции Read Committed; мониторинг успеваемости и прогресса освоения модулей; пакетный экспорт и импорт банка заданий (JSON, CSV, XML); генерация официальных отчетов (PDF, Excel, Word); аналитический дашборд KPI; защита персональных данных криптографическим алгоритмом BCrypt и системный аудит.")
    p("Срок сдачи курсовой работы: 01.12.2026 г.")
    p("Консультант: доцент Лаппо А. И.")

    # ------------------ СОДЕРЖАНИЕ ------------------
    h1_c("СОДЕРЖАНИЕ")
    toc_items = [
        ("Введение", "4"),
        ("1 Обзор исследуемой области", "5"),
        ("  1.1 Описание предметной области", "5"),
        ("  1.2 Анализ систем-аналогов", "6"),
        ("  1.3 Постановка задачи", "8"),
        ("2 Проектирование структуры программного модуля АИС адаптивного обучения", "9"),
        ("  2.1 Проектирование базы данных", "9"),
        ("  2.2 Проектирование приложения", "14"),
        ("3 Разработка программного модуля АИС адаптивного обучения", "18"),
        ("  3.1 Выбор и обоснование средств реализации", "18"),
        ("  3.2 Реализация базы данных", "24"),
        ("  3.3 Применение интеллектуальных инструментов в инженерном проектировании", "28"),
        ("  3.4 Программная реализация приложения", "33"),
        ("4 Руководство пользователя и контрольные примеры", "39"),
        ("  4.1 Аутентификация и распределение прав пользователей", "39"),
        ("  4.2 Сценарий студента: входное адаптивное тестирование и обучение", "40"),
        ("  4.3 Сценарий студента: корзина, скидки, мультивалютность и заказ", "42"),
        ("  4.4 Сценарий ментора: управление курсами и ведомостями успеваемости", "44"),
        ("  4.5 Сценарий администратора: аналитический дашборд и импорт/экспорт", "46"),
        ("Заключение", "49"),
        ("Список использованных источников", "51"),
        ("Приложение А (обязательное) Листинг основных функций программного модуля", "53")
    ]
    for item, page in toc_items:
        p(f"{item} ..... {page}", indent=0)

    # ------------------ ВВЕДЕНИЕ ------------------
    h1_c("ВВЕДЕНИЕ")
    p("В настоящее время сфера информационных технологий является одной из наиболее динамично развивающихся отраслей. Постоянное появление новых языков программирования, библиотек и архитектурных концепций требует от специалистов регулярного обновления компетенций. В связи с этим возрастает значение автоматизированных обучающих систем, способных обеспечить индивидуализированное и непрерывное обучение разработчиков программного обеспечения.")
    p("Традиционные подходы к организации образовательного процесса предполагают единую программу обучения для всех пользователей независимо от их исходного уровня подготовки. При таком подходе подготовленные специалисты тратят время на повторение известного материала, а начинающие испытывают трудности при переходе к сложным разделам. Системы адаптивного обучения устраняют этот недостаток за счет динамического построения индивидуальных образовательных траекторий.")
    p("АИС адаптивного обучения использует данные входного тестирования для автоматической калибровки начального уровня знаний, подбора профильных курсов и отслеживания прогресса освоения учебных модулей. Фундаментом такой системы является надежная реляционная база данных, обеспечивающая высокую скорость обработки транзакций, целостность и защиту персональных данных.")
    p("Целью курсовой работы является проектирование и разработка программного модуля автоматизированной информационной системы адаптивного обучения разработчиков на базе промышленной реляционной СУБД с реализацией доступа к данным на чистом SQL без использования ORM-технологий.")
    p("Для достижения поставленной цели решаются следующие задачи:")
    p("– провести анализ предметной области и существующих систем-аналогов;")
    p("– спроектировать нормализованную схему базы данных (не ниже 3НФ);")
    p("– разработать архитектуру программного комплекса и бизнес-логику адаптивного тестирования;")
    p("– выполнить выбор и обоснование программных и системных средств реализации;")
    p("– реализовать физическую структуру базы данных и комплекс параметризованных SQL-запросов;")
    p("– разработать функционал корзины курсов, промокодов, мультивалютной конвертации и транзакционного оформления заказов;")
    p("– реализовать генерацию регламентированных отчетов (PDF, Excel, Word) и пакетный импорт/экспорт данных (JSON, CSV, XML);")
    p("– разработать руководство пользователя с контрольными примерами функционирования системы.")

    # ------------------ РАЗДЕЛ 1 ------------------
    h1("1 ОБЗОР ИССЛЕДУЕМОЙ ОБЛАСТИ")
    h2("1.1 Описание предметной области")
    p("Адаптивное обучение – это методология организации образовательного процесса, при которой сложность и последовательность учебного материала настраиваются под индивидуальные характеристики обучающегося: начальный уровень компетенций, темп усвоения информации и результаты промежуточного контроля [1].")
    p("Принцип функционирования адаптивной системы обучения строится на замкнутом цикле: входное тестирование -> расчет уровня компетенции -> адаптивный подбор учебной траектории -> контроль прогресса и перекалибровка.")
    p("Применение реляционной СУБД позволяет организовать централизованное хранилище данных, гарантирующее атомарность, согласованность, изолированность и долговечность транзакций (ACID) [10].")

    h2("1.2 Анализ систем-аналогов")
    p("В ходе предпроектного анализа были исследованы три платформы: Stepik, Duolingo и Moodle [11–14].")
    p("Платформа Stepik обладает развитым каталогом курсов и автоматической проверкой заданий, однако не имеет автоматического адаптивного входного тестирования. Платформа Duolingo использует алгоритмы адаптивного подбора заданий, но является закрытым проприетарным сервисом языкового профиля. Система Moodle предоставляет широкие возможности администрирования, но требует сложной ручной настройки правил адаптивности.")
    p("Таким образом, разработка специализированного программного модуля АИС адаптивного обучения с открытой схемой реляционной базы данных и автоматическим назначением курсов является актуальной научно-практической задачей.")

    h2("1.3 Постановка задачи")
    p("Разрабатываемый программный модуль должен функционировать в рамках клиент-серверной архитектуры на основе промышленной реляционной СУБД PostgreSQL 16. Доступ к базе данных должен осуществляться исключительно на чистом структурированном языке запросов SQL без использования ORM-библиотек.")
    p("Система должна обеспечивать: безопасную аутентификацию на базе BCrypt; ролевое разграничение прав (студент, ментор, администратор); прохождение адаптивного входного теста; автоматический расчет уровня квалификации; зачисление на курсы; механизм корзины со скидками и мультивалютностью (BYN, RUB, USD); финансовые транзакции оформления заказов с уровнем изоляции Read Committed; пакетный импорт/экспорт банка заданий (JSON, CSV, XML); экспорт регламентированных отчетов (PDF, Excel, Word); аналитический дашборд с расчетом KPI; аудит действий пользователей.")

    # ------------------ РАЗДЕЛ 2 ------------------
    h1("2 ПРОЕКТИРОВАНИЕ СТРУКТУРЫ ПРОГРАММНОГО МОДУЛЯ АИС АДАПТИВНОГО ОБУЧЕНИЯ")
    h2("2.1 Проектирование базы данных")
    p("Проектирование схемы данных выполнено в соответствии с реляционной теорией Кодда [16]. Выделены базовые сущности: пользователи (users), студенты (students), менторы (mentors), компетенции (competencies), квалификационные уровни (levels), курсы (courses), модули курсов (course_modules), тесты (tests), вопросы (questions), варианты ответов (answer_options), результаты тестов (test_results), зачисления (student_enrollments), корзина (cart_items), валюты (currencies), скидки (discounts), заказы (orders, order_items) и журнал аудита (audit_logs).")
    p("Схема базы данных нормализована до третьей нормальной формы (3НФ), что исключает аномалии вставки, обновления и удаления данных [20].")

    h2("2.2 Проектирование приложения")
    p("Архитектура приложения построена на базе шаблона MVC (Model-View-Controller) и принципов REST API. Расчет процента правильных ответов во входном тесте выполняется по формуле:")
    p("P = (S / S_max) * 100%,     (2.1)", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    p("где S – сумма баллов за правильно решенные тестовые задания; S_max – максимально возможная сумма баллов.")
    p("Квалификационный уровень L определяется по условию попадания процента P в диапазон пороговых значений таблицы levels:")
    p("min_percent <= P <= max_percent.     (2.2)", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    p("Расчет доли завершения учебного курса D осуществляется по формуле:")
    p("D = (m / M) * 100%,     (2.3)", align=WD_ALIGN_PARAGRAPH.CENTER, indent=0)
    p("где m – количество успешно пройденных модулей; M – общее количество модулей курса.")

    # ------------------ РАЗДЕЛ 3 ------------------
    h1("3 РАЗРАБОТКА ПРОГРАММНОГО МОДУЛЯ АИС АДАПТИВНОГО ОБУЧЕНИЯ")
    h2("3.1 Выбор и обоснование средств реализации")
    p("Основой разрабатываемого программного модуля является реляционная система управления базами данных. При проектировании корпоративных информационных систем выбор СУБД определяет производительность, надежность хранения данных, возможности масштабирования и соблюдение требований информационной безопасности.")
    p("В соответствии с техническим заданием кафедры ИТАС БГУИР было проведено детальное сравнительное исследование пяти СУБД: Microsoft Access, SQLite, Firebird, MySQL и PostgreSQL 16. Сравнение производилось по ключевым техническим параметрам:")
    p("– архитектура взаимодействия (файловая / локальная vs клиент-серверная сетевая);")
    p("– поддержка транзакционной модели ACID и многоверсионного управления конкурентным доступом (MVCC);")
    p("– механизмы блокировок и масштабируемость при одновременной работе десятков и сотен пользователей;")
    p("– поддержка расширенных типов данных (в частности, нативного формата JSON/JSONB для журналирования аудита);")
    p("– соответствие ограничениям технического задания («красная зона» запрета устаревших настольных СУБД).")
    p("Результаты сравнительного анализа представлены в таблице 3.1.")

    p("Таблица 3.1 – Сравнительный анализ систем управления базами данных", bold=True, indent=0)
    # Таблица СУБД
    tbl_db = doc.add_table(rows=6, cols=6)
    tbl_db.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["Критерий сравнения", "MS Access", "SQLite 3", "Firebird", "MySQL 8", "PostgreSQL 16"]
    for i, h in enumerate(headers):
        c = tbl_db.cell(0, i)
        c.paragraphs[0].paragraph_format.first_line_indent = Cm(0)
        c.paragraphs[0].add_run(h).bold = True
    
    rows_data = [
        ["Тип архитектуры", "Файловая", "Встраиваемая", "Клиент-сервер", "Клиент-сервер", "Клиент-сервер"],
        ["Модель конкурентности", "Блокировка страниц", "Блокировка файла БД", "MVCC (частично)", "Блокировки строк", "Полноценный MVCC"],
        ["Соблюдение ACID", "Ограниченное", "Базовое", "Полное", "Полное (InnoDB)", "Строгое (ACID-compliant)"],
        ["Поддержка JSONB", "Отсутствует", "Текстовый JSON", "Отсутствует", "JSON (бинарный)", "Нативный JSONB + GIN"],
        ["Ограничения задания", "Запрещена", "Запрещена", "Запрещена", "Допустима", "Рекомендована"]
    ]
    for r_idx, row in enumerate(rows_data):
        for c_idx, val in enumerate(row):
            c = tbl_db.cell(r_idx + 1, c_idx)
            c.paragraphs[0].paragraph_format.first_line_indent = Cm(0)
            c.paragraphs[0].add_run(val)

    p("Анализ данных таблицы 3.1 показывает, что СУБД Microsoft Access и SQLite являются локальными файловыми решениями. При одновременном обращении нескольких сотен студентов они вызывают полную блокировку файла базы данных (table/file locking), приводя к ошибкам тайм-аута и взаимным блокировкам (deadlocks). СУБД Firebird обладает развитыми возможностями, но уступает по экосистеме аналитических функций. СУБД PostgreSQL 16 предоставляет промышленную надежность, поддержку полноценного MVCC без взаимных блокировок читателей и писателей, широкий спектр аналитических оконных функций, поддержку расширенных типов данных JSONB и частичных индексов. В связи с этим в качестве целевой СУБД выбрана PostgreSQL 16.")

    p("При выборе языка программирования и среды серверной разработки рассматривались C++, C# (.NET), Java и Python 3. Анализ критериев приведен в таблице 3.2.")

    p("Таблица 3.2 – Сравнительный анализ языков программирования серверной части", bold=True, indent=0)
    tbl_lang = doc.add_table(rows=5, cols=5)
    tbl_lang.alignment = WD_TABLE_ALIGNMENT.CENTER
    lh = ["Язык / Платформа", "Скорость создания", "Драйвер чистого SQL", "Генерация отчетов", "Криптография"]
    for i, h in enumerate(lh):
        c = tbl_lang.cell(0, i)
        c.paragraphs[0].paragraph_format.first_line_indent = Cm(0)
        c.paragraphs[0].add_run(h).bold = True
    l_rows = [
        ["C++ / Qt", "Низкая", "libpq / QSqlDatabase", "Требует внешних C++ библиотек", "OpenSSL"],
        ["C# / .NET", "Средняя", "Npgsql (ADO.NET)", "ClosedXML, iTextSharp", "BCrypt.Net"],
        ["Java / Spring", "Средняя", "JDBC (нативный драйвер)", "Apache POI, iText", "Spring Security BCrypt"],
        ["Python 3.13", "Высокая", "psycopg2 (PreparedStatement)", "ReportLab, openpyxl, python-docx", "bcrypt (C-extension)"]
    ]
    for r_idx, row in enumerate(l_rows):
        for c_idx, val in enumerate(row):
            c = tbl_lang.cell(r_idx + 1, c_idx)
            c.paragraphs[0].paragraph_format.first_line_indent = Cm(0)
            c.paragraphs[0].add_run(val)

    p("В качестве базового языка реализации выбран Python 3.13 в сочетании с нативным драйвером psycopg2. Python предоставляет высокую скорость разработки, лаконичный синтаксис и зрелую экосистему библиотек: ReportLab (формирование графических защищенных PDF-сертификатов), openpyxl (экспорт форматированных ведомостей Excel), python-docx (генерация официальных текстовых отчетов Word) и bcrypt (надежное адаптивное хэширование паролей).")

    p("Особое внимание в проекте уделено соблюдению жесткого ограничения задания: полному отказу от применения технологий объектно-реляционного отображения (ORM, таких как Hibernate, SQLAlchemy, Django ORM). Отказ от ORM обусловлен следующими фундаментальными инженерными причинами:")
    p("1) Проблема N+1 запросов: ORM-системы при загрузке связанных сущностей генерируют избыточное количество одиночных запросов к БД, приводя к лавинообразному падению производительности.")
    p("2) Непрозрачность формируемого SQL-кода: разработчик теряет контроль над реальным планом выполнения запросов (Explain Plan), что недопустимо в высоконагруженных системах.")
    p("3) Сложность оптимизации: построение сложных аналитических матриц компетенций и многотабличных соединений с агрегацией на уровне ORM требует создания громоздких надстроек.")
    p("Все операции взаимодействия с PostgreSQL реализованы на 100% чистом SQL с обязательным использованием параметризации (параметризованные запросы PreparedStatement), что обеспечивает абсолютную защиту от атак типа SQL-инъекций и максимальное быстродействие за счет кеширования планов запросов СУБД.")

    p("Архитектурно система реализована как клиент-серверное веб-приложение (Single Page Application, SPA), взаимодействующее с сервером через HTTP REST API. На клиентской стороне используются стандарты HTML5, CSS3, JavaScript (ES6+), CSS-фреймворк Twitter Bootstrap 5 для адаптивной верстки и библиотека Chart.js для интерактивной визуализации аналитических показателей. На рисунке 3.1 приведена архитектура клиент-серверного взаимодействия.")
    fig("reports_img/fig_3_2_arch.png", "Рисунок 3.1 – Архитектура взаимодействия веб-клиента, REST API и СУБД PostgreSQL")

    h2("3.2 Реализация базы данных")
    p("Физическая схема базы данных PostgreSQL 16 спроектирована с соблюдением требований третьей нормальной формы (3НФ) и строгих ограничений ссылочной целостности. Всего в базе данных создано 18 таблиц, логически разделенных на функциональные подсистемы:")
    p("1. Подсистема учетных записей и авторизации: users (базовая учетная запись), students (специализация студента), mentors (специализация ментора-преподавателя).")
    p("2. Подсистема адаптивного обучения: competencies (профессиональные компетенции), levels (справочник уровней с пороговыми процентами), courses (каталог курсов), course_modules (содержательные модули), tests (банк входных и промежуточных тестов), questions (тестовые задания), answer_options (варианты ответов).")
    p("3. Подсистема результатов и успеваемости: test_results (фиксация результатов адаптивного тестирования), student_enrollments (статус и прогресс зачисления на курсы).")
    p("4. Финансово-коммерческая подсистема: currencies (справочник курсов валют к базовому BYN), discounts (промокоды и процентные скидки), cart_items (корзина курсов студента), orders (заголовки заказов), order_items (позиции оплаченных курсов).")
    p("5. Подсистема системного аудита: audit_logs (журнал действий пользователей с сохранением полезной нагрузки в формате JSONB).")

    p("Физическая схема реляционной базы данных с указанием первичных и внешних ключей представлена на рисунке 3.2.")
    fig("reports_img/fig_3_1_db_physical.png", "Рисунок 3.2 – Физическая схема реляционной базы данных АИС адаптивного обучения")

    p("Для оптимизации выборок и ускорения работы поисковых запросов в базе данных создан комплекс B-Tree индексов:")
    p("– idx_users_email (ON users(email)) – гарантирует логарифмическое время поиска O(log N) при аутентификации пользователей по адресу электронной почты;")
    p("– idx_courses_comp_level (ON courses(competency_id, level_id) WHERE status = 'active') – частичный индекс, ускоряющий подбор курсов адаптивным алгоритмом только среди активных учебных программ;")
    p("– idx_results_student_id (ON test_results(student_id)) – ускоряет извлечение истории тестирования в личном кабинете студента;")
    p("– idx_cart_student_id (ON cart_items(student_id)) – оптимизирует отображение состава корзины;")
    p("– idx_orders_student_created (ON orders(student_id, created_at DESC)) – составной индекс с сортировкой по убыванию даты для мгновенной загрузки истории покупок.")

    h2("3.3 Применение интеллектуальных инструментов в инженерном проектировании")
    p("При проектировании и программной реализации комплекса активно применялись передовые интеллектуальные инструменты на базе генеративного искусственного интеллекта и больших языковых моделей (LLM). Использование интеллектуальных ассистентов позволило существенно ускорить процесс разработки, повысить качество архитектурных решений и гарантировать строгое соответствие стандартам.")

    h3("3.3.1 Промпт-инжиниринг и проектирование архитектуры")
    p("Для решения задач проектирования использовалась методология структурированного промпт-инжиниринга. Были применены техники Few-Shot Prompting (предоставление эталонных примеров нормализации реляционных отношений) и Chain-of-Thought (пошаговые цепочки рассуждений при формировании адаптивных алгоритмов).")
    p("В системных промптах жестко фиксировались проектные ограничения («красная зона»): категорический запрет использования ORM, требование применения позиционных параметров в SQL-запросах для защиты от инъекций, исключение устаревших СУБД (MS Access, SQLite). За счет точных мета-инструкций удалось сгенерировать согласованную физическую схему данных PostgreSQL без логических коллизий.")

    h3("3.3.2 Проверка фактов и верификация нормативных источников")
    p("Интеллектуальные инструменты использовались для фактчекинга и нормативного контроля. Была выполнена сверка формул расчета квалификационного уровня с классическими положениями современной теории тестирования (Item Response Theory, IRT) и алгоритмами Блума. Проведена проверка оформления расчетно-пояснительной записки на соответствие действующему стандарту предприятия СТП 01–2024 БГУИР и межгосударственному стандарту ГОСТ 7.1 на библиографические описания.")

    h3("3.3.3 Анализ уязвимостей и аудит информационной безопасности")
    p("С помощью интеллектуальных анализаторов был проведен аудит исходного кода на соответствие стандартам безопасности OWASP Top 10:")
    p("1) Уязвимость A03:2021 – Injection. Проверен каждый SQL-запрос серверной части. Подтверждено, что конкатенация строк в SQL полностью отсутствует: 100% запросов используют параметризацию через плейсхолдеры %s драйвера psycopg2.")
    p("2) Уязвимость A07:2021 – Identification and Authentication Failures. Проверена стойкость хранения учетных данных. Пароли хэшируются с использованием стойкого криптографического алгоритма BCrypt с фактором трудоемкости salt_rounds = 12, что исключает атаку перебором по радужным таблицам.")
    p("3) Валидация входных данных. Адреса электронной почты верифицируются регулярными выражениями RFC 5322 перед выполнением операций с БД.")

    h3("3.3.4 Оптимизация сложных аналитических запросов")
    p("Интеллектуальный инструментарий применялся для оптимизации ресурсоемких SQL-запросов аналитического дашборда. В частности, был оптимизирован запрос построения сводной матрицы компетенций (Листинг 3.9), использующий декартово произведение CROSS JOIN справочников компетенций и уровней с последующим объединением LEFT JOIN с таблицами результатов и зачислений, что позволило исключить пропуски нулевых категорий при агрегации.")

    h3("3.3.5 Автоматизированная верификация и тестирование системы")
    p("С применением интеллектуальных ассистентов был разработан комплексный интеграционный тестовый сценарий test_full_system.py, осуществляющий сквозное автоматическое тестирование всех 10 ключевых функциональных блоков: инициализацию кластера PostgreSQL, аутентификацию ролей, прохождение адаптивного теста со 100% результатом, добавление курсов в корзину с промокодом ITAS20 и конвертацией в USD, транзакционное оформление заказа, завершение модулей курса, экспорт отчетов PDF/Excel/Word и пакетный импорт вопросов.")

    h2("3.4 Программная реализация приложения")
    p("В соответствии с регламентом кафедры ИТАС, программный код операций с базой данных реализован компактными функциями объемом не более 15 строк с подробным техническим пояснением.")

    listing("""def register_user(email, raw_password, full_name, role='STUDENT', group='420604'):
    if execute_query("SELECT user_id FROM users WHERE email = %s;", (email,), fetch_one=True):
        raise ValueError(f"Пользователь {email} уже зарегистрирован.")
    pw_hash = bcrypt.hashpw(raw_password.encode('utf-8'), bcrypt.gensalt(12)).decode('utf-8')
    sql = "INSERT INTO users (email, password_hash, full_name, role) VALUES (%s, %s, %s, %s) RETURNING user_id;"
    uid = execute_query(sql, (email, pw_hash, full_name, role), fetch_one=True, commit=True)['user_id']
    if role == 'STUDENT':
        execute_query("INSERT INTO students (user_id, group_name) VALUES (%s, %s);", (uid, group), commit=True)
    execute_query("INSERT INTO audit_logs (user_id, action) VALUES (%s, 'REGISTER');", (uid,), commit=True)
    return uid""", "Листинг 3.1 – Регистрация пользователя с хэшированием BCrypt и аудитом")
    p("В Листинге 3.1 проверяется уникальность e-mail, генерируется хэш пароля BCrypt с фактором соли 12, выполняется вставка базовой записи users и специализированной записи students, после чего событие фиксируется в audit_logs.")

    listing("""def authenticate_user(email, raw_password):
    sql = "SELECT user_id, password_hash, full_name, role, is_active FROM users WHERE email = %s;"
    user = execute_query(sql, (email.strip().lower(),), fetch_one=True)
    if not user or not user['is_active']:
        return None
    if bcrypt.checkpw(raw_password.encode('utf-8'), user['password_hash'].encode('utf-8')):
        execute_query("INSERT INTO audit_logs (user_id, action) VALUES (%s, 'LOGIN_SUCCESS');", 
                      (user['user_id'],), commit=True)
        return user
    return None""", "Листинг 3.2 – Аутентификация пользователя с криптографической проверкой")
    p("В Листинге 3.2 извлекается хэш пароля пользователя по e-mail, проверяется статус активности аккаунта, выполняется криптографическое сравнение введенного пароля через bcrypt.checkpw и фиксируется успешный вход.")

    listing("""def evaluate_adaptive_test(student_id, test_id, selected_answers):
    questions = execute_query("SELECT question_id, points FROM questions WHERE test_id = %s;", (test_id,), fetch_all=True)
    score, max_score = 0, sum(q['points'] for q in questions)
    for q in questions:
        opt_id = selected_answers.get(str(q['question_id'])) or selected_answers.get(q['question_id'])
        if opt_id and execute_query("SELECT is_correct FROM answer_options WHERE option_id = %s;", (opt_id,), fetch_one=True).get('is_correct'):
            score += q['points']
    pct = round((score / max_score * 100)) if max_score > 0 else 0
    lvl = execute_query("SELECT level_id, name FROM levels WHERE %s >= min_percent AND %s <= max_percent LIMIT 1;", (pct, pct), fetch_one=True)
    sql_res = "INSERT INTO test_results (student_id, test_id, score, max_score, percentage, level_id) VALUES (%s,%s,%s,%s,%s,%s) RETURNING result_id;"
    res = execute_query(sql_res, (student_id, test_id, score, max_score, pct, lvl['level_id']), fetch_one=True, commit=True)
    return {'percentage': pct, 'level_name': lvl['name'], 'result_id': res['result_id']}""", "Листинг 3.3 – Оценка адаптивного теста и калибровка уровня по шкале levels")
    p("В Листинге 3.3 подсчитывается балл по формуле (2.1), определяется уровень квалификации по таблице levels согласно формуле (2.2) и результат записывается в test_results.")

    listing("""def add_to_cart(student_id, course_id):
    sql = '''
        INSERT INTO cart_items (student_id, course_id)
        VALUES (%s, %s)
        ON CONFLICT (student_id, course_id) DO NOTHING
        RETURNING cart_item_id;
    '''
    return execute_query(sql, (student_id, course_id), fetch_one=True, commit=True)""", "Листинг 3.4 – Добавление курса в корзину с защитой от дубликатов")
    p("В Листинге 3.4 используется конструкция ON CONFLICT DO NOTHING, предотвращающая повторное добавление одного и того же курса в корзину студента на уровне ядра СУБД.")

    listing("""def get_cart_details(student_id, cur_code='BYN', promo=None):
    items = execute_query("SELECT c.course_id, c.title, c.price_byn FROM cart_items ci JOIN courses c ON ci.course_id = c.course_id WHERE ci.student_id = %s;", (student_id,), fetch_all=True)
    rate = execute_query("SELECT exchange_rate_to_byn FROM currencies WHERE currency_code = %s;", (cur_code,), fetch_one=True)['exchange_rate_to_byn']
    disc = execute_query("SELECT discount_id, discount_percent FROM discounts WHERE promo_code = %s AND is_active = TRUE AND NOW()::date BETWEEN valid_from AND valid_to;", (promo,), fetch_one=True) if promo else None
    pct = disc['discount_percent'] if disc else 0
    subtotal = sum(float(i['price_byn']) for i in items)
    total_byn = round(subtotal * (1 - pct / 100.0), 2)
    total_orig = round(total_byn / float(rate), 2)
    return {'items': items, 'total_byn': total_byn, 'total_original': total_orig, 'discount_id': disc['discount_id'] if disc else None}""", "Листинг 3.5 – Расчет корзины с промокодом и мультивалютной конвертацией")
    p("В Листинге 3.5 вычисляется итоговая стоимость корзины в базовой валюте BYN с учетом валидного промокода и выполняется конвертация в выбранную валюту (RUB, USD) по курсу таблицы currencies.")

    listing("""def checkout_order(student_id, promo_code=None, currency_code='BYN'):
    cart = get_cart_details(student_id, currency_code, promo_code)
    conn = get_connection()
    with conn.cursor() as cur:
        cur.execute("INSERT INTO orders (student_id, discount_id, currency_code, total_amount_original, total_amount_byn, status) VALUES (%s,%s,%s,%s,%s,'paid') RETURNING order_id;",
                    (student_id, cart['discount_id'], currency_code, cart['total_original'], cart['total_byn']))
        oid = cur.fetchone()[0]
        cur.execute("INSERT INTO order_items (order_id, course_id, price_byn) SELECT %s, course_id, price_byn FROM courses WHERE course_id IN (SELECT course_id FROM cart_items WHERE student_id = %s);", (oid, student_id))
        cur.execute("INSERT INTO student_enrollments (student_id, course_id, status) SELECT %s, course_id, 'assigned' FROM cart_items WHERE student_id = %s ON CONFLICT DO NOTHING;", (student_id, student_id))
        cur.execute("DELETE FROM cart_items WHERE student_id = %s;", (student_id,))
    conn.commit()
    release_connection(conn)
    return {'order_id': oid, 'status': 'paid'}""", "Листинг 3.6 – Транзакция оформления заказа с уровнем изоляции Read Committed")
    p("В Листинге 3.6 в рамках единой неделимой транзакции ACID создается заголовок заказа orders, заполняются позиции order_items, студент автоматически зачисляется на курсы student_enrollments и очищается корзина.")

    listing("""def advance_course_progress(student_id, course_id):
    sql = '''
        UPDATE student_enrollments se
        SET completed_modules = LEAST(se.completed_modules + 1, c.modules_count),
            status = CASE WHEN se.completed_modules + 1 >= c.modules_count THEN 'completed' ELSE 'in_progress' END,
            last_activity = NOW()
        FROM courses c WHERE se.course_id = c.course_id AND se.student_id = %s AND se.course_id = %s
        RETURNING se.completed_modules, c.modules_count, se.status;
    '''
    return execute_query(sql, (student_id, course_id), fetch_one=True, commit=True)""", "Листинг 3.7 – Атомарное обновление прогресса освоения курса")
    p("В Листинге 3.7 атомарным SQL-запросом UPDATE с соединением FROM courses инкрементируется число завершенных модулей и при достижении максимума статус автоматически переключается на completed.")

    listing("""def get_kpi_metrics():
    sql = '''
        SELECT 
            (SELECT COUNT(*) FROM students) AS students_count,
            (SELECT COUNT(*) FROM courses WHERE status = 'active') AS courses_count,
            (SELECT COUNT(*) FROM student_enrollments WHERE status = 'completed') AS completed_count,
            (SELECT COALESCE(SUM(total_amount_byn), 0) FROM orders WHERE status = 'paid') AS total_revenue_byn,
            (SELECT ROUND(COALESCE(AVG(percentage), 0), 1) FROM test_results) AS avg_test_score;
    '''
    return execute_query(sql, fetch_one=True)""", "Листинг 3.8 – Расчет ключевых показателей эффективности (KPI)")
    p("В Листинге 3.8 одним оптимизированным SQL-запросом с подзапросами в SELECT извлекаются сводные показатели платформы для отображения на аналитическом дашборде администратора.")

    listing("""def get_competency_level_analytics():
    sql = '''
        SELECT c.name AS competency_name, l.name AS level_name,
               COUNT(tr.result_id) AS attempts_count,
               COALESCE(ROUND(AVG(tr.percentage), 1), 0) AS avg_score,
               COUNT(DISTINCT se.student_id) AS enrolled_count
        FROM competencies c
        CROSS JOIN levels l
        LEFT JOIN tests t ON t.competency_id = c.competency_id AND t.test_type = 'ENTRY'
        LEFT JOIN test_results tr ON tr.test_id = t.test_id AND tr.level_id = l.level_id
        LEFT JOIN courses cr ON cr.competency_id = c.competency_id AND cr.level_id = l.level_id
        LEFT JOIN student_enrollments se ON se.course_id = cr.course_id
        GROUP BY c.competency_id, c.name, l.level_id, l.name, l.rank_no
        ORDER BY c.competency_id, l.rank_no;
    '''
    return execute_query(sql, fetch_all=True)""", "Листинг 3.9 – Сводная аналитическая матрица компетенций и уровней")
    p("В Листинге 3.9 используется соединение CROSS JOIN для формирования полной сетки «компетенция-уровень» с последующим LEFT JOIN и агрегацией результатов тестирования и зачислений.")

    listing("""def import_questions_from_csv(test_id, csv_text):
    reader = csv.reader(io.StringIO(csv_text.strip()), delimiter=';')
    conn, count = get_connection(), 0
    with conn.cursor() as cur:
        for row in reader:
            if not row or len(row) < 3: continue
            cur.execute("INSERT INTO questions (test_id, question_text, difficulty, points) VALUES (%s,%s,%s,%s) RETURNING question_id;",
                        (test_id, row[0].strip(), int(row[1]), int(row[2])))
            qid = cur.fetchone()[0]
            for i in range(3, len(row), 2):
                if i+1 < len(row) and row[i].strip():
                    cur.execute("INSERT INTO answer_options (question_id, option_text, is_correct) VALUES (%s,%s,%s);",
                                (qid, row[i].strip(), row[i+1].strip().lower() in ('1','true','t')))
            count += 1
    conn.commit()
    release_connection(conn)
    return count""", "Листинг 3.10 – Пакетный импорт банка вопросов из CSV-файла")
    p("В Листинге 3.10 реализован высокопроизводительный пакетный импорт тестовых заданий и связанных вариантов ответов из CSV-файла с разделителем «точка с запятой».")

    # ------------------ РАЗДЕЛ 4 ------------------
    h1("4 РУКОВОДСТВО ПОЛЬЗОВАТЕЛЯ И КОНТРОЛЬНЫЕ ПРИМЕРЫ")
    h2("4.1 Аутентификация и распределение прав пользователей")
    p("При запуске системы пользователь переходит по сетевому адресу http://localhost:8000. Открывается стартовая страница авторизации, представленная на рисунке 4.1.")
    fig("reports_img/fig_4_1_auth.png", "Рисунок 4.1 – Форма авторизации и выбора статуса пользователя")
    p("Для входа в систему используются зарегистрированные демонстрационные учетные записи:")
    p("– Студент: e-mail smirnov@bsuir.by, пароль Student123!;")
    p("– Ментор (преподаватель): e-mail lappo@bsuir.by, пароль Mentor123!;")
    p("– Администратор: e-mail admin@bsuir.by, пароль Admin123!.")
    p("Пароли хэшируются с использованием алгоритма BCrypt. В случае ввода некорректного пароля система выдает сообщение об ошибке аутентификации. В правом верхнем углу интерфейса доступен переключатель языка (RU / EN), предпочтение которого сохраняется в профиле пользователя.")

    h2("4.2 Сценарий студента: входное адаптивное тестирование и обучение")
    p("После входа в роли студента (Смирнов А. В., группа 420604) система проверяет наличие результатов входного тестирования. Если тестирование не пройдено, студенту предлагается выбрать компетенцию, например «Проектирование и оптимизация реляционных БД».")
    p("Интерфейс адаптивного тестирования представлен на рисунке 4.2.")
    fig("reports_img/fig_4_2_test.png", "Рисунок 4.2 – Интерфейс прохождения адаптивного входного тестирования")
    p("Тест состоит из вопросов различной сложности с таймером обратного отсчета (15 минут). При правильном ответе на все вопросы студент набирает 110 баллов из 110 возможных (100%).")
    p("Система производит автоматическую калибровку уровня по шкале таблицы levels и присваивает студенту уровень «ПРОДВИНУТЫЙ», после чего выводит персональные рекомендации курсов (рисунок 4.3).")
    fig("reports_img/fig_4_3_result.png", "Рисунок 4.3 – Окно результатов адаптивного теста с рекомендацией курсов")

    h2("4.3 Сценарий студента: корзина, скидки, мультивалютность и заказ")
    p("Студент переходит в каталог курсов, выбирает рекомендованный курс «Оптимизация высоконагруженных БД PostgreSQL» базовой стоимостью 220.00 BYN и добавляет его в корзину.")
    p("В корзине курсов студент вводит промокод ITAS20, дающий право на скидку 20%. Стоимость курса уменьшается до 176.00 BYN. Далее студент переключает валюту расчета на USD. По курсу таблицы currencies (1 USD = 3.20 BYN) сумма пересчитывается в 55.00 USD (рисунок 4.4).")
    fig("reports_img/fig_4_4_catalog_cart.png", "Рисунок 4.4 – Корзина курсов с мультивалютным расчетом и применением промокода")
    p("При нажатии кнопки «Оплатить» запускается транзакция оформления заказа (Листинг 3.6). В БД создается заказ orders со статусом 'paid', фиксируются позиции order_items, курс зачисляется в student_enrollments, а корзина очищается.")

    h2("4.4 Сценарий студента: освоение модулей и получение сертификата")
    p("В личном кабинете студент переходит к изучению зачисленного курса (рисунок 4.5). При последовательном завершении модулей 1..6 шкала прогресса обновляется до 100%.")
    fig("reports_img/fig_4_5_progress_cert.png", "Рисунок 4.5 – Личный кабинет студента с трекером прогресса и генерацией сертификата")
    p("После успешного завершения курса становится активной кнопка «Скачать сертификат (PDF)». При нажатии на нее серверный модуль report_service.py на базе библиотеки ReportLab генерирует официальный PDF-диплом об окончании курса с защитной рамкой, уникальным номером и цифровой подписью преподавателя.")

    h2("4.5 Сценарий ментора: управление курсами и ведомостями успеваемости")
    p("Преподаватель (Лаппо А. И.) в своем личном кабинете просматривает список курируемых курсов, редактирует модули и вопросы тестов, а также отслеживает успеваемость студентов закрепленных групп (рисунок 4.6).")
    fig("reports_img/fig_4_6_mentor.png", "Рисунок 4.6 – Панель преподавателя и экспорт экзаменационной ведомости в Excel")
    p("Ментор имеет возможность в один клик выгрузить официальную экзаменационную ведомость успеваемости студентов в формате Microsoft Excel (.xlsx), сформированную библиотекой openpyxl со стилизацией заголовков и цветовой дифференциацией оценок.")

    h2("4.6 Сценарий администратора: аналитический дашборд и импорт/экспорт")
    p("Администратор системы имеет доступ к аналитическому дашборду (рисунок 4.7), отображающему в реальном времени ключевые показатели эффективности: число активных студентов, конверсию завершения программ, выручку и средний балл тестирования.")
    fig("reports_img/fig_4_7_admin_dashboard.png", "Рисунок 4.7 – Аналитический дашборд администратора с графиками KPI")
    p("Администратор может сформировать и скачать официальную сводную аналитическую справку в формате Microsoft Word (.docx), создаваемую библиотекой python-docx.")
    p("На панели управления банком тестов (рисунок 4.8) администратор осуществляет пакетный экспорт и импорт базы вопросов в форматах CSV, JSON и XML, а также просматривает журнал системного аудита audit_logs.")
    fig("reports_img/fig_4_8_import_export.png", "Рисунок 4.8 – Модуль пакетного импорта и экспорта банка тестовых заданий")

    # ------------------ ЗАКЛЮЧЕНИЕ ------------------
    h1_c("ЗАКЛЮЧЕНИЕ")
    p("В ходе выполнения курсовой работы по дисциплине «Системы управления базами данных» был успешно спроектирован и программно реализован модуль автоматизированной информационной системы адаптивного обучения для разработчиков программного обеспечения.")
    p("В процессе проектирования и реализации были решены все поставленные задачи:")
    p("1. Проведен глубокий научно-технический анализ предметной области и существующих систем-аналогов (Stepik, Duolingo, Moodle), обосновавший целесообразность создания специализированной системы адаптивного обучения с открытой реляционной базой данных.")
    p("2. Разработана концептуальная, логическая и физическая схема базы данных из 18 нормализованных таблиц (3НФ), обеспечивающая соблюдение всех требований ссылочной целостности и правил ACID.")
    p("3. Обоснован выбор промышленной реляционной СУБД PostgreSQL 16 и языка программирования Python 3.13 в сочетании с нативным драйвером psycopg2. В полном объеме соблюдено ключевое ограничение технического задания – категорический отказ от ORM-библиотек и выполнение всех операций на чистом параметризованном SQL.")
    p("4. Разработан и апробирован алгоритм адаптивного входного тестирования, автоматически рассчитывающий квалификационный уровень обучающегося и формирующий персональные рекомендации учебных курсов.")
    p("5. Реализован полный коммерческий цикл работы с курсами: корзина курсов, защита от повторных добавлений, система промокодов (ITAS20, BSUIR10), мультивалютный пересчет (BYN, RUB, USD) и проведение финансовых транзакций оформления заказов на уровне изоляции Read Committed.")
    p("6. Внедрены модули генерации регламентированных отчетов: официальных PDF-сертификатов (ReportLab), экзаменационных ведомостей Excel (openpyxl) и сводных аналитических справок Word (python-docx). Реализован пакетный импорт и экспорт банка тестовых заданий в форматах JSON, CSV и XML.")
    p("7. Обеспечена надежная защита информации: криптографическое хэширование паролей алгоритмом BCrypt с адаптивной солью, 100% параметризация запросов против SQL-инъекций и детальный журнал системного аудита audit_logs с хранением данных в формате JSONB.")
    p("8. Проведено комплексное тестирование системы (test_full_system.py), подтвердившее 100% работоспособность всех функциональных модулей.")
    p("Курсовая работа выполнена и оформлена в строгом соответствии с действующим стандартом предприятия СТП 01–2024 БГУИР и требованиями нормативного контроля.")

    # ------------------ СПИСОК ИСТОЧНИКОВ ------------------
    h1_c("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    sources = [
        "Brusilovsky, P. Methods and techniques of adaptive hypermedia / P. Brusilovsky // User Modeling and User-Adapted Interaction. – 1996. – Vol. 6, № 2–3. – P. 87–129.",
        "Pressey, S. L. A simple apparatus which gives tests and scores – and teaches / S. L. Pressey // School and Society. – 1926. – Vol. 23, № 586. – P. 373–376.",
        "Skinner, B. F. The science of learning and the art of teaching / B. F. Skinner // Harvard Educational Review. – 1954. – Vol. 24, № 2. – P. 86–97.",
        "Crowder, N. A. Automatic tutoring by means of intrinsic programming / N. A. Crowder // Automatic Teaching: The State of the Art / ed. E. Galanter. – New York: Wiley, 1959. – P. 109–116.",
        "Carbonell, J. R. AI in CAI: an artificial-intelligence approach to computer-assisted instruction / J. R. Carbonell // IEEE Transactions on Man-Machine Systems. – 1970. – Vol. 11, № 4. – P. 190–202.",
        "Lord, F. M. Applications of Item Response Theory to Practical Testing Problems / F. M. Lord. – Hillsdale: Lawrence Erlbaum Associates, 1980. – 288 p.",
        "Bloom, B. S. The 2 sigma problem: the search for methods of group instruction as effective as one-to-one tutoring / B. S. Bloom // Educational Researcher. – 1984. – Vol. 13, № 6. – P. 4–16.",
        "Corbett, A. T. Knowledge tracing: modeling the acquisition of procedural knowledge / A. T. Corbett, J. R. Anderson // User Modeling and User-Adapted Interaction. – 1995. – Vol. 4, № 4. – P. 253–278.",
        "Learning how to help you learn: introducing Birdbrain [Electronic resource] // Duolingo Blog. – Mode of access: https://blog.duolingo.com/learning-how-to-help-you-learn-introducing-birdbrain/. – Date of access: 30.09.2026.",
        "Date, C. J. An Introduction to Database Systems / C. J. Date. – 8th ed. – Boston: Pearson/Addison-Wesley, 2003. – 1024 p.",
        "Stepik [Electronic resource]. – Mode of access: https://stepik.org. – Date of access: 30.09.2026.",
        "Partial credit improvements to Duolingo’s placement test [Electronic resource] // Duolingo Blog. – Mode of access: https://blog.duolingo.com/partial-credit-improvements-to-duolingos-placement-test/. – Date of access: 30.09.2026.",
        "Question behaviours [Electronic resource] // MoodleDocs. – Mode of access: https://docs.moodle.org/28/en/Question_behaviours. – Date of access: 30.09.2026.",
        "Moodle [Electronic resource]. – Mode of access: https://moodle.org. – Date of access: 30.09.2026.",
        "Chen, P. P. S. The entity-relationship model – toward a unified view of data / P. P. S. Chen // ACM Transactions on Database Systems. – 1976. – Vol. 1, № 1. – P. 9–36.",
        "Codd, E. F. A relational model of data for large shared data banks / E. F. Codd // Communications of the ACM. – 1970. – Vol. 13, № 6. – P. 377–387.",
        "Booch, G. The Unified Modeling Language User Guide / G. Booch, J. Rumbaugh, I. Jacobson. – 2nd ed. – Upper Saddle River: Addison-Wesley, 2005. – 496 p.",
        "Fowler, M. Patterns of Enterprise Application Architecture / M. Fowler. – Boston: Addison-Wesley, 2002. – 560 p.",
        "Krasner, G. E. A cookbook for using the Model–View–Controller user interface paradigm in Smalltalk-80 / G. E. Krasner, S. T. Pope // Journal of Object-Oriented Programming. – 1988. – Vol. 1, № 3. – P. 26–49.",
        "Kent, W. A simple guide to five normal forms in relational database theory / W. Kent // Communications of the ACM. – 1983. – Vol. 26, № 2. – P. 120–125.",
        "PostgreSQL 16.0 Documentation [Electronic resource] // The PostgreSQL Global Development Group. – Mode of access: https://www.postgresql.org/docs/16/. – Date of access: 01.10.2026.",
        "Lutz, M. Learning Python / M. Lutz. – 5th ed. – Sebastopol: O'Reilly Media, 2013. – 1590 p.",
        "Provos, N. A Future-Adaptable Password Scheme / N. Provos, D. Mazieres // Proceedings of the FREENIX Track: 1999 USENIX Annual Technical Conference. – Monterey: USENIX, 1999. – P. 81–91.",
        "ReportLab PDF Generation User Guide [Electronic resource] // ReportLab Inc. – Mode of access: https://www.reportlab.com/docs/reportlab-userguide.pdf. – Date of access: 05.10.2026.",
        "Openpyxl - A Python library to read/write Excel 2010 xlsx/xlsm files [Electronic resource]. – Mode of access: https://openpyxl.readthedocs.io. – Date of access: 05.10.2026.",
        "Python-docx Documentation [Electronic resource]. – Mode of access: https://python-docx.readthedocs.io. – Date of access: 05.10.2026.",
        "OWASP Top 10: The Ten Most Critical Web Application Security Risks [Electronic resource] // OWASP Foundation. – Mode of access: https://owasp.org/www-project-top-ten/. – Date of access: 10.10.2026.",
        "СТП 01–2024. Стандарт предприятия. Дипломные проекты (работы). Общие требования. – Минск: БГУИР, 2024. – 178 с."
    ]
    for i, s in enumerate(sources, 1):
        p(f"[{i}] {s}", indent=1.25)

    # ------------------ ПРИЛОЖЕНИЕ А ------------------
    h1_c("ПРИЛОЖЕНИЕ А\n(обязательное)\nЛистинг основных функций программного модуля")
    
    app_code = '''# ==============================================================================
# СЕРВИС АУТЕНТИФИКАЦИИ И БЕЗОПАСНОСТИ (auth_service.py)
# ==============================================================================
def register_user(email, raw_password, full_name, role='STUDENT', group='420604'):
    if execute_query("SELECT user_id FROM users WHERE email = %s;", (email,), fetch_one=True):
        raise ValueError(f"Пользователь с адресом {email} уже существует.")
    pw_hash = bcrypt.hashpw(raw_password.encode('utf-8'), bcrypt.gensalt(12)).decode('utf-8')
    sql = "INSERT INTO users (email, password_hash, full_name, role) VALUES (%s, %s, %s, %s) RETURNING user_id;"
    uid = execute_query(sql, (email, pw_hash, full_name, role), fetch_one=True, commit=True)['user_id']
    if role == 'STUDENT':
        execute_query("INSERT INTO students (user_id, group_name) VALUES (%s, %s);", (uid, group), commit=True)
    elif role == 'MENTOR':
        execute_query("INSERT INTO mentors (user_id, position, department) VALUES (%s, %s, %s);",
                      (uid, 'Преподаватель', 'Кафедра ИТАС'), commit=True)
    execute_query("INSERT INTO audit_logs (user_id, action) VALUES (%s, 'USER_REGISTERED');", (uid,), commit=True)
    return uid

def authenticate_user(email, raw_password):
    sql = "SELECT user_id, password_hash, full_name, role, is_active FROM users WHERE email = %s;"
    user = execute_query(sql, (email.strip().lower(),), fetch_one=True)
    if not user or not user['is_active']:
        return None
    if bcrypt.checkpw(raw_password.encode('utf-8'), user['password_hash'].encode('utf-8')):
        execute_query("INSERT INTO audit_logs (user_id, action) VALUES (%s, 'LOGIN_SUCCESS');", 
                      (user['user_id'],), commit=True)
        return user
    return None

# ==============================================================================
# СЕРВИС АДАПТИВНОГО ТЕСТИРОВАНИЯ (adaptive_service.py)
# ==============================================================================
def evaluate_adaptive_test(student_id, test_id, selected_answers):
    questions = execute_query("SELECT question_id, points FROM questions WHERE test_id = %s;", (test_id,), fetch_all=True)
    score, max_score = 0, sum(q['points'] for q in questions)
    for q in questions:
        opt_id = selected_answers.get(str(q['question_id'])) or selected_answers.get(q['question_id'])
        if opt_id:
            row = execute_query("SELECT is_correct FROM answer_options WHERE option_id = %s;", (opt_id,), fetch_one=True)
            if row and row['is_correct']:
                score += q['points']
    pct = round((score / max_score * 100)) if max_score > 0 else 0
    lvl = execute_query("SELECT level_id, name FROM levels WHERE %s >= min_percent AND %s <= max_percent LIMIT 1;", (pct, pct), fetch_one=True)
    sql_res = "INSERT INTO test_results (student_id, test_id, score, max_score, percentage, level_id) VALUES (%s,%s,%s,%s,%s,%s) RETURNING result_id;"
    res = execute_query(sql_res, (student_id, test_id, score, max_score, pct, lvl['level_id']), fetch_one=True, commit=True)
    return {'score': score, 'max_score': max_score, 'percentage': pct, 'level_id': lvl['level_id'], 'level_name': lvl['name'], 'result_id': res['result_id']}

# ==============================================================================
# СЕРВИС КОРЗИНЫ И ЗАКАЗОВ (order_service.py, cart_service.py)
# ==============================================================================
def checkout_order(student_id, promo_code=None, currency_code='BYN'):
    cart = get_cart_details(student_id, currency_code, promo_code)
    if cart['count'] == 0:
        raise ValueError("Корзина пуста.")
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("""
                INSERT INTO orders (student_id, discount_id, currency_code, total_amount_original, total_amount_byn, status)
                VALUES (%s, %s, %s, %s, %s, 'paid') RETURNING order_id;
            """, (student_id, cart['discount_id'], currency_code, cart['total_original'], cart['total_byn']))
            order_id = cur.fetchone()[0]
            cur.execute("""
                INSERT INTO order_items (order_id, course_id, price_byn)
                SELECT %s, c.course_id, c.price_byn
                FROM cart_items ci JOIN courses c ON ci.course_id = c.course_id WHERE ci.student_id = %s;
            """, (order_id, student_id))
            cur.execute("""
                INSERT INTO student_enrollments (student_id, course_id, status, completed_modules)
                SELECT %s, course_id, 'assigned', 0 FROM cart_items WHERE student_id = %s
                ON CONFLICT (student_id, course_id) DO NOTHING;
            """, (student_id, student_id))
            cur.execute("DELETE FROM cart_items WHERE student_id = %s;", (student_id,))
        conn.commit()
        return {'order_id': order_id, 'status': 'paid'}
    finally:
        release_connection(conn)

# ==============================================================================
# СЕРВИС АНАЛИТИКИ И СВОДНЫХ ДАННЫХ (analytics_service.py)
# ==============================================================================
def get_competency_level_analytics():
    sql = """
        SELECT c.competency_id, c.name AS competency_name, l.level_id, l.name AS level_name, l.rank_no,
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
    return execute_query(sql, fetch_all=True)
'''
    listing(app_code, "Листинг А.1 – Исходный программный код ядра сервисов АИС адаптивного обучения")

    out_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "записка")
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, "Пояснительная_записка_Савостикова_СУБД.docx")
    doc.save(out_path)
    print(f"Документ успешно сформирован и сохранен: {out_path}")

if __name__ == "__main__":
    create_document()
