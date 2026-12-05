# E_Curs — Курсовой проект по СУБД (АИС адаптивного обучения)

Курсовой проект по дисциплине **«Системы управления базами данных»** (БГУИР, кафедра ИТАС, 2026).  
Тема: **«Программный модуль АИС адаптивного обучения»**.

---

## Структура репозитория

```text
E_Curs/
├── adaptive_learning_system/   # Веб-приложение (Python HTTP/REST API + PostgreSQL без ORM + SPA)
│   ├── api/                    # Точка входа для Vercel Serverless
│   ├── db/                     # schema.sql (3НФ), seed.sql, db_manager.py, test_setup.py
│   ├── services/               # Бизнес-логика (auth, adaptive, courses, cart, orders, reports, ...)
│   ├── static/                 # Веб-интерфейс (HTML, CSS, JS)
│   ├── requirements.txt        # Основные Python-зависимости приложения
│   ├── server.py               # Локальный HTTP-сервер и автоинициализация БД
│   ├── tray_launcher.pyw       # Тихий запуск в системном трее Windows
│   └── test_full_system.py     # Интеграционные тесты
├── Запустить_АИС.bat           # Быстрый запуск в системном трее (Windows)
├── Поделиться_в_интернете.bat  # Публикация локального сервера через туннель
└── docs/                       # Пояснительная записка, диаграммы и материалы курсовой
    ├── записка/                # Версии пояснительной записки (.docx) и отчет нормоконтроля СТП
    ├── диаграммы/              # Схемы ER, Use Case, Activity, Class, Sequence (.drawio, .png, .svg, .pdf)
    ├── генератор_пз/           # Скрипты генерации ПЗ, рисунки (reports_img/) и форматтер СТП 01-2024
    └── материалы/              # Методические указания, плакат и справочные материалы
```

---

## Запуск проекта на другом компьютере

### 1. Требования
- **Python 3.10+**
- **PostgreSQL 14–17** (локально или облачная БД: Neon / Supabase)

### 2. Установка зависимостей
```bash
pip install -r adaptive_learning_system/requirements.txt
```
*(Опционально, только для запуска в системном трее Windows через `Запустить_АИС.bat`: `pip install pillow pystray`)*

### 3. Подключение к PostgreSQL
Поддерживаются переменные окружения (по умолчанию используется локальный PostgreSQL на `127.0.0.1:5433`, база `postgres`, пользователь `postgres`):

- **Вариант A — через строку подключения (локально или облако):**
  ```bash
  set DATABASE_URL=postgresql://postgres:your_password@127.0.0.1:5432/postgres
  ```
- **Вариант B — через отдельные параметры:**
  ```bash
  set DB_HOST=127.0.0.1
  set DB_PORT=5432
  set DB_NAME=postgres
  set DB_USER=postgres
  set DB_PASSWORD=your_password
  ```
- **Вариант C — автоподнятие локального кластера (Windows):**  
  Если PostgreSQL установлен в `C:\Program Files\PostgreSQL\<версия>\bin` (или задан `PG_BIN`) и порт `5433` свободен, `server.py` автоматически создаст локальный кластер в папке `db_cluster/` (она исключена из Git) и применит `schema.sql` и `seed.sql`.

### 4. Запуск сервера и проверка
```bash
python adaptive_learning_system/server.py
```
После запуска приложение доступно по адресу: `http://localhost:8000`.  
Для прогона интеграционных тестов:
```bash
python adaptive_learning_system/test_full_system.py
```

Подробное описание функционала, архитектуры и тестовых аккаунтов см. в [`adaptive_learning_system/README.md`](adaptive_learning_system/README.md).

---

## Продолжение работы над пояснительной запиской

- Основные файлы записки находятся в `docs/записка/`:
  - `Пояснительная_записка_Савостикова_ИТАС_ФИТУ_2026_ИТОГОВАЯ.docx` — актуальная итоговая версия ПЗ;
  - `Пояснительная_записка_Савостикова_ИТАС_ФИТУ_2026_СЫРАЯ.docx` — исходный черновик до форматирования по СТП;
  - `отчет_нормоконтроля_СТП.md` — замечания и список исправлений по СТП 01-2024.
- Исходные диаграммы для редактирования (`.drawio`) лежат в `docs/диаграммы/` (открываются в [diagrams.net](https://app.diagrams.net/)).
- В `docs/генератор_пз/` находятся скрипты генерации иллюстраций/черновика (`create_figures.py`, `generate_full_docx.py`) и инструмент нормоконтроля по СТП 01-2024:
  ```bash
  python docs/генератор_пз/stp-docx-formatter/scripts/format_stp.py <вход.docx> <выход.docx>
  ```
