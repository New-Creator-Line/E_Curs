"""
Сервис почтовых уведомлений (e-mail) и системного оповещения.
Реализует требования по регистрации, заказам и сертификатам.
"""

from db.db_manager import execute_query

def send_notification_email(recipient_email, subject, body_text):
    """
    Эмуляция и логирование отправки e-mail сообщений в журнал аудита.
    При необходимости легко подключается к реальному SMTP-серверу (smtplib).
    """
    print(f"\n[EMAIL DISPATCH] >>> To: {recipient_email}")
    print(f"[EMAIL DISPATCH] >>> Subject: {subject}")
    print(f"[EMAIL DISPATCH] >>> Body:\n{body_text}\n" + "-"*40)
    
    # Запись в системный журнал аудита
    execute_query(
        "INSERT INTO audit_logs (user_id, action, details) "
        "SELECT user_id, 'EMAIL_SENT', %s FROM users WHERE email = %s;",
        (f'{{"subject": "{subject}", "to": "{recipient_email}"}}', recipient_email),
        commit=True
    )
    return True

def notify_registration(email, name):
    subject = "Добро пожаловать в АИС Адаптивного обучения БГУИР"
    body = (
        f"Здравствуйте, {name}!\n\n"
        f"Ваша учетная запись успешно зарегистрирована в системе адаптивного обучения.\n"
        f"Логин: {email}\n\n"
        f"Для начала обучения пройдите входное адаптивное тестирование для определения вашего уровня знаний."
    )
    return send_notification_email(email, subject, body)

def notify_order_paid(email, order_id, total_amount, currency):
    subject = f"Заказ №{order_id} успешно оплачен"
    body = (
        f"Ваш заказ №{order_id} на сумму {total_amount:.2f} {currency} успешно подтвержден и оплачен.\n"
        f"Образовательные курсы активированы в вашем личном кабинете."
    )
    return send_notification_email(email, subject, body)

def notify_course_completed(email, course_title):
    subject = f"Поздравляем с завершением курса «{course_title}»"
    body = (
        f"Вы успешно завершили изучение всех модулей курса «{course_title}»!\n"
        f"Вам доступен официальный сертификат в формате PDF в вашем личном кабинете."
    )
    return send_notification_email(email, subject, body)
