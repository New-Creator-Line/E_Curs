"""
Сервис оформления заказов и финансовых транзакций на чистом SQL.
Реализует транзакционную процедуру (Листинг 3.3) с уровнем изоляции Read Committed.
"""

import psycopg2
from decimal import Decimal
from db.db_manager import get_connection, release_connection, execute_query
from services.cart_service import get_cart_details

def checkout_order(student_id, promo_code=None, currency_code='BYN'):
    """
    Транзакционная процедура оформления заказа (Листинг 3.3).
    Выполняет атомарный перенос курсов из корзины в позиции заказа и зачисление студента.
    """
    cart = get_cart_details(student_id, currency_code, promo_code)
    if cart['count'] == 0:
        raise ValueError("Корзина пуста. Невозможно оформить заказ.")
        
    conn = get_connection()
    try:
        # Установка уровня изоляции транзакции Read Committed
        conn.set_isolation_level(psycopg2.extensions.ISOLATION_LEVEL_READ_COMMITTED) if hasattr(conn, 'set_isolation_level') else None
        with conn.cursor() as cur:
            # 1. Создание заголовка заказа
            insert_order_sql = """
                INSERT INTO orders (student_id, discount_id, currency_code, total_amount_original, total_amount_byn, status)
                VALUES (%s, %s, %s, %s, %s, 'paid')
                RETURNING order_id;
            """
            cur.execute(insert_order_sql, (
                student_id,
                cart['discount_id'],
                cart['currency_code'],
                Decimal(str(cart['total_original'])),
                Decimal(str(cart['total_byn']))
            ))
            order_id = cur.fetchone()[0]
            
            # 2. Перенос позиций корзины в order_items с фиксацией цен
            insert_items_sql = """
                INSERT INTO order_items (order_id, course_id, price_byn)
                SELECT %s, c.course_id, c.price_byn
                FROM cart_items ci
                JOIN courses c ON ci.course_id = c.course_id
                WHERE ci.student_id = %s;
            """
            cur.execute(insert_items_sql, (order_id, student_id))
            
            # 3. Автоматическое зачисление студента на курсы (student_enrollments)
            enroll_sql = """
                INSERT INTO student_enrollments (student_id, course_id, status, completed_modules)
                SELECT %s, course_id, 'assigned', 0
                FROM cart_items
                WHERE student_id = %s
                ON CONFLICT (student_id, course_id) DO NOTHING;
            """
            cur.execute(enroll_sql, (student_id, student_id))
            
            # 4. Очистка корзины студента
            cur.execute("DELETE FROM cart_items WHERE student_id = %s;", (student_id,))
            
            # 5. Журнал аудита
            cur.execute("INSERT INTO audit_logs (user_id, action, details) VALUES (%s, %s, %s);",
                        (student_id, 'ORDER_PAID', 
                         f'{{"order_id": {order_id}, "total_byn": {cart["total_byn"]}, "currency": "{cart["currency_code"]}"}}'))
                         
        conn.commit()
        return {
            'order_id': order_id,
            'total_original': cart['total_original'],
            'total_byn': cart['total_byn'],
            'currency_code': cart['currency_code'],
            'status': 'paid'
        }
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        release_connection(conn)

def get_order_history(student_id):
    sql = """
        SELECT o.order_id, o.created_at, o.total_amount_original, o.total_amount_byn, o.currency_code, o.status,
               d.promo_code, d.discount_percent,
               COUNT(oi.order_item_id) AS items_count
        FROM orders o
        LEFT JOIN discounts d ON o.discount_id = d.discount_id
        JOIN order_items oi ON o.order_id = oi.order_id
        WHERE o.student_id = %s
        GROUP BY o.order_id, o.created_at, o.total_amount_original, o.total_amount_byn, o.currency_code, o.status,
                 d.promo_code, d.discount_percent
        ORDER BY o.created_at DESC;
    """
    orders = execute_query(sql, (student_id,), fetch_all=True)
    for ord_item in orders:
        items = execute_query("""
            SELECT c.course_id, c.title, oi.price_byn
            FROM order_items oi
            JOIN courses c ON oi.course_id = c.course_id
            WHERE oi.order_id = %s;
        """, (ord_item['order_id'],), fetch_all=True)
        ord_item['items'] = items
    return orders

def get_all_orders():
    sql = """
        SELECT o.order_id, o.created_at, o.total_amount_original, o.total_amount_byn, o.currency_code, o.status,
               u.full_name AS student_name, u.email AS student_email,
               d.promo_code, d.discount_percent,
               COUNT(oi.order_item_id) AS items_count
        FROM orders o
        JOIN users u ON o.student_id = u.user_id
        LEFT JOIN discounts d ON o.discount_id = d.discount_id
        JOIN order_items oi ON o.order_id = oi.order_id
        GROUP BY o.order_id, o.created_at, o.total_amount_original, o.total_amount_byn, o.currency_code, o.status,
                 u.full_name, u.email, d.promo_code, d.discount_percent
        ORDER BY o.created_at DESC;
    """
    return execute_query(sql, fetch_all=True)
