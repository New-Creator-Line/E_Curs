import os
import sys

DB_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR = os.path.dirname(DB_DIR)
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from server import ensure_postgres_cluster
from db.db_manager import get_connection, release_connection

ensure_postgres_cluster()
conn = get_connection()
try:
    cur = conn.cursor()
    cur.execute('SELECT 1 + 1;')
    print('RESULT OF SELECT 1 + 1:', cur.fetchone()[0])

    schema_file = os.path.join(DB_DIR, 'schema.sql')
    with open(schema_file, 'r', encoding='utf-8') as f:
        cur.execute(f.read())
    conn.commit()
    print('SCHEMA APPLIED!')

    seed_file = os.path.join(DB_DIR, 'seed.sql')
    with open(seed_file, 'r', encoding='utf-8') as f:
        cur.execute(f.read())
    conn.commit()
    print('SEED APPLIED!')

    cur.execute("SELECT table_name FROM information_schema.tables WHERE table_schema = 'public' ORDER BY table_name;")
    tables = [r[0] for r in cur.fetchall()]
    print(f'TOTAL TABLES IN DB: {len(tables)}')
    for t in tables:
        print('  -', t)
finally:
    release_connection(conn)
print('ALL VERIFIED PERFECTLY!')
