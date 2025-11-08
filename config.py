import psycopg2
from psycopg2.extras import RealDictCursor

DB_CONFIG = {
    'host': 'localhost',
    'port': 5432,
    'dbname': 'Tool management system',
    'user': 'postgres',
    'password': 'Jawwad@123'
}

def get_connection():
    conn = psycopg2.connect(**DB_CONFIG)
    return conn

def fetch_tools():
    conn = get_connection()
    cur = conn.cursor(cursor_factory=RealDictCursor)
    cur.execute("SELECT tool_id, tool_name, make, model, size FROM tools ORDER BY tool_id")
    tools = cur.fetchall()
    cur.close()
    conn.close()
    return tools
