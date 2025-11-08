from flask import Blueprint, jsonify, request
import psycopg2
from psycopg2.extras import RealDictCursor
from config import DB_CONFIG

bp = Blueprint('tools', __name__)

def get_conn():
    return psycopg2.connect(**DB_CONFIG)

@bp.route('/', methods=['GET'])
def get_tools():
    conn = get_conn()
    cur = conn.cursor(cursor_factory=RealDictCursor)
    cur.execute("SELECT * FROM tools ORDER BY tool_id ASC")
    tools = cur.fetchall()
    cur.close()
    conn.close()
    return jsonify(tools)

@bp.route('/', methods=['POST'])
def add_tool():
    data = request.json
    tool_name = data.get('tool_name')
    make = data.get('make')
    model_no = data.get('model_no')
    size = data.get('size')

    if not tool_name or not make:
        return jsonify({'error': 'tool_name and make are required'}), 400

    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "INSERT INTO tools (tool_name, make, model_no, size) VALUES (%s, %s, %s, %s) RETURNING tool_id",
        (tool_name, make, model_no, size)
    )
    new_id = cur.fetchone()[0]
    conn.commit()
    cur.close()
    conn.close()
    return jsonify({'tool_id': new_id, 'message': 'Tool added successfully'}), 201
