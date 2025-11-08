from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, render_template_string, send_file, Response
import openpyxl
import psycopg2
import psycopg2.extras
import os
import pdfkit
import pandas as pd
import tempfile
import subprocess
import win32com.client 
from db import (
    fetch_sites, fetch_suppliers, fetch_tools, fetch_rate,
    fetch_transactions, fetch_transactions_by_tool,
    count_tools, count_sites, count_suppliers,
    add_transaction_with_masters,
    generate_next_tr_id,
    find_tool_id_by_details,
    find_supplier_id_by_name,
    find_or_create_site,
    find_or_create_supplier,
    find_or_create_rate,
    find_or_create_site,
    generate_transaction_id,
    find_or_create_tool,
    get_connection
)
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from decimal import Decimal, ROUND_HALF_UP
from reportlab.pdfgen import canvas
from copy import copy
from reportlab.lib.pagesizes import A4
from psycopg2.extras import RealDictCursor
import pandas as pd
import io
from io import BytesIO
from functools import wraps
from flask import make_response
from flask_login import (
    LoginManager, UserMixin, login_user, login_required,
    logout_user, current_user
)

app = Flask(__name__)
app.secret_key = 'your_secret_key'  # for flash messages

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, "templates_excel", "PO_NCP_wadala.xlsx")

login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'  # redirect to login page if not logged in

# Create a simple user class
class User(UserMixin):
    def __init__(self, id):
        self.id = id

# user_loader function
@login_manager.user_loader
def load_user(user_id):
    return User(user_id)

# login route
@app.route('/', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        if username == "Admin" and password == "Cosmos@123":
            user = User(username)
            login_user(user)
            return redirect(url_for('dashboard'))
        else:
            flash("Invalid credentials", "danger")
    return render_template('login.html')

from flask_login import logout_user

@app.route('/logout')
@login_required
def logout():
    logout_user()
    flash("Logged out successfully!", "success")
    return redirect(url_for('login'))


def nocache(view):
    @wraps(view)
    def no_cache(*args, **kwargs):
        response = make_response(view(*args, **kwargs))
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, post-check=0, pre-check=0, max-age=0"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "-1"
        return response
    return no_cache


# =========================================================
# DASHBOARD
# =========================================================
@app.route('/')
def home():
    return redirect(url_for('login'))  # Always redirect to login first

@app.route('/dashboard')
@login_required
@nocache  # prevent caching
def dashboard():
    try:
        total_tools = count_tools()
        total_suppliers = count_suppliers()
        total_sites = count_sites()
    except Exception as e:
        flash(f"Error loading dashboard: {str(e)}", "danger")
        total_tools = total_suppliers = total_sites = 0

    summary = {
        'total_tools': total_tools,
        'total_suppliers': total_suppliers,
        'total_sites': total_sites,
    }

    return render_template(
        'index.html',
        summary=summary,
        username=current_user.id
    )


# =========================================================
# BASIC MASTER PAGES
# =========================================================
@app.route('/sites')
def sites_page():
    try:
        sites = fetch_sites()
    except Exception as e:
        flash(f"Error loading sites: {str(e)}", "danger")
        sites = []
    return render_template('sites.html', sites=sites)

@app.route('/suppliers')
def suppliers_page():
    try:
        suppliers = fetch_suppliers()
    except Exception as e:
        flash(f"Error loading suppliers: {str(e)}", "danger")
        suppliers = []
    return render_template('suppliers.html', suppliers=suppliers)

@app.route('/tools')
def tools_page():
    try:
        tools = fetch_tools()
    except Exception as e:
        flash(f"Error loading tools: {str(e)}", "danger")
        tools = []
    return render_template('tools.html', tools=tools)

@app.route("/rate")
def rate():
    try:
        with get_connection() as conn:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cur:
                cur.execute("""
                    SELECT 
                        r.rate_id,
                        t.product_name,
                        t.make,
                        t.model_no,
                        t.size,
                        s.supplier_name,
                        r.rate_pu
                    FROM rate r
                    LEFT JOIN tools t ON r.tool_id = t.tool_id
                    LEFT JOIN suppliers s ON r.supplier_id = s.supplier_id
                """)
                rates = cur.fetchall()
        return render_template("rate.html", rates=rates)
    except Exception as e:
        return str(e), 500

@app.route("/rate_comparison")
def rate_comparison():
    return render_template("rate_comparison.html")

@app.route("/api/rate_comparison", methods=["GET"])
def api_rate_comparison():
    supplier_name = request.args.get("supplier_name")  # optional filter for a single supplier
    supplier_id = None

    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:

            # Optional supplier filter
            if supplier_name:
                pattern = supplier_name.strip().lower() + "%"
                cur.execute("""
                    SELECT supplier_id, supplier_name
                    FROM suppliers
                    WHERE LOWER(TRIM(supplier_name)) ILIKE %s
                """, (pattern,))
                row = cur.fetchone()
                if row:
                    supplier_id = row["supplier_id"]
                    supplier_name = row["supplier_name"]
                else:
                    return jsonify({"error": f"Supplier '{supplier_name}' not found"}), 404

            # --- Fetch all tools ---
            cur.execute("SELECT tool_id, product_name, make, model_no, size FROM tools")
            tools = pd.DataFrame(cur.fetchall())
            for col in ["make", "model_no", "size"]:
                tools[col] = tools.get(col, "").fillna("")

            # --- Fetch all suppliers ---
            cur.execute("SELECT supplier_id, supplier_name FROM suppliers")
            suppliers = pd.DataFrame(cur.fetchall())

            # --- Fetch rates ---
            query = "SELECT tool_id, supplier_id, COALESCE(rate_pu,0) AS rate_pu FROM rate"
            params = []
            if supplier_id:
                query += " WHERE supplier_id = %s"
                params.append(supplier_id)
            cur.execute(query, params)
            rates = pd.DataFrame(cur.fetchall())

    if rates.empty:
        return jsonify([])

    # --- Keep all tools that have at least one rate ---
    valid_tools = rates["tool_id"].unique().tolist()
    rates = rates[rates["tool_id"].isin(valid_tools)]
    tools = tools[tools["tool_id"].isin(valid_tools)]

    # --- Create full tool × supplier table ---
    full = tools.assign(key=1).merge(suppliers.assign(key=1), on="key").drop("key", axis=1)
    full = full.merge(rates, on=["tool_id", "supplier_id"], how="left")
    full["rate_pu"] = full["rate_pu"].fillna(0)

    # --- Pivot ---
    pivot = full.pivot_table(
        index=["tool_id", "product_name", "make", "model_no", "size"],
        columns="supplier_name",
        values="rate_pu",
        aggfunc="first"
    ).reset_index()

    pivot.columns.name = None
    pivot = pivot.rename_axis(None, axis=1)

    # --- Best Rate ---
    supplier_cols = [c for c in pivot.columns if c not in ["tool_id", "product_name", "make", "model_no", "size"]]
    if supplier_cols:
        pivot["Best Rate"] = pivot[supplier_cols].replace(0, pd.NA).min(axis=1)
    else:
        pivot["Best Rate"] = None

    return jsonify(pivot.to_dict(orient="records"))


# Your DB connection
conn = psycopg2.connect(
    host='localhost',
    port=5432,
    dbname='Tool management system',
    user='postgres',
    password='Jawwad@123'
)

# --- Generate Next Tool ID ---
@app.route("/get_next_tool_id")
def get_next_tool_id():
    cur = conn.cursor()
    # Extract numeric part after "TL"
    cur.execute("SELECT MAX(CAST(SUBSTRING(tool_id, 3) AS INTEGER)) FROM tools")
    max_num = cur.fetchone()[0]
    cur.close()
    if max_num is None:
        next_id = "TL1"
    else:
        next_id = f"TL{max_num + 1}"
    return jsonify({"next_id": next_id})


# --- Add Tool ---
@app.route("/add_tool", methods=["POST"])
def add_tool():
    data = request.get_json()
    tool_id = data.get("tool_id")
    product_name = data.get("product_name")
    make = data.get("make")
    model_no = data.get("model_no")
    size = data.get("size")

    cur = conn.cursor()
    cur.execute(
        "INSERT INTO tools (tool_id, product_name, make, model_no, size) VALUES (%s,%s,%s,%s,%s)",
        (tool_id, product_name, make, model_no, size)
    )
    conn.commit()
    cur.close()
    return jsonify({"status": "success", "message": "Tool added successfully"})

@app.route("/get_next_supplier_id")
def get_next_supplier_id():
    cursor = conn.cursor()
    try:
        # Make sure table name and column are correct
        cursor.execute("""
            SELECT supplier_id FROM suppliers;
        """)
        all_ids = cursor.fetchall()
        max_num = 0
        for row in all_ids:
            sid = row[0]  # supplier_id like "SUP1"
            if sid.startswith("SUP"):
                num_part = sid[3:]  # get number after "SUP"
                if num_part.isdigit():
                    max_num = max(max_num, int(num_part))
        next_id = f"SUP{max_num + 1}"
    except Exception as e:
        print("Error fetching next supplier ID:", e)
        next_id = "SUP1"
    finally:
        cursor.close()
    return jsonify({"next_id": next_id})


# Add supplier
@app.route("/add_supplier", methods=["POST"])
def add_supplier():
    data = request.get_json()
    supplier_id = data.get("supplier_id")
    supplier_name = data.get("supplier_name")
    contact = data.get("contact")
    gst_no = data.get("gst_no")
    location = data.get("location")

    if not supplier_id or not supplier_name:
        return jsonify({"status": "error", "message": "Supplier ID and Name are required"})

    cursor = conn.cursor()
    try:
        cursor.execute("""
            INSERT INTO suppliers (supplier_id, supplier_name, contact, gst_no, location)
            VALUES (%s, %s, %s, %s, %s)
        """, (supplier_id, supplier_name, contact, gst_no, location))
        conn.commit()
        return jsonify({"status": "success", "message": "Supplier added successfully"})
    except Exception as e:
        conn.rollback()
        print("Error adding supplier:", e)
        return jsonify({"status": "error", "message": "Error adding supplier"})
    finally:
        cursor.close()

@app.route("/get_next_site_id")
def get_next_site_id():
    cur = conn.cursor()
    # Extract numeric part after "ST"
    cur.execute("SELECT MAX(CAST(SUBSTRING(site_id, 3) AS INTEGER)) FROM sites")
    max_num = cur.fetchone()[0]
    cur.close()
    if max_num is None:
        next_id = "ST1"
    else:
        next_id = f"ST{max_num + 1}"
    return jsonify({"next_id": next_id})


@app.route("/add_site", methods=["POST"])
def add_site():
    data = request.get_json()
    site_id = data.get("site_id")
    site_name = data.get("site_name")
    location = data.get("location")
    cur = conn.cursor()
    cur.execute("INSERT INTO sites (site_id, site_name, location) VALUES (%s,%s,%s)",
                (site_id, site_name, location))
    conn.commit()
    return jsonify({"status":"success","message":"Site added successfully"})
# =========================================================
# TRANSACTIONS
# =========================================================
@app.route('/transaction')
def transaction_page():
    try:
        transactions = fetch_transactions()
        tools = fetch_tools()
        suppliers = fetch_suppliers()
        sites = fetch_sites()
        next_tr_id = generate_next_tr_id()
    except Exception as e:
        flash(f"Error fetching data: {str(e)}", "danger")
        transactions, tools, suppliers, sites = [], [], [], []
        next_tr_id = "TR1"
    return render_template(
        'transaction.html',
        transactions=transactions,
        tools=tools,
        suppliers=suppliers,
        sites=sites,
        next_tr_id=next_tr_id
    )

@app.route('/transactions/tool/<tool_id>')
def transactions_by_tool(tool_id):
    try:
        transactions = fetch_transactions_by_tool(tool_id)
        tools = fetch_tools()
        tool_info = next((t for t in tools if t['tool_id'] == tool_id), None)
    except Exception as e:
        flash(f"Error fetching transactions: {str(e)}", "danger")
        transactions = []
        tool_info = None
    return render_template('transactions_by_tool.html', transactions=transactions, tool=tool_info)

@app.route('/transaction/add', methods=['GET'])
def transaction_add_form():
    try:
        tools = fetch_tools() or []
        suppliers = fetch_suppliers() or []
        sites = fetch_sites() or []
        next_tr_id = generate_next_tr_id()
    except Exception as e:
        flash(f"Error fetching data: {str(e)}", "danger")
        tools, suppliers, sites = [], [], []
        next_tr_id = "TR1"
    return render_template('transaction_add.html',
                           tools=tools, suppliers=suppliers, sites=sites,
                           next_tr_id=next_tr_id)

@app.route('/transaction/add', methods=['POST'])
def transaction_add_submit():
    form_data = request.form.to_dict()
    form = {
        "tr_id": form_data.get("tr_id"),
        "tool_id": form_data.get("tool_id"),
        "product_name": form_data.get("product_name"),
        "make": form_data.get("make"),
        "model_no": form_data.get("model_no"),
        "size": form_data.get("size"),
        "supplier_id": form_data.get("supplier_id"),
        "supplier_name": form_data.get("supplier_name"),
        "contact": form_data.get("contact"),
        "gst_no": form_data.get("gst_no"),
        "location": form_data.get("supplier_location"),
        "site_id": form_data.get("site_id"),
        "site_name": form_data.get("site_name"),
        "site_location": form_data.get("site_location"),
        "po_no": form_data.get("po_no"),
        "po_date": form_data.get("po_date"),
        "rate_pu": form_data.get("rate_pu"),
    }
    try:
        added_tr_id, error = add_transaction_with_masters(form)
        if error:
            flash(f"Failed to add transaction: {error}", "danger")
        else:
            flash(f"Transaction {added_tr_id} added successfully!", "success")
    except Exception as e:
        flash(f"Failed to add transaction: {str(e)}", "danger")
    return redirect(url_for('transaction_page'))

# =========================================================
# AUTOCOMPLETE & SEARCH APIs
# =========================================================
def fuzzy_search_tools(query, tools, threshold=60):
    candidates = []
    for t in tools:
        search_str = f"{t['tool_id']} {t['product_name']} {t['make']} {t['model_no']} {t['size']}"
        score = fuzz.partial_ratio(query.lower(), search_str.lower())
        if score > threshold:
            candidates.append((score, t))
    candidates.sort(key=lambda x: x[0], reverse=True)
    return [c[1] for c in candidates[:10]]

# =========================================================
# TRACK RECORDS
# =========================================================
@app.route('/track_records')
def track_records_page():
    return render_template('track_records.html')

@app.route('/api/track_records', methods=['POST'])
def api_track_records():
    data = request.get_json()
    tool_ids = data.get("tool_ids", [])
    site_name = (data.get("site") or "").strip()

    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            
            # --- Optional site filter ---
            site_id = None
            if site_name:
                cur.execute("""
                    SELECT site_id 
                    FROM sites 
                    WHERE TRIM(LOWER(site_name)) = LOWER(TRIM(%s))
                """, (site_name,))
                row = cur.fetchone()
                if row:
                    site_id = row["site_id"]

            # --- Base query ---
            query = """
                SELECT 
                    t.tool_id, t.product_name, t.make, t.model_no, t.size,
                    s.site_name, sp.supplier_name,
                    r.rate_pu, tr.po_no, tr.po_date, tr.quantity
                FROM transactions tr
                JOIN tools t ON tr.tool_id = t.tool_id
                JOIN sites s ON tr.site_id = s.site_id
                JOIN suppliers sp ON tr.supplier_id = sp.supplier_id
                JOIN rate r ON tr.rate_id = r.rate_id
                WHERE 1=1
            """

            params = []
            if tool_ids:
                query += " AND t.tool_id = ANY(%s)"
                params.append(tool_ids)
            if site_id:
                query += " AND tr.site_id = %s"
                params.append(site_id)

            query += " ORDER BY tr.po_date DESC"

            cur.execute(query, tuple(params))
            rows = cur.fetchall()

    return jsonify(rows)


@app.route("/api/export_track_records_filtered", methods=["POST"])
def export_track_records_filtered():
    data = request.get_json()
    tool_ids = data.get("tool_ids", [])
    supplier_name = (data.get("supplier") or "").strip()
    site_name = (data.get("site") or "").strip()

    # ✅ Allow export if either tool(s) OR site is provided
    if not tool_ids and not site_name:
        return jsonify({"error": "Please select at least one tool or site."}), 400

    try:
        with get_connection() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:

                # --- Supplier filter ---
                supplier_id = None
                if supplier_name:
                    cur.execute("""
                        SELECT supplier_id 
                        FROM suppliers 
                        WHERE TRIM(LOWER(supplier_name)) = LOWER(TRIM(%s))
                    """, (supplier_name,))
                    row = cur.fetchone()
                    if row:
                        supplier_id = row["supplier_id"]
                    else:
                        return jsonify({"error": f"Supplier '{supplier_name}' not found"}), 404

                # --- Site filter ---
                site_id = None
                if site_name:
                    cur.execute("""
                        SELECT site_id 
                        FROM sites 
                        WHERE TRIM(LOWER(site_name)) = LOWER(TRIM(%s))
                    """, (site_name,))
                    row = cur.fetchone()
                    if row:
                        site_id = row["site_id"]
                    else:
                        return jsonify({"error": f"Site '{site_name}' not found"}), 404

                # --- Query building ---
                query = """
                    SELECT 
                        tr.tr_id AS "Transaction ID",
                        t.tool_id AS "Tool ID",
                        t.product_name AS "Product Name",
                        t.make AS "Make",
                        t.model_no AS "Model No",
                        t.size AS "Size",
                        sp.supplier_name AS "Supplier Name",
                        s.site_name AS "Site Name",
                        tr.po_no AS "PO No",
                        tr.po_date AS "PO Date",
                        tr.quantity AS "Quantity",
                        r.rate_pu AS "Rate"
                    FROM transactions tr
                    JOIN tools t ON tr.tool_id = t.tool_id
                    JOIN suppliers sp ON tr.supplier_id = sp.supplier_id
                    JOIN sites s ON tr.site_id = s.site_id
                    LEFT JOIN (
                        SELECT DISTINCT ON (tool_id, supplier_id, site_id) *
                        FROM rate
                        ORDER BY tool_id, supplier_id, site_id, rate_id DESC
                    ) r
                    ON r.tool_id = tr.tool_id 
                    AND r.supplier_id = tr.supplier_id 
                    AND r.site_id = tr.site_id
                    WHERE 1=1
                """

                params = []
                if tool_ids:
                    query += " AND tr.tool_id = ANY(%s)"
                    params.append(tool_ids)
                if supplier_id:
                    query += " AND tr.supplier_id = %s"
                    params.append(supplier_id)
                if site_id:
                    query += " AND tr.site_id = %s"
                    params.append(site_id)

                query += " ORDER BY tr.po_date DESC;"
                cur.execute(query, tuple(params))
                rows = cur.fetchall()

        # --- No data found ---
        if not rows:
            msg = "No transactions found"
            if supplier_name and site_name:
                msg += f" for Site '{site_name}' and Supplier '{supplier_name}'"
            elif supplier_name:
                msg += f" for Supplier '{supplier_name}'"
            elif site_name:
                msg += f" for Site '{site_name}'"
            return jsonify({"error": msg}), 404

        # --- Export to Excel ---
        df = pd.DataFrame(rows)
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="TrackRecords")
        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="TrackRecords.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        print("Error exporting filtered track records:", str(e))
        return jsonify({"error": str(e)}), 500



@app.route("/api/export_rates", methods=["POST"])
def export_rates():
    data = request.get_json()
    tool_ids = data.get("tool_ids", [])  # list of selected tool_ids

    if not tool_ids:
        return jsonify({"error": "No tools selected"}), 400

    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:

            # --- Fetch selected tools ---
            cur.execute("""
                SELECT tool_id, product_name, make, model_no, size
                FROM tools
                WHERE tool_id = ANY(%s)
            """, (tool_ids,))
            tools = pd.DataFrame(cur.fetchall())
            if tools.empty:
                return jsonify([])

            # Fill empty make/model_no/size
            for col in ["make", "model_no", "size"]:
                tools[col] = tools.get(col, "").fillna("")

            # --- Fetch all suppliers ---
            cur.execute("SELECT supplier_id, supplier_name FROM suppliers")
            suppliers = pd.DataFrame(cur.fetchall())

            # --- Fetch rates for selected tools ---
            cur.execute("""
                SELECT tool_id, supplier_id, COALESCE(rate_pu,0) AS rate_pu
                FROM rate
                WHERE tool_id = ANY(%s)
            """, (tool_ids,))
            rates = pd.DataFrame(cur.fetchall())

    # --- Create full tool × supplier table ---
    full = tools.assign(key=1).merge(suppliers.assign(key=1), on="key").drop("key", axis=1)
    full = full.merge(rates, on=["tool_id", "supplier_id"], how="left")
    full["rate_pu"] = full["rate_pu"].fillna(0)

    # --- Pivot table ---
    pivot = full.pivot_table(
        index=["tool_id", "product_name", "make", "model_no", "size"],
        columns="supplier_name",
        values="rate_pu",
        aggfunc="first"
    ).reset_index()
    pivot.columns.name = None
    pivot = pivot.rename_axis(None, axis=1)

    # --- Best Rate ---
    supplier_cols = [c for c in pivot.columns if c not in ["tool_id", "product_name", "make", "model_no", "size"]]
    pivot["Best Rate"] = pivot[supplier_cols].replace(0, pd.NA).min(axis=1) if supplier_cols else None

    # --- Export as Excel ---
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        pivot.to_excel(writer, index=False, sheet_name="Rates")
        workbook = writer.book
        worksheet = writer.sheets["Rates"]

        # Optional: format headers
        header_format = workbook.add_format({"bold": True, "bg_color": "#DCE6F1"})
        for col_num, value in enumerate(pivot.columns.values):
            worksheet.write(0, col_num, value, header_format)

    output.seek(0)

    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="tool_rates.xlsx"
    )


from flask import redirect, url_for, jsonify

@app.route("/create_po", methods=["POST"])
def create_po():
    data = request.get_json()

    po_no = data.get("po_no")
    po_date = data.get("po_date")
    supplier_name = data.get("supplier_name")
    amend_no = data.get('amend_no', None)
    site_name = data.get("site_name")
    requested_by = data.get("requested_by")  # optional
    tools = data.get("tools", [])

    if not po_no or not po_date or not supplier_name or not site_name:
        return jsonify({"error": "po_no, po_date, supplier_name and site_name are required"}), 400

    try:
        with get_connection() as conn:
            with conn.cursor() as cur:

                # --- Ensure supplier exists ---
                supplier_id = find_or_create_supplier(cur, supplier_name)

                # --- Ensure site exists ---
                site_id = find_or_create_site(cur, site_name)

                # --- Insert/update purchase_orders ---
                cur.execute("""
                    INSERT INTO purchase_orders (po_no, po_date, amend_no, supplier_id, site_id, requested_by)
                    VALUES (%s, %s, %s, %s, %s, %s)
                    ON CONFLICT (po_no) DO UPDATE 
                    SET po_date = EXCLUDED.po_date,
                        supplier_id = EXCLUDED.supplier_id,
                        site_id = EXCLUDED.site_id,
                        requested_by = EXCLUDED.requested_by
                    RETURNING po_no;
                """, (po_no, po_date, amend_no or "N/A", supplier_id, site_id, requested_by))

                created_po_no = cur.fetchone()[0]

                inserted_tools = []

                # --- Insert each tool ---
                for t in tools:
                    tool_name = t.get("product_name")
                    make = t.get("make")
                    model_no = t.get("model_no")
                    size = t.get("size")
                    qty = float(t.get("qty", 0))
                    rate = float(t.get("rate", 0))
                    total_amount = qty * rate

                    # --- Create/find tool_id ---
                    tool_id = find_or_create_tool(cur, tool_name, make, model_no, size)

                    # --- Insert into purchase_order_items ---
                    cur.execute("""
                        INSERT INTO purchase_order_items (po_no, tool_id, quantity, rate, total_amount)
                        VALUES (%s, %s, %s, %s, %s)
                    """, (created_po_no, tool_id, qty, rate, total_amount))

                    # --- Insert into transactions ---
                    tr_id = generate_transaction_id(cur)  # consistent variable
                    cur.execute("""
                        INSERT INTO transactions (tr_id, tool_id, supplier_id, site_id, po_no, po_date, quantity)
                        VALUES (%s, %s, %s, %s, %s, %s, %s)
                    """, (tr_id, tool_id, supplier_id, site_id, created_po_no, po_date, qty))

                    inserted_tools.append({
                        "product_name": tool_name,
                        "make": make,
                        "model_no": model_no,
                        "size": size,
                        "qty": qty,
                        "rate": rate,
                        "total_amount": total_amount
                    })

            # --- Commit once at the end ---
            conn.commit()

        # --- Prepare response ---
        preview_data = {
            "po_no": created_po_no,
            "po_date": po_date,
            "supplier": supplier_name,
            "site": site_name,
            "requested_by": requested_by,
            "tools": inserted_tools,
            "download_url": f"/download_po/{created_po_no}"
        }

        return jsonify({"message": "PO created successfully", "preview": preview_data})

    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route('/purchase_order', methods=['GET', 'POST'])
def purchase_order():
    if request.method == 'POST':
        data = request.get_json()
        po_no = data.get('po_no')
        po_date = data.get('po_date')
        quote_date = data.get('quote_date')
        amend_no = data.get("amend_no")
        if amend_no is None or amend_no == "":
            amend_no = None  # keep it NULL in DB

        supplier_name = data.get('supplier_name')
        site_name = data.get('site_name')
        requested_by = data.get('requested_by')
        tools_list = data.get('tools', [])

        if not po_no or not po_date or not supplier_name or not site_name:
            return jsonify({"status": "error", "message": "PO No, PO Date, Supplier, and Site are required"}), 400

        try:
            with get_connection() as conn:
                with conn.cursor() as cur:
                    # --- Get or create site and supplier IDs ---
                    site_id = find_or_create_site(cur, site_name)
                    supplier_id = find_or_create_supplier(cur, supplier_name)

                    # --- Insert/update purchase_orders ---
                    cur.execute("""
                        INSERT INTO purchase_orders (po_no, po_date, supplier_id, site_id, requested_by, amend_no)
                        VALUES (%s, %s, %s, %s, %s, %s)
                        ON CONFLICT (po_no) DO UPDATE
                        SET po_date = EXCLUDED.po_date,
                            supplier_id = EXCLUDED.supplier_id,
                            site_id = EXCLUDED.site_id,
                            requested_by = EXCLUDED.requested_by,
                            amend_no = EXCLUDED.amend_no
                        RETURNING po_no
                    """, (po_no, po_date, supplier_id, site_id, requested_by, amend_no))

                    row = cur.fetchone()
                    created_po_no = row[0] if row else po_no  # safe fetch

                    inserted_tools = []

                    # --- Process each tool ---
                    for tool in tools_list:
                        tool_name = tool.get("product_name")
                        make = tool.get("make")
                        model_no = tool.get("model_no")
                        size = tool.get("size")
                        qty = float(tool.get("qty", 0))
                        rate = float(tool.get("rate", 0))
                        total_amount = qty * rate

                        # --- Find or create tool ---
                        tool_id = find_or_create_tool(cur, tool_name, make, model_no, size)

                        # --- Insert/update rate table ---
                        rate_id = find_or_create_rate(cur, tool_id, supplier_id, site_id, rate)

                        # --- Insert into purchase_order_items ---
                        cur.execute("""
                            INSERT INTO purchase_order_items (po_no, tool_id, quantity, rate, total_amount)
                            VALUES (%s, %s, %s, %s, %s)
                        """, (created_po_no, tool_id, qty, rate, total_amount))

                        # --- Insert into transactions (FIXED placeholders) ---
                        tr_id = generate_transaction_id(cur)
                        cur.execute("""
                            INSERT INTO transactions (tr_id, tool_id, supplier_id, site_id, po_no, po_date, quantity)
                            VALUES (%s, %s, %s, %s, %s, %s, %s)
                        """, (tr_id, tool_id, supplier_id, site_id, created_po_no, po_date, qty))

                        inserted_tools.append({
                            "product_name": tool_name,
                            "make": make,
                            "model_no": model_no,
                            "size": size,
                            "qty": qty,
                            "rate": rate,
                            "total_amount": total_amount
                        })

                    # --- Commit once ---
                    conn.commit()

                return jsonify({
                    "status": "success",
                    "message": "Purchase Order created successfully!",
                    "po_no": created_po_no,
                    "tools": inserted_tools
                })

        except Exception as e:
            return jsonify({"status": "error", "message": str(e)}), 400

    # --- GET request: load dropdown data ---
    try:
        sites = [s["site_name"] for s in fetch_sites()]
        suppliers = [s["supplier_name"] for s in fetch_suppliers()]
        tools = fetch_tools()
    except Exception as e:
        flash(f"Error loading data: {str(e)}", "danger")
        sites, suppliers, tools = [], [], []

    return render_template(
        'purchase_order.html',
        sites=sites,
        suppliers=suppliers,
        tools=tools,
    )


# Sites
@app.route('/api/search_sites')
def search_sites():
    query = request.args.get("query", "")
    if not query:
        return jsonify([])

    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT DISTINCT site_name
                FROM sites
                WHERE LOWER(site_name) LIKE LOWER(%s)
                LIMIT 20
            """, (f"%{query}%",))
            rows = cur.fetchall()
    return jsonify(rows)

# Suppliers
@app.route('/api/search_suppliers')
def search_suppliers():
    query = request.args.get("query", "")
    if not query:
        return jsonify([])

    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT DISTINCT supplier_name
                FROM suppliers
                WHERE LOWER(supplier_name) LIKE LOWER(%s)
                LIMIT 20
            """, (f"%{query}%",))
            rows = cur.fetchall()
    return jsonify(rows)

# Tools
@app.route('/api/search_tools')
def search_tools():
    query = request.args.get("query", "")
    if not query:
        return jsonify([])

    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT tool_id, product_name, make, model_no, size
                FROM tools
                WHERE LOWER(product_name) LIKE LOWER(%s)
                   OR LOWER(make) LIKE LOWER(%s)
                   OR LOWER(model_no) LIKE LOWER(%s)
                   OR LOWER(size) LIKE LOWER(%s)
                   OR CAST(tool_id AS TEXT) LIKE %s
                LIMIT 20
            """, (f"%{query}%", f"%{query}%", f"%{query}%", f"%{query}%", f"%{query}%"))
            rows = cur.fetchall()
    return jsonify(rows)


# Safe Writer Helper
@app.route("/download_po", methods=["POST"])
def download_po():
    try:
        data = request.get_json()
        po_no = data.get("po_no")
        supplier_name = data.get("supplier")

        # === Load Excel Template ===
        template_path = os.path.join(BASE_DIR, "templates_excel", "PO_NCP_wadala.xlsx")
        wb = openpyxl.load_workbook(template_path)
        ws = wb.active

        # === Fill PO Header Data ===
        ws["H5"] = po_no
        ws["H6"] = data.get("po_date")
        ws["H7"] = "N/A"
        ws["H8"] = data.get("quote_date", "")
        ws["H9"] = "Email"
        ws["H10"] = data.get("requested_by")
        ws["H11"] = data.get("site")
        ws["A6"] = supplier_name

        # === Fetch supplier GST and contact ===
        with get_connection() as conn:
            with conn.cursor() as cur:
                cur.execute("""
                    SELECT gst_no, contact
                    FROM suppliers
                    WHERE supplier_name = %s
                """, (supplier_name,))
                supplier_data = cur.fetchone()
                gst_no = supplier_data[0] if supplier_data else ""
                contact = supplier_data[1] if supplier_data else ""

        ws["B8"] = gst_no
        ws["B9"] = contact

        # === Safe write helper ===
        def safe_write(ws, row, col, value):
            cell_ref = openpyxl.utils.get_column_letter(col) + str(row)
            for merged_range in ws.merged_cells.ranges:
                if cell_ref in merged_range:
                    return
            ws.cell(row=row, column=col, value=value)

        # === DB Helpers ===
        def get_tools(tool_id):
            with get_connection() as conn:
                with conn.cursor() as cur:
                    cur.execute("""
                        SELECT product_name, make, model_no, size
                        FROM tools
                        WHERE tool_id = %s
                    """, (tool_id,))
                    r = cur.fetchone()
                    if r:
                        return {"description": r[0], "make": r[1], "model_no": r[2], "size": r[3]}
                    return {"description": "N/A", "make": "", "model_no": "", "size": ""}

        def get_po_items(po_no):
            with get_connection() as conn:
                with conn.cursor() as cur:
                    cur.execute("""
                        SELECT tool_id, quantity, rate, total_amount
                        FROM purchase_order_items
                        WHERE po_no = %s
                    """, (po_no,))
                    return [
                        {"tool_id": r[0], "qty": r[1], "rate": r[2], "total_amount": r[3]}
                        for r in cur.fetchall()
                    ]

        # === Fill items ===
        items = get_po_items(po_no)
        item_start_row = 15
        max_rows_reserved = 100  

        for idx in range(max_rows_reserved):
            row_idx = item_start_row + idx
            if idx < len(items):
                item = items[idx]
                tool = get_tools(item["tool_id"])
                safe_write(ws, row_idx, 1, idx + 1)
                safe_write(ws, row_idx, 2, tool["description"])
                safe_write(ws, row_idx, 3, tool["make"])
                safe_write(ws, row_idx, 4, tool["model_no"])
                safe_write(ws, row_idx, 5, tool["size"])
                safe_write(ws, row_idx, 6, item["qty"])
                safe_write(ws, row_idx, 7, item["rate"])
                safe_write(ws, row_idx, 8, item["total_amount"])
            else:
                for col in range(1, 9):
                    safe_write(ws, row_idx, col, None)

        # === Save workbook to in-memory file ===
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        # === Send file directly to user with proper filename ===
        return send_file(
            output,
            as_attachment=True,
            download_name=f"PO_{po_no}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

from datetime import date

@app.route("/delivery_challan")
def delivery_challan():
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT po_no FROM purchase_orders ORDER BY po_no;")
    po_list = [row[0] for row in cur.fetchall()]
    cur.close()
    conn.close()

    today = date.today().strftime("%Y-%m-%d")  # format YYYY-MM-DD
    return render_template("delivery_challan.html", po_list=po_list, today=today)

# === Fetch PO list for dropdown ===
@app.route("/get_pos")
def get_pos():
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT po_no FROM purchase_orders ORDER BY po_no;")
    pos = [{"po_no": r[0]} for r in cur.fetchall()]
    cur.close()
    conn.close()
    return jsonify(pos)

# === Fetch PO details when selected ===
@app.route("/get_po_details/<po_no>")
def get_po_details(po_no):
    conn = get_connection()
    cur = conn.cursor()

    # Supplier + Site names
    cur.execute("""
        SELECT s.supplier_name, st.site_name
        FROM purchase_orders p
        JOIN suppliers s ON p.supplier_id = s.supplier_id
        JOIN sites st ON p.site_id = st.site_id
        WHERE p.po_no = %s
    """, (po_no,))
    order = cur.fetchone()

    # Tools list from purchase_order_items + tools_master
    cur.execute("""
        SELECT t.tool_id, t.product_name, t.make, t.model_no, t.size, i.quantity
        FROM purchase_order_items i
        JOIN tools t ON i.tool_id = t.tool_id
        WHERE i.po_no = %s
    """, (po_no,))
    items = cur.fetchall()

    cur.close()
    conn.close()

    return jsonify({
        "supplier": order[0],
        "site": order[1],
        "tools": [
            {"tool_id": r[0], "product_name": r[1], "make": r[2], "model_no": r[3], "size": r[4], "qty": r[5]}
            for r in items
        ]
    })

@app.route("/api/get_sites")
def get_sites():
    cur = conn.cursor()
    cur.execute("SELECT site_id, site_name FROM sites ORDER BY site_name")
    rows = cur.fetchall()
    cur.close()

    sites = [{"site_id": r[0], "site_name": r[1]} for r in rows]
    return jsonify(sites)

@app.route("/create_challan", methods=["POST"])
def create_challan():
    data = request.get_json()

    dc_no = data.get("challan_no")
    site_name = data.get("site")
    dc_date = data.get("date")
    items = data.get("items", [])
    remark = data.get("remarks")  # One remark for all items

    if not dc_no:
        return jsonify({"error": "challan_no is required"}), 400

    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            # 🔹 Map site name → site_id
            cur.execute("SELECT site_id FROM sites WHERE site_name = %s", (site_name,))
            site_row = cur.fetchone()
            if not site_row:
                return jsonify({"error": f"Site '{site_name}' not found"}), 400
            site_id = site_row["site_id"]

            # ✅ Insert challan header (removed po_no & supplier_id)
            cur.execute("""
                INSERT INTO delivery_challan (dc_no, site_id, dc_date, created_at)
                VALUES (%s, %s, %s, NOW())
                RETURNING dc_id
            """, (dc_no, site_id, dc_date))
            dc_id = cur.fetchone()["dc_id"]

            # ✅ Insert items (create tool if not exists, then insert challan item)
            for item in items:
                tool_name = item.get("tool_name")
                make = item.get("make")
                model = item.get("model_no")
                size = item.get("size")
                qty = item.get("qty")

                # 1. Check if tool exists
                cur.execute("""
                    SELECT tool_id FROM tools
                    WHERE LOWER(product_name) = LOWER(%s)
                      AND LOWER(make) = LOWER(%s)
                      AND LOWER(model_no) = LOWER(%s)
                      AND LOWER(size) = LOWER(%s)
                """, (tool_name, make, model, size))
                tool_row = cur.fetchone()

                if tool_row:
                    tool_id = tool_row["tool_id"]
                else:
                    # 2. Generate next tool_id
                    cur.execute("SELECT COALESCE(MAX(CAST(SUBSTRING(tool_id, 3) AS INTEGER)), 0) + 1 AS next_id FROM tools")
                    next_id = cur.fetchone()["next_id"]
                    new_tool_id = f"TL{next_id}"

                    # 3. Insert into tools
                    cur.execute("""
                        INSERT INTO tools (tool_id, product_name, make, model_no, size)
                        VALUES (%s, %s, %s, %s, %s)
                        RETURNING tool_id
                    """, (new_tool_id, tool_name, make, model, size))
                    tool_id = cur.fetchone()["tool_id"]

                # 4. Insert challan item with remark
                cur.execute("""
                    INSERT INTO delivery_challan_items (dc_id, tool_id, qty, remark)
                    VALUES (%s, %s, %s, %s)
                """, (dc_id, tool_id, qty, remark))

        conn.commit()

    return jsonify({
        "status": "success",
        "message": "Challan created successfully"
    })



@app.route("/download_challan", methods=["POST"])
def download_challan():
    try:
        data = request.get_json()
        dc_no = data.get("dc_no")
        if not dc_no:
            return jsonify({"error": "dc_no is required"}), 400

        with get_connection() as conn:
            with conn.cursor() as cur:
                # Get header info: site_name and location from sites
                cur.execute("""
                    SELECT dc.dc_id, dc.dc_no, dc.dc_date, s.site_name, s.location
                    FROM delivery_challan dc
                    JOIN sites s ON dc.site_id = s.site_id
                    WHERE dc.dc_no = %s
                """, (dc_no,))
                header = cur.fetchone()
                if not header:
                    return jsonify({"error": "Challan not found"}), 404

                dc_id, dc_no, dc_date, site_name, site_location = header

                # Get items: tool details + qty + remark
                cur.execute("""
                    SELECT t.product_name, t.make, t.model_no, t.size, dci.qty, dci.remark
                    FROM delivery_challan_items dci
                    JOIN tools t ON dci.tool_id = t.tool_id
                    WHERE dci.dc_id = %s
                """, (dc_id,))
                items = cur.fetchall()

        # Load Excel template
        template_path = os.path.join(BASE_DIR, "templates_excel", "delivery_chalLan.xlsx")
        wb = openpyxl.load_workbook(template_path)
        ws = wb.active

        # Fill header (top-left of merged cells)
        ws["B9"] = site_name         # Site Name
        ws["B10"] = site_location    # Site Location
        ws["G11"] = dc_no            # DC Number
        ws["G13"] = dc_date.strftime("%Y-%m-%d")  # DC Date

        # Fill items starting at row 21
        start_row = 21
        for idx, (tool_name, make, model_no, size, qty, remark) in enumerate(items):
            row = start_row + idx
            ws[f"A{row}"] = idx + 1
            ws[f"B{row}"] = tool_name
            ws[f"C{row}"] = make
            ws[f"D{row}"] = model_no
            ws[f"E{row}"] = size
            ws[f"F{row}"] = qty
            ws[f"G{row}"] = remark

        # Send Excel file
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name=f"Delivery_Challan_{dc_no}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        return jsonify({"error": str(e)}), 500



    
# =========================================================
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
