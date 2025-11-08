from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, render_template_string, send_file, Response
import openpyxl
import os
import pdfkit
import pandas as pd
import tempfile
import subprocess
import win32com.client 
from db import (
    fetch_sites, fetch_suppliers, fetch_tools, fetch_rate,
    fetch_transactions, fetch_transactions_by_tool,
    count_transactions, count_tools, count_sites, count_suppliers,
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

app = Flask(__name__)
app.secret_key = 'your_secret_key'  # for flash messages

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, "templates_excel", "PO_NCP_wadala.xlsx")


# =========================================================
# DASHBOARD
# =========================================================
@app.route('/')
def home():
    try:
        total_tools = count_tools()
        total_suppliers = count_suppliers()
        total_sites = count_sites()
        total_transactions = count_transactions()
        recent_transactions = fetch_transactions(limit=10)
    except Exception as e:
        flash(f"Error loading home: {str(e)}", "danger")
        total_tools = total_suppliers = total_sites = total_transactions = 0
        recent_transactions = []

    summary = {
        'total_tools': total_tools,
        'total_suppliers': total_suppliers,
        'total_sites': total_sites,
        'total_transactions': total_transactions
    }
    return render_template('index.html', summary=summary, recent_transactions=recent_transactions)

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

@app.route('/rate')
def rate_page():
    try:
        rates = fetch_rate()
    except Exception as e:
        flash(f"Error loading rates: {str(e)}", "danger")
        rates = []
    return render_template('rate.html', rates=rates)

@app.route("/rate_comparison")
def rate_comparison():
    return render_template("rate_comparison.html")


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
    if not tool_ids:
        return jsonify([])

    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT 
                    t.tool_id, t.product_name, t.make, t.model_no, t.size,
                    s.site_name, sp.supplier_name,
                    r.rate_pu, tr.po_no, tr.po_date
                FROM transactions tr
                JOIN tools t ON tr.tool_id = t.tool_id
                JOIN sites s ON tr.site_id = s.site_id
                JOIN suppliers sp ON tr.supplier_id = sp.supplier_id
                JOIN rate r ON tr.rate_id = r.rate_id
                WHERE t.tool_id = ANY(%s)
                ORDER BY tr.po_date DESC
            """, (tool_ids,))
            rows = cur.fetchall()
    return jsonify(rows)

@app.route("/api/export_track_records_filtered", methods=["POST"])
def export_track_records_filtered():
    data = request.get_json()
    tool_ids = data.get("tool_ids", [])
    supplier_name = (data.get("supplier") or "").strip()
    site_name = (data.get("site") or "").strip()

    if not tool_ids:
        return jsonify({"error": "No tools selected"}), 400

    try:
        with get_connection() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:

                # --- Supplier check ---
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

                site_id = None
                if site_name:
                    cur.execute("SELECT site_id FROM sites WHERE site_name=%s", (site_name,))
                    row = cur.fetchone()
                    if row:
                        site_id = row["site_id"]
                    else:
                        return jsonify({"error": f"Site '{site_name}' not found"}), 404

                query = """
                    SELECT 
                        t.tr_id AS "Transaction ID",
                        t.tool_id AS "Tool ID",
                        tols.product_name AS "Product Name",
                        tols.make AS "Make",
                        tols.model_no AS "Model No",
                        tols.size AS "Size",
                        sup.supplier_name AS "Supplier Name",
                        sit.site_name AS "Site Name",
                        t.po_no AS "PO No",
                        t.po_date AS "PO Date",
                        r.rate_pu AS "Rate"
                    FROM transactions t
                    JOIN tools tols ON t.tool_id = tols.tool_id
                    JOIN suppliers sup ON t.supplier_id = sup.supplier_id
                    JOIN sites sit ON t.site_id = sit.site_id
                    LEFT JOIN (
                        SELECT DISTINCT ON (tool_id, supplier_id, site_id) *
                        FROM rate
                        ORDER BY tool_id, supplier_id, site_id, rate_id DESC
                    ) r
                    ON r.tool_id = t.tool_id 
                    AND r.supplier_id = t.supplier_id 
                    AND r.site_id = t.site_id
                    WHERE t.tool_id = ANY(%s)
                """
                params = [tool_ids]
                if supplier_id:
                    query += " AND t.supplier_id=%s"
                    params.append(supplier_id)
                if site_id:
                    query += " AND t.site_id=%s"
                    params.append(site_id)
                query += " ORDER BY t.po_date DESC;"
                cur.execute(query, tuple(params))
                rows = cur.fetchall()

        if not rows:
            msg = "No transactions found"
            if supplier_name and site_name:
                msg += f" for Site '{site_name}' and Supplier '{supplier_name}'"
            elif supplier_name:
                msg += f" for Supplier '{supplier_name}'"
            elif site_name:
                msg += f" for Site '{site_name}'"
            return jsonify({"error": msg}), 404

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

    # --- Only keep tools that have rates from all suppliers ---
    # Count suppliers per tool
    supplier_count_per_tool = rates.groupby("tool_id")["supplier_id"].nunique()
    required_suppliers = len(suppliers) if supplier_id is None else 1
    valid_tools = supplier_count_per_tool[supplier_count_per_tool == required_suppliers].index.tolist()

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
                """, (po_no, po_date, data.get("amend_no", "N/A"), supplier_id, site_id, requested_by))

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
                    transaction_id = generate_transaction_id(cur)  # Make sure this returns unique TR IDs
                    cur.execute("""
                        INSERT INTO transactions (tr_id, tool_id, supplier_id, site_id, po_no, po_date)
                        VALUES (%s, %s, %s, %s, %s, %s, %s)
                    """, (tr_id, tool_id, supplier_id, site_id, created_po_no, po_date))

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
                        transaction_id = generate_transaction_id(cur)
                        cur.execute("""
                            INSERT INTO transactions (tr_id, tool_id, supplier_id, site_id, po_no, po_date)
                            VALUES (%s, %s, %s, %s, %s, %s)
                        """, (transaction_id, tool_id, supplier_id, site_id, created_po_no, po_date))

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

@app.route("/create_challan", methods=["POST"])
def create_challan():
    data = request.get_json()

    dc_no = data.get("dc_no")
    po_no = data.get("po_no")
    site_id = data.get("site_id")
    supplier_id = data.get("supplier_id")
    dc_date = data.get("dc_date")
    items = data.get("items", [])   # List of tools with qty + remark

    # ✅ Ensure dc_no is always provided
    if not dc_no:
        return jsonify({"error": "dc_no is required"}), 400

    with get_connection() as conn:
        with conn.cursor() as cur:

            # Insert into delivery_challan (header)
            cur.execute("""
                INSERT INTO delivery_challan (dc_no, po_no, site_id, supplier_id, dc_date, created_at)
                VALUES (%s, %s, %s, %s, %s, NOW())
                RETURNING dc_id
            """, (dc_no, po_no, site_id, supplier_id, dc_date))

            dc_id = cur.fetchone()[0]  # get the new challan id

            # Insert each item
            for item in items:
                tool_id = item.get("tool_id")
                qty = item.get("qty")
                remark = item.get("remark")

                cur.execute("""
                    INSERT INTO delivery_challan_items (dc_id, tool_id, qty, remark)
                    VALUES (%s, %s, %s, %s)
                """, (dc_id, tool_id, qty, remark))

        conn.commit()

    return jsonify({
        "message": "Challan created successfully",
        "dc_id": dc_id,
        "dc_no": dc_no
    })


    
# =========================================================
if __name__ == '__main__':
    app.run(debug=True)
