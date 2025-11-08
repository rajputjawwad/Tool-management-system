import psycopg2
from psycopg2.extras import RealDictCursor
from config import DB_CONFIG

def get_connection():
    return psycopg2.connect(**DB_CONFIG)

# ----------- COUNT FUNCTIONS -----------
def count_sites():
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT COUNT(*) FROM sites")
            return cur.fetchone()[0]

def count_suppliers():
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT COUNT(*) FROM suppliers")
            return cur.fetchone()[0]

def count_tools():
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT COUNT(*) FROM tools")
            return cur.fetchone()[0]

def count_transactions():
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT COUNT(*) FROM transactions")
            return cur.fetchone()[0]

# ----------- FETCH MASTER DATA -----------
def fetch_sites():
    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT site_id, site_name, location
                FROM sites
                ORDER BY CAST(SUBSTRING(site_id FROM 3) AS INTEGER)
            """)
            return cur.fetchall()

def fetch_suppliers():
    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT supplier_id, supplier_name, contact, gst_no, location
                FROM suppliers
                ORDER BY supplier_id
            """)
            return cur.fetchall()

def fetch_tools(search=None):
    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            if search:
                cur.execute("""
                    SELECT tool_id, product_name, make, model_no, size
                    FROM tools
                    WHERE LOWER(product_name) LIKE LOWER(%s)
                    ORDER BY CAST(SUBSTRING(tool_id FROM 3) AS INTEGER)
                """, (f"%{search}%",))
            else:
                cur.execute("""
                    SELECT tool_id, product_name, make, model_no, size
                    FROM tools
                    ORDER BY CAST(SUBSTRING(tool_id FROM 3) AS INTEGER)
                """)
            return cur.fetchall()


def fetch_rate():
    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT rate_id, tool_id, supplier_id, site_id, rate_pu
                FROM rate
                ORDER BY CAST(SUBSTRING(rate_id FROM 3) AS INTEGER)
            """)
            return cur.fetchall()

# For autocomplete only
def fetch_suppliers_list():
    """Return a simple list of supplier names for autocomplete"""
    suppliers = fetch_suppliers()  # returns list of dicts
    return [s['supplier_name'] for s in suppliers]

def fetch_sites_list():
    """Return a simple list of site names for autocomplete"""
    sites = fetch_sites()
    return [s['site_name'] for s in sites]

def fetch_tools_list():
    """Return a simple list of tool names for autocomplete"""
    tools = fetch_tools()
    return [t['product_name'] for t in tools]


# ----------- FETCH TRANSACTIONS -----------
def fetch_transactions(limit=None):
    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            query = """
                SELECT 
                    t.tr_id,
                    t.tool_id,
                    t.supplier_id,
                    t.site_id,
                    t.po_no,
                    t.po_date,
                    r.rate_pu
                FROM transactions t
                LEFT JOIN (
                    SELECT DISTINCT ON (tool_id, supplier_id, site_id) *
                    FROM rate
                    ORDER BY tool_id, supplier_id, site_id, rate_id DESC
                ) r ON r.tool_id = t.tool_id AND r.supplier_id = t.supplier_id AND r.site_id = t.site_id
                WHERE t.tr_id IS NOT NULL AND t.tr_id <> ''
                ORDER BY CAST(SUBSTRING(t.tr_id FROM 3) AS INTEGER) DESC
            """
            if limit:
                query += f" LIMIT {limit}"
            cur.execute(query)
            return cur.fetchall()

def fetch_transactions_by_tool(tool_id):
    with get_connection() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""
                SELECT 
                    t.tr_id,
                    tols.product_name,
                    tols.make,
                    tols.model_no,
                    tols.size,
                    sup.supplier_name,
                    sit.site_name,
                    t.po_no,
                    t.po_date,
                    r.rate_pu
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
                WHERE t.tool_id = %s
                ORDER BY t.po_date DESC
            """, (tool_id,))
            return cur.fetchall()

# ----------- ID GENERATORS -----------
def generate_rate_id():
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT rate_id 
                FROM rate 
                ORDER BY CAST(SUBSTRING(rate_id FROM 3) AS INTEGER) DESC 
                LIMIT 1
            """)
            last_id = cur.fetchone()
            if last_id and last_id[0]:
                last_num = int(last_id[0][2:])
                return f"RT{last_num + 1}"
            else:
                return "RT1"

def get_last_tr_id():
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT tr_id FROM transactions
                WHERE tr_id ~ '^TR[0-9]+$'
                ORDER BY CAST(SUBSTRING(tr_id FROM 3) AS INTEGER) DESC
                LIMIT 1
            """)
            row = cur.fetchone()
            return row[0] if row else None

def generate_next_tr_id():
    last_id = get_last_tr_id()
    next_num = int(last_id[2:]) + 1 if last_id and last_id.upper().startswith('TR') else 1
    return f"TR{next_num}"

# ----------- INSERT TRANSACTION (handles new masters) -----------
def add_transaction_with_masters(form):
    try:
        with get_connection() as conn:
            with conn.cursor() as cur:
                # TOOL
                if not form.get("tool_id"):
                    cur.execute("SELECT tool_id FROM tools ORDER BY CAST(SUBSTRING(tool_id FROM 3) AS INTEGER) DESC LIMIT 1")
                    last_tool = cur.fetchone()
                    new_tool_id = f"TL{(int(last_tool[0][2:]) + 1) if last_tool else 1}"
                    cur.execute("""
                        INSERT INTO tools (tool_id, product_name, make, model_no, size)
                        VALUES (%s, %s, %s, %s, %s)
                    """, (new_tool_id, form["product_name"], form["make"], form["model_no"], form["size"]))
                    form["tool_id"] = new_tool_id

                # SUPPLIER
                if not form.get("supplier_id"):
                    cur.execute("SELECT supplier_id FROM suppliers ORDER BY CAST(SUBSTRING(supplier_id FROM 3) AS INTEGER) DESC LIMIT 1")
                    last_sup = cur.fetchone()
                    new_supplier_id = f"SL{(int(last_sup[0][2:]) + 1) if last_sup else 1}"
                    cur.execute("""
                        INSERT INTO suppliers (supplier_id, supplier_name, contact, gst_no, location)
                        VALUES (%s, %s, %s, %s, %s)
                    """, (new_supplier_id, form["supplier_name"], form["contact"], form["gst_no"], form["location"]))
                    form["supplier_id"] = new_supplier_id

                # SITE
                if not form.get("site_id"):
                    cur.execute("SELECT site_id FROM sites ORDER BY CAST(SUBSTRING(site_id FROM 3) AS INTEGER) DESC LIMIT 1")
                    last_site = cur.fetchone()
                    new_site_id = f"ST{(int(last_site[0][2:]) + 1) if last_site else 1}"
                    cur.execute("""
                        INSERT INTO sites (site_id, site_name, location)
                        VALUES (%s, %s, %s)
                    """, (new_site_id, form["site_name"], form["site_location"]))
                    form["site_id"] = new_site_id

                # TRANSACTION
                cur.execute("""
                    INSERT INTO transactions (tr_id, tool_id, supplier_id, site_id, po_no, po_date)
                    VALUES (%s, %s, %s, %s, %s, %s)
                """, (
                    form["tr_id"],
                    form["tool_id"],
                    form["supplier_id"],
                    form["site_id"],
                    form["po_no"],
                    form["po_date"]
                ))

                # RATE
                rate_id = generate_rate_id()
                rate_pu = form.get("rate_pu")
                if rate_pu is None or rate_pu == '':
                    raise ValueError("Rate per unit (rate_pu) is required")
                cur.execute("""
                    INSERT INTO rate (rate_id, tool_id, supplier_id, site_id, rate_pu)
                    VALUES (%s, %s, %s, %s, %s)
                """, (rate_id, form["tool_id"], form["supplier_id"], form["site_id"], rate_pu))

            conn.commit()
        return form["tr_id"], None
    except Exception as e:
        return None, f"Error adding transaction or rate: {str(e)}"

# ----------- LOOKUP HELPERS -----------
def find_tool_id_by_details(product_name, make, model_no, size):
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT tool_id FROM tools
                WHERE product_name = %s AND make = %s AND model_no = %s AND size = %s
                LIMIT 1
            """, (product_name, make, model_no, size))
            row = cur.fetchone()
            return row[0] if row else None

def find_supplier_id_by_name(supplier_name):
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT supplier_id FROM suppliers
                WHERE supplier_name = %s
                LIMIT 1
            """, (supplier_name,))
            row = cur.fetchone()
            return row[0] if row else None

def find_site_id_by_name(site_name):
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT site_id FROM sites
                WHERE site_name = %s
                LIMIT 1
            """, (site_name,))
            row = cur.fetchone()
            return row[0] if row else None

# -------------------------------
# TOOL MASTER
# -------------------------------
def find_or_create_tool(cur, product_name, make, model_no, size):
    # Check if tool already exists
    cur.execute("""
        SELECT tool_id FROM tools 
        WHERE product_name = %s 
          AND COALESCE(make,'') = COALESCE(%s,'') 
          AND COALESCE(model_no,'') = COALESCE(%s,'') 
          AND COALESCE(size,'') = COALESCE(%s,'')
    """, (product_name, make, model_no, size))
    row = cur.fetchone()

    if row and len(row) > 0 and row[0]:
        return row[0]  # existing tool_id

    # Generate new tool_id
    cur.execute("""
        SELECT tool_id 
        FROM tools 
        ORDER BY CAST(SUBSTRING(tool_id FROM 3) AS INTEGER) DESC 
        LIMIT 1
    """)
    last_tool = cur.fetchone()

    if last_tool and len(last_tool) > 0 and last_tool[0]:
        new_id_num = int(last_tool[0][2:]) + 1
    else:
        new_id_num = 1

    new_tool_id = f"TL{new_id_num}"

    cur.execute("""
        INSERT INTO tools (tool_id, product_name, make, model_no, size)
        VALUES (%s, %s, %s, %s, %s)
    """, (new_tool_id, product_name, make, model_no, size))

    return new_tool_id


# -------------------------------
# SUPPLIER MASTER
# -------------------------------
def find_or_create_supplier(cur, supplier_name):
    # Check if supplier already exists
    cur.execute("SELECT supplier_id FROM suppliers WHERE supplier_name = %s", (supplier_name,))
    row = cur.fetchone()

    if row and row[0]:
        return row[0]

    # Generate new supplier_id
    cur.execute("""
        SELECT supplier_id
        FROM suppliers
        WHERE supplier_id ~ '^SUP[0-9]+$'
        ORDER BY CAST(SUBSTRING(supplier_id FROM 4) AS INTEGER) DESC
        LIMIT 1
    """)
    last_supplier = cur.fetchone()

    if last_supplier and last_supplier[0]:
        # slice from index 3 because 'SUP' is 3 characters
        new_id_num = int(last_supplier[0][3:]) + 1
    else:
        new_id_num = 1

    new_supplier_id = f"SUP{new_id_num}"

    cur.execute("""
        INSERT INTO suppliers (supplier_id, supplier_name)
        VALUES (%s, %s)
    """, (new_supplier_id, supplier_name))

    return new_supplier_id



# -------------------------------
# SITE MASTER
# -------------------------------
def find_or_create_site(cur, site_name):
    cur.execute("SELECT site_id FROM sites WHERE site_name = %s", (site_name,))
    row = cur.fetchone()
    if row and row[0]:
        return row[0]

    cur.execute("""
        SELECT site_id
        FROM sites
        WHERE site_id ~ '^ST[0-9]+$'
        ORDER BY CAST(SUBSTRING(site_id FROM 3) AS INTEGER) DESC
        LIMIT 1
    """)
    last_site = cur.fetchone()

    if last_site and last_site[0]:
        # 'ST' = 2 chars → slice from index 2
        new_id_num = int(last_site[0][2:]) + 1
    else:
        new_id_num = 1

    new_site_id = f"ST{new_id_num}"

    cur.execute("""
        INSERT INTO sites (site_id, site_name)
        VALUES (%s, %s)
    """, (new_site_id, site_name))

    return new_site_id


# -------------------------------
# RATE MASTER
# -------------------------------
def find_or_create_rate(cur, tool_id, supplier_id, site_id, rate):
    cur.execute("""
        SELECT rate_id FROM rate 
        WHERE tool_id = %s AND supplier_id = %s AND site_id = %s
    """, (tool_id, supplier_id, site_id))
    row = cur.fetchone()

    if row and len(row) > 0 and row[0]:
        rate_id = row[0]
        cur.execute("UPDATE rate SET rate_pu = %s WHERE rate_id = %s", (rate, rate_id))
        return rate_id

    # Generate new rate_id
    cur.execute("""
        SELECT rate_id 
        FROM rate 
        ORDER BY CAST(SUBSTRING(rate_id FROM 3) AS INTEGER) DESC 
        LIMIT 1
    """)
    last_rate = cur.fetchone()

    if last_rate and len(last_rate) > 0 and last_rate[0]:
        new_id_num = int(last_rate[0][2:]) + 1
    else:
        new_id_num = 1

    new_rate_id = f"RA{new_id_num}"

    cur.execute("""
        INSERT INTO rate (rate_id, tool_id, supplier_id, site_id, rate_pu) 
        VALUES (%s, %s, %s, %s, %s)
    """, (new_rate_id, tool_id, supplier_id, site_id, rate))

    return new_rate_id


# -------------------------------
# TRANSACTION MASTER
# -------------------------------
def generate_transaction_id(cur):
    """
    Generates a new unique transaction ID in the format TR<number>.
    Example: TR1, TR2, TR3...
    """
    # Get the current maximum numeric part of existing TR IDs
    cur.execute("SELECT MAX(CAST(SUBSTRING(tr_id FROM 3) AS INTEGER)) FROM transactions;")
    max_tr = cur.fetchone()[0]

    if max_tr is None:
        next_tr_num = 1
    else:
        next_tr_num = max_tr + 1

    return f"TR{next_tr_num}"

def get_supplier_details(supplier_name):
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT gst_no, contact
                FROM suppliers
                WHERE supplier_name = %s
            """, (supplier_name,))
            result = cur.fetchone()
            if result:
                return {"gst_no": result[0], "contact": result[1]}
            else:
                return {"gst_no": "N/A", "contact": "N/A"}
