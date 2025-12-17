"""
ShipRealm - Shipment Document Management System v12
Flask Backend with MySQL Database
- Packing List (xlsx) with SKU extraction
- SKU search functionality with autocomplete
- SKU Analytics dashboard with line graph
- Mobile optimized
- UPS/LTL shipment types (UPS = no BOL required)
"""

from flask import Flask, request, jsonify, send_from_directory, send_file
from flask_cors import CORS
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
import jwt
import datetime
import os
import uuid
from functools import wraps
import MySQLdb
import openpyxl
from io import BytesIO

app = Flask(__name__, static_folder='static')
CORS(app)

# Configuration
app.config['SECRET_KEY'] = 'your-secret-key-change-in-production-2024'
app.config['UPLOAD_FOLDER'] = '/home/akshayusring/uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

# MySQL Configuration
DB_CONFIG = {
    'host': 'akshayusring.mysql.pythonanywhere-services.com',
    'user': 'akshayusring',
    'passwd': 'Akshay123@#$',
    'db': 'akshayusring$default'
}

ALLOWED_EXTENSIONS = {'pdf', 'png', 'jpg', 'jpeg', 'gif', 'tiff'}
ALLOWED_EXTENSIONS_PACKING = {'xlsx', 'xls'}

# Ensure upload directory exists
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

def get_db():
    """Get database connection"""
    return MySQLdb.connect(**DB_CONFIG)

def init_db():
    """Initialize database tables"""
    conn = get_db()
    cursor = conn.cursor()
    
    # Create users table
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INT AUTO_INCREMENT PRIMARY KEY,
            username VARCHAR(100) UNIQUE NOT NULL,
            password VARCHAR(255) NOT NULL,
            name VARCHAR(200),
            email VARCHAR(200),
            role VARCHAR(50) DEFAULT 'user',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    
    # Create shipments table
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS shipments (
            id INT AUTO_INCREMENT PRIMARY KEY,
            shipment_id VARCHAR(100) UNIQUE NOT NULL,
            fba_id VARCHAR(100),
            shipment_date VARCHAR(20),
            notes TEXT,
            created_by VARCHAR(100),
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    
    # Add shipment_date column if it doesn't exist (for existing tables)
    try:
        cursor.execute("ALTER TABLE shipments ADD COLUMN shipment_date VARCHAR(20)")
    except:
        pass  # Column already exists
    
    # Add shipment_type column if it doesn't exist (UPS or LTL)
    try:
        cursor.execute("ALTER TABLE shipments ADD COLUMN shipment_type VARCHAR(10) DEFAULT 'LTL'")
    except:
        pass  # Column already exists
    
    # Create documents table
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS documents (
            id INT AUTO_INCREMENT PRIMARY KEY,
            doc_id VARCHAR(100) UNIQUE NOT NULL,
            shipment_id VARCHAR(100) NOT NULL,
            doc_type VARCHAR(50) NOT NULL,
            filename VARCHAR(255) NOT NULL,
            original_name VARCHAR(255),
            uploaded_by VARCHAR(100),
            uploaded_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (shipment_id) REFERENCES shipments(shipment_id) ON DELETE CASCADE
        )
    ''')
    
    # Create SKUs table (NEW)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS skus (
            id INT AUTO_INCREMENT PRIMARY KEY,
            shipment_id VARCHAR(100) NOT NULL,
            sku VARCHAR(100) NOT NULL,
            units_shipped INT DEFAULT 0,
            title TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (shipment_id) REFERENCES shipments(shipment_id) ON DELETE CASCADE,
            UNIQUE KEY unique_shipment_sku (shipment_id, sku)
        )
    ''')
    
    # Remove old admin user if exists
    cursor.execute("DELETE FROM users WHERE username = 'admin'")
    
    # Check if new admin user exists
    cursor.execute("SELECT * FROM users WHERE username = 'akshay_usring'")
    if not cursor.fetchone():
        cursor.execute(
            "INSERT INTO users (username, password, name, role) VALUES (%s, %s, %s, %s)",
            ('akshay_usring', generate_password_hash('Akshay@#$'), 'Akshay Usring', 'admin')
        )
    
    # Check if test user exists
    cursor.execute("SELECT * FROM users WHERE username = 'user'")
    if not cursor.fetchone():
        cursor.execute(
            "INSERT INTO users (username, password, name, role) VALUES (%s, %s, %s, %s)",
            ('user', generate_password_hash('user123'), 'User', 'user')
        )
    
    conn.commit()
    cursor.close()
    conn.close()

# Initialize database on startup
try:
    init_db()
except Exception as e:
    print(f"Database initialization error: {e}")

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def allowed_file_packing(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS_PACKING

def parse_packing_list(file_content):
    """Parse packing list Excel file and extract SKUs and shipment date"""
    try:
        import re
        wb = openpyxl.load_workbook(BytesIO(file_content))
        sheet = wb.active
        
        skus = []
        shipment_id_from_file = None
        shipment_date = None
        
        # Find shipment ID and shipment name (for date extraction)
        for row in sheet.iter_rows(min_row=1, max_row=10, values_only=True):
            if row[0] == 'Shipment ID' and row[1]:
                shipment_id_from_file = str(row[1])
            elif row[0] == 'Shipment name' and row[1]:
                # Extract date from shipment name like "FBA STA (12/12/2025 15:41)-PPO4"
                shipment_name = str(row[1])
                # Look for date pattern MM/DD/YYYY inside parentheses
                date_match = re.search(r'\((\d{1,2}/\d{1,2}/\d{4})', shipment_name)
                if date_match:
                    shipment_date = date_match.group(1)  # e.g., "12/12/2025"
        
        # Find the header row with "Merchant SKU"
        header_row = None
        sku_col = None
        shipped_col = None
        title_col = None
        
        for row_num, row in enumerate(sheet.iter_rows(min_row=1, max_row=20, values_only=True), 1):
            for col_num, cell in enumerate(row):
                if cell == 'Merchant SKU':
                    header_row = row_num
                    sku_col = col_num
                elif cell == 'Shipped':
                    shipped_col = col_num
                elif cell == 'Title':
                    title_col = col_num
        
        if header_row is None or sku_col is None:
            return None, "Could not find 'Merchant SKU' column in the file"
        
        # Keywords that indicate end of SKU data or should be excluded
        exclude_keywords = ['total', 'length', 'width', 'height', 'weight', 'count', 'sum', 'subtotal']
        
        # Read SKU data starting from row after header
        for row in sheet.iter_rows(min_row=header_row + 1, values_only=True):
            sku = row[sku_col] if sku_col is not None and len(row) > sku_col else None
            shipped = row[shipped_col] if shipped_col is not None and len(row) > shipped_col else 0
            title = row[title_col] if title_col is not None and len(row) > title_col else None
            
            # Skip if SKU is empty or None
            if not sku:
                continue
            
            # Skip if SKU is not a string
            if not isinstance(sku, str):
                continue
            
            # Skip formulas
            if sku.startswith('='):
                continue
            
            # Skip if SKU contains excluded keywords (case insensitive)
            sku_lower = sku.lower()
            if any(keyword in sku_lower for keyword in exclude_keywords):
                continue
            
            # Skip if SKU contains spaces (likely not a real SKU)
            if ' ' in sku.strip():
                continue
            
            # Valid SKU - get shipped count
            try:
                shipped_int = int(shipped) if shipped else 0
            except (ValueError, TypeError):
                shipped_int = 0
            
            # Only add if shipped > 0 or it looks like a valid SKU code
            if shipped_int > 0 or (len(sku) >= 3 and sku.isalnum()):
                skus.append({
                    'sku': sku.strip(),
                    'units_shipped': shipped_int,
                    'title': title if title and isinstance(title, str) else ''
                })
        
        return {
            'shipment_id': shipment_id_from_file,
            'shipment_date': shipment_date,
            'skus': skus
        }, None
        
    except Exception as e:
        return None, str(e)

def token_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.headers.get('Authorization')
        if not token:
            return jsonify({'message': 'Token is missing!'}), 401
        try:
            if token.startswith('Bearer '):
                token = token[7:]
            jwt_data = jwt.decode(token, app.config['SECRET_KEY'], algorithms=['HS256'])
            current_user = jwt_data['username']
        except jwt.ExpiredSignatureError:
            return jsonify({'message': 'Token has expired!'}), 401
        except jwt.InvalidTokenError:
            return jsonify({'message': 'Token is invalid!'}), 401
        return f(current_user, *args, **kwargs)
    return decorated

# Serve React app
@app.route('/')
def serve_react():
    return send_from_directory('static', 'index.html')

@app.route('/<path:path>')
def serve_static(path):
    if os.path.exists(os.path.join('static', path)):
        return send_from_directory('static', path)
    return send_from_directory('static', 'index.html')

# Authentication endpoints
@app.route('/api/login', methods=['POST'])
def login():
    auth_data = request.get_json()
    username = auth_data.get('username', '').strip()
    password = auth_data.get('password')
    
    if not username or not password:
        return jsonify({'message': 'Username and password required'}), 400
    
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT username, password, name, role FROM users WHERE username = %s", (username,))
    user = cursor.fetchone()
    cursor.close()
    conn.close()
    
    if not user:
        return jsonify({'message': 'Invalid credentials'}), 401
    
    if not check_password_hash(user[1], password):
        return jsonify({'message': 'Invalid credentials'}), 401
    
    token = jwt.encode({
        'username': user[0],
        'exp': datetime.datetime.utcnow() + datetime.timedelta(hours=24)
    }, app.config['SECRET_KEY'], algorithm='HS256')
    
    return jsonify({
        'token': token,
        'username': user[0],
        'name': user[2] or user[0],
        'role': user[3]
    })

@app.route('/api/register', methods=['POST'])
@token_required
def register(current_user):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT role FROM users WHERE username = %s", (current_user,))
    user = cursor.fetchone()
    
    if not user or user[0] != 'admin':
        cursor.close()
        conn.close()
        return jsonify({'message': 'Admin access required'}), 403
    
    reg_data = request.get_json()
    username = reg_data.get('username', '').strip()
    email = reg_data.get('email', '').lower().strip()
    name = reg_data.get('name', '').strip()
    password = reg_data.get('password')
    role = reg_data.get('role', 'user')
    
    if not username or not password:
        cursor.close()
        conn.close()
        return jsonify({'message': 'Username and password required'}), 400
    
    # Check if user exists
    cursor.execute("SELECT * FROM users WHERE username = %s", (username,))
    if cursor.fetchone():
        cursor.close()
        conn.close()
        return jsonify({'message': 'Username already exists'}), 400
    
    # Insert new user
    cursor.execute(
        "INSERT INTO users (username, password, name, email, role) VALUES (%s, %s, %s, %s, %s)",
        (username, generate_password_hash(password), name or username, email, role)
    )
    conn.commit()
    cursor.close()
    conn.close()
    
    return jsonify({
        'message': 'User created successfully'
    })

@app.route('/api/change-password', methods=['POST'])
@token_required
def change_password(current_user):
    pwd_data = request.get_json()
    current_password = pwd_data.get('current_password')
    new_password = pwd_data.get('new_password')
    
    if not current_password or not new_password:
        return jsonify({'message': 'Current and new password required'}), 400
    
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT password FROM users WHERE username = %s", (current_user,))
    user = cursor.fetchone()
    
    if not user or not check_password_hash(user[0], current_password):
        cursor.close()
        conn.close()
        return jsonify({'message': 'Current password is incorrect'}), 401
    
    cursor.execute(
        "UPDATE users SET password = %s WHERE username = %s",
        (generate_password_hash(new_password), current_user)
    )
    conn.commit()
    cursor.close()
    conn.close()
    
    return jsonify({'message': 'Password changed successfully'})

@app.route('/api/users', methods=['GET'])
@token_required
def get_users(current_user):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT role FROM users WHERE username = %s", (current_user,))
    user = cursor.fetchone()
    
    if not user or user[0] != 'admin':
        cursor.close()
        conn.close()
        return jsonify({'message': 'Admin access required'}), 403
    
    cursor.execute("SELECT username, name, email, role FROM users")
    users = cursor.fetchall()
    cursor.close()
    conn.close()
    
    users_list = [{
        'username': u[0],
        'name': u[1] or u[0],
        'email': u[2] or '',
        'role': u[3]
    } for u in users]
    
    return jsonify(users_list)

@app.route('/api/users/<path:username>', methods=['DELETE'])
@token_required
def delete_user(current_user, username):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT role FROM users WHERE username = %s", (current_user,))
    user = cursor.fetchone()
    
    if not user or user[0] != 'admin':
        cursor.close()
        conn.close()
        return jsonify({'message': 'Admin access required'}), 403
    
    if username == 'admin':
        cursor.close()
        conn.close()
        return jsonify({'message': 'Cannot delete admin user'}), 400
    
    cursor.execute("DELETE FROM users WHERE username = %s", (username,))
    conn.commit()
    cursor.close()
    conn.close()
    
    return jsonify({'message': 'User deleted successfully'})

# Shipment endpoints
@app.route('/api/shipments', methods=['GET'])
@token_required
def get_shipments(current_user):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT shipment_id, fba_id, shipment_date, notes, created_by, created_at, shipment_type FROM shipments ORDER BY created_at DESC")
    shipments = cursor.fetchall()
    
    result = []
    for s in shipments:
        # Get documents for this shipment
        cursor.execute(
            "SELECT doc_id, doc_type, filename, original_name, uploaded_by, uploaded_at FROM documents WHERE shipment_id = %s",
            (s[0],)
        )
        docs = cursor.fetchall()
        
        # Get SKUs for this shipment
        cursor.execute(
            "SELECT sku, units_shipped, title FROM skus WHERE shipment_id = %s",
            (s[0],)
        )
        skus = cursor.fetchall()
        
        bol_documents = []
        pick_tickets = []
        packing_lists = []
        
        for d in docs:
            doc_info = {
                'id': d[0],
                'filename': d[2],
                'original_name': d[3],
                'uploaded_by': d[4],
                'uploaded_at': d[5].isoformat() if d[5] else None
            }
            if d[1] == 'bol':
                bol_documents.append(doc_info)
            elif d[1] == 'pick_ticket':
                pick_tickets.append(doc_info)
            elif d[1] == 'packing_list':
                packing_lists.append(doc_info)
        
        sku_list = [{
            'sku': sku[0],
            'units_shipped': sku[1],
            'title': sku[2] or ''
        } for sku in skus]
        
        result.append({
            'shipment_id': s[0],
            'fba_id': s[1] or '',
            'shipment_date': s[2] or '',
            'notes': s[3] or '',
            'created_by': s[4],
            'created_at': s[5].isoformat() if s[5] else None,
            'shipment_type': s[6] or 'LTL',
            'bol_documents': bol_documents,
            'pick_tickets': pick_tickets,
            'packing_lists': packing_lists,
            'skus': sku_list
        })
    
    cursor.close()
    conn.close()
    
    return jsonify(result)

@app.route('/api/shipments', methods=['POST'])
@token_required
def create_shipment(current_user):
    shipment_data = request.get_json()
    shipment_id = shipment_data.get('shipment_id', '').strip()
    fba_id = shipment_data.get('fba_id', '').strip()
    notes = shipment_data.get('notes', '').strip()
    shipment_type = shipment_data.get('shipment_type', 'LTL').strip().upper()
    
    # Validate shipment_type
    if shipment_type not in ['UPS', 'LTL']:
        shipment_type = 'LTL'
    
    if not shipment_id:
        return jsonify({'message': 'Shipment ID is required'}), 400
    
    conn = get_db()
    cursor = conn.cursor()
    
    # Check if exists
    cursor.execute("SELECT * FROM shipments WHERE shipment_id = %s", (shipment_id,))
    if cursor.fetchone():
        cursor.close()
        conn.close()
        return jsonify({'message': 'Shipment ID already exists'}), 400
    
    cursor.execute(
        "INSERT INTO shipments (shipment_id, fba_id, notes, created_by, shipment_type) VALUES (%s, %s, %s, %s, %s)",
        (shipment_id, fba_id, notes, current_user, shipment_type)
    )
    conn.commit()
    
    cursor.execute("SELECT created_at FROM shipments WHERE shipment_id = %s", (shipment_id,))
    created_at = cursor.fetchone()[0]
    
    cursor.close()
    conn.close()
    
    return jsonify({
        'shipment_id': shipment_id,
        'fba_id': fba_id,
        'notes': notes,
        'created_by': current_user,
        'created_at': created_at.isoformat() if created_at else None,
        'shipment_type': shipment_type,
        'bol_documents': [],
        'pick_tickets': [],
        'packing_lists': [],
        'skus': []
    })

@app.route('/api/shipments/<shipment_id>', methods=['GET'])
@token_required
def get_shipment(current_user, shipment_id):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT shipment_id, fba_id, shipment_date, notes, created_by, created_at, shipment_type FROM shipments WHERE shipment_id = %s", (shipment_id,))
    s = cursor.fetchone()
    
    if not s:
        cursor.close()
        conn.close()
        return jsonify({'message': 'Shipment not found'}), 404
    
    # Get documents
    cursor.execute(
        "SELECT doc_id, doc_type, filename, original_name, uploaded_by, uploaded_at FROM documents WHERE shipment_id = %s",
        (shipment_id,)
    )
    docs = cursor.fetchall()
    
    # Get SKUs
    cursor.execute(
        "SELECT sku, units_shipped, title FROM skus WHERE shipment_id = %s",
        (shipment_id,)
    )
    skus = cursor.fetchall()
    
    bol_documents = []
    pick_tickets = []
    packing_lists = []
    
    for d in docs:
        doc_info = {
            'id': d[0],
            'filename': d[2],
            'original_name': d[3],
            'uploaded_by': d[4],
            'uploaded_at': d[5].isoformat() if d[5] else None
        }
        if d[1] == 'bol':
            bol_documents.append(doc_info)
        elif d[1] == 'pick_ticket':
            pick_tickets.append(doc_info)
        elif d[1] == 'packing_list':
            packing_lists.append(doc_info)
    
    sku_list = [{
        'sku': sku[0],
        'units_shipped': sku[1],
        'title': sku[2] or ''
    } for sku in skus]
    
    cursor.close()
    conn.close()
    
    return jsonify({
        'shipment_id': s[0],
        'fba_id': s[1] or '',
        'shipment_date': s[2] or '',
        'notes': s[3] or '',
        'created_by': s[4],
        'created_at': s[5].isoformat() if s[5] else None,
        'shipment_type': s[6] or 'LTL',
        'bol_documents': bol_documents,
        'pick_tickets': pick_tickets,
        'packing_lists': packing_lists,
        'skus': sku_list
    })

@app.route('/api/shipments/<shipment_id>', methods=['DELETE'])
@token_required
def delete_shipment(current_user, shipment_id):
    conn = get_db()
    cursor = conn.cursor()
    
    # Get documents to delete files
    cursor.execute("SELECT filename FROM documents WHERE shipment_id = %s", (shipment_id,))
    docs = cursor.fetchall()
    
    for doc in docs:
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], doc[0])
        if os.path.exists(file_path):
            os.remove(file_path)
    
    # Delete shipment (documents and SKUs will be deleted by CASCADE)
    cursor.execute("DELETE FROM shipments WHERE shipment_id = %s", (shipment_id,))
    conn.commit()
    cursor.close()
    conn.close()
    
    return jsonify({'message': 'Shipment deleted successfully'})

# Document upload endpoints
@app.route('/api/shipments/<shipment_id>/upload/<doc_type>', methods=['POST'])
@token_required
def upload_document(current_user, shipment_id, doc_type):
    valid_types = ['bol', 'pick_ticket', 'packing_list']
    if doc_type not in valid_types:
        return jsonify({'message': 'Invalid document type'}), 400
    
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM shipments WHERE shipment_id = %s", (shipment_id,))
    if not cursor.fetchone():
        cursor.close()
        conn.close()
        return jsonify({'message': 'Shipment not found'}), 404
    
    if 'file' not in request.files:
        cursor.close()
        conn.close()
        return jsonify({'message': 'No file provided'}), 400
    
    file = request.files['file']
    if file.filename == '':
        cursor.close()
        conn.close()
        return jsonify({'message': 'No file selected'}), 400
    
    # Check file type based on document type
    if doc_type == 'packing_list':
        if not allowed_file_packing(file.filename):
            cursor.close()
            conn.close()
            return jsonify({'message': 'Packing list must be an Excel file (.xlsx)'}), 400
    else:
        if not allowed_file(file.filename):
            cursor.close()
            conn.close()
            return jsonify({'message': 'File type not allowed'}), 400
    
    # Read file content
    file_content = file.read()
    file.seek(0)  # Reset file pointer
    
    # Generate unique filename
    ext = file.filename.rsplit('.', 1)[1].lower()
    doc_id = uuid.uuid4().hex
    unique_filename = f"{shipment_id}_{doc_type}_{doc_id[:8]}.{ext}"
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], unique_filename)
    
    # Save file
    with open(file_path, 'wb') as f:
        f.write(file_content)
    
    # Save to database
    cursor.execute(
        "INSERT INTO documents (doc_id, shipment_id, doc_type, filename, original_name, uploaded_by) VALUES (%s, %s, %s, %s, %s, %s)",
        (doc_id, shipment_id, doc_type, unique_filename, secure_filename(file.filename), current_user)
    )
    
    # If packing list, parse and extract SKUs and shipment date
    skus_extracted = []
    shipment_date_extracted = None
    if doc_type == 'packing_list':
        parsed_data, error = parse_packing_list(file_content)
        if parsed_data:
            # Update shipment date if found
            if parsed_data.get('shipment_date'):
                shipment_date_extracted = parsed_data['shipment_date']
                cursor.execute(
                    "UPDATE shipments SET shipment_date = %s WHERE shipment_id = %s",
                    (shipment_date_extracted, shipment_id)
                )
            
            # Insert SKUs
            if parsed_data.get('skus'):
                for sku_data in parsed_data['skus']:
                    try:
                        cursor.execute(
                            """INSERT INTO skus (shipment_id, sku, units_shipped, title) 
                               VALUES (%s, %s, %s, %s)
                               ON DUPLICATE KEY UPDATE units_shipped = VALUES(units_shipped), title = VALUES(title)""",
                            (shipment_id, sku_data['sku'], sku_data['units_shipped'], sku_data['title'])
                        )
                        skus_extracted.append(sku_data)
                    except Exception as e:
                        print(f"Error inserting SKU: {e}")
    
    conn.commit()
    
    cursor.execute("SELECT uploaded_at FROM documents WHERE doc_id = %s", (doc_id,))
    uploaded_at = cursor.fetchone()[0]
    
    cursor.close()
    conn.close()
    
    response = {
        'id': doc_id,
        'filename': unique_filename,
        'original_name': secure_filename(file.filename),
        'uploaded_by': current_user,
        'uploaded_at': uploaded_at.isoformat() if uploaded_at else None
    }
    
    if doc_type == 'packing_list':
        response['skus_extracted'] = skus_extracted
        response['shipment_date'] = shipment_date_extracted
        msg_parts = [f"{len(skus_extracted)} SKU(s) extracted"]
        if shipment_date_extracted:
            msg_parts.append(f"Ship date: {shipment_date_extracted}")
        response['message'] = "Packing list uploaded. " + ", ".join(msg_parts) + "."
    
    return jsonify(response)

@app.route('/api/documents/<filename>', methods=['GET'])
def get_document(filename):
    # Check for token in header or query param
    token = request.headers.get('Authorization')
    if not token:
        token = request.args.get('token')
    
    if not token:
        return jsonify({'message': 'Token is missing!'}), 401
    
    try:
        if token and token.startswith('Bearer '):
            token = token[7:]
        jwt.decode(token, app.config['SECRET_KEY'], algorithms=['HS256'])
    except jwt.ExpiredSignatureError:
        return jsonify({'message': 'Token has expired!'}), 401
    except jwt.InvalidTokenError:
        return jsonify({'message': 'Token is invalid!'}), 401
    
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

@app.route('/api/shipments/<shipment_id>/documents/<doc_id>', methods=['DELETE'])
@token_required
def delete_document(current_user, shipment_id, doc_id):
    conn = get_db()
    cursor = conn.cursor()
    
    cursor.execute("SELECT filename, doc_type FROM documents WHERE doc_id = %s AND shipment_id = %s", (doc_id, shipment_id))
    doc = cursor.fetchone()
    
    if not doc:
        cursor.close()
        conn.close()
        return jsonify({'message': 'Document not found'}), 404
    
    # Delete file
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], doc[0])
    if os.path.exists(file_path):
        os.remove(file_path)
    
    # If deleting packing list, also delete associated SKUs
    if doc[1] == 'packing_list':
        cursor.execute("DELETE FROM skus WHERE shipment_id = %s", (shipment_id,))
    
    # Delete from database
    cursor.execute("DELETE FROM documents WHERE doc_id = %s", (doc_id,))
    conn.commit()
    cursor.close()
    conn.close()
    
    return jsonify({'message': 'Document deleted successfully'})

# Search endpoint
@app.route('/api/search', methods=['GET'])
@token_required
def search_shipments(current_user):
    query = request.args.get('q', '').lower()
    search_type = request.args.get('type', 'all')
    
    conn = get_db()
    cursor = conn.cursor()
    
    if search_type == 'shipment':
        cursor.execute("SELECT shipment_id, fba_id, shipment_date, notes, created_by, created_at, shipment_type FROM shipments WHERE LOWER(shipment_id) LIKE %s", (f'%{query}%',))
    elif search_type == 'sku':
        # Search by SKU - find shipments containing this SKU
        cursor.execute("""
            SELECT DISTINCT s.shipment_id, s.fba_id, s.shipment_date, s.notes, s.created_by, s.created_at, s.shipment_type 
            FROM shipments s 
            JOIN skus sk ON s.shipment_id = sk.shipment_id 
            WHERE LOWER(sk.sku) LIKE %s
        """, (f'%{query}%',))
    else:
        # Search all: shipment_id and sku
        cursor.execute("""
            SELECT DISTINCT s.shipment_id, s.fba_id, s.shipment_date, s.notes, s.created_by, s.created_at, s.shipment_type 
            FROM shipments s 
            LEFT JOIN skus sk ON s.shipment_id = sk.shipment_id 
            WHERE LOWER(s.shipment_id) LIKE %s OR LOWER(sk.sku) LIKE %s
        """, (f'%{query}%', f'%{query}%'))
    
    shipments = cursor.fetchall()
    
    # Build full result with documents and SKUs
    result = []
    for s in shipments:
        shipment_id = s[0]
        
        # Get documents for this shipment
        cursor.execute(
            "SELECT doc_id, doc_type, filename, original_name, uploaded_by, uploaded_at FROM documents WHERE shipment_id = %s",
            (shipment_id,)
        )
        docs = cursor.fetchall()
        
        # Get SKUs for this shipment
        cursor.execute(
            "SELECT sku, units_shipped, title FROM skus WHERE shipment_id = %s",
            (shipment_id,)
        )
        skus = cursor.fetchall()
        
        bol_documents = []
        pick_tickets = []
        packing_lists = []
        
        for d in docs:
            doc_info = {
                'id': d[0],
                'filename': d[2],
                'original_name': d[3],
                'uploaded_by': d[4],
                'uploaded_at': d[5].isoformat() if d[5] else None
            }
            if d[1] == 'bol':
                bol_documents.append(doc_info)
            elif d[1] == 'pick_ticket':
                pick_tickets.append(doc_info)
            elif d[1] == 'packing_list':
                packing_lists.append(doc_info)
        
        sku_list = [{
            'sku': sku[0],
            'units_shipped': sku[1],
            'title': sku[2] or ''
        } for sku in skus]
        
        result.append({
            'shipment_id': s[0],
            'fba_id': s[1] or '',
            'shipment_date': s[2] or '',
            'notes': s[3] or '',
            'created_by': s[4],
            'created_at': s[5].isoformat() if s[5] else None,
            'shipment_type': s[6] or 'LTL',
            'bol_documents': bol_documents,
            'pick_tickets': pick_tickets,
            'packing_lists': packing_lists,
            'skus': sku_list
        })
    
    cursor.close()
    conn.close()
    
    return jsonify(result)

# SKU endpoints
@app.route('/api/shipments/<shipment_id>/skus', methods=['GET'])
@token_required
def get_shipment_skus(current_user, shipment_id):
    conn = get_db()
    cursor = conn.cursor()
    
    cursor.execute(
        "SELECT sku, units_shipped, title FROM skus WHERE shipment_id = %s",
        (shipment_id,)
    )
    skus = cursor.fetchall()
    cursor.close()
    conn.close()
    
    return jsonify([{
        'sku': s[0],
        'units_shipped': s[1],
        'title': s[2] or ''
    } for s in skus])

# Export Open Shipments to Excel
@app.route('/api/export/open-shipments', methods=['GET'])
def export_open_shipments():
    # Check for token in header or query param
    token = request.headers.get('Authorization')
    if not token:
        token = request.args.get('token')
    
    if not token:
        return jsonify({'message': 'Token is missing!'}), 401
    
    try:
        if token and token.startswith('Bearer '):
            token = token[7:]
        jwt.decode(token, app.config['SECRET_KEY'], algorithms=['HS256'])
    except jwt.ExpiredSignatureError:
        return jsonify({'message': 'Token has expired!'}), 401
    except jwt.InvalidTokenError:
        return jsonify({'message': 'Token is invalid!'}), 401
    
    conn = get_db()
    cursor = conn.cursor()
    
    # Get all shipments
    cursor.execute("SELECT shipment_id, fba_id, shipment_date, notes, created_by, created_at, shipment_type FROM shipments ORDER BY created_at DESC")
    shipments = cursor.fetchall()
    
    # Create workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Open Shipments"
    
    # Header styling
    header_font = openpyxl.styles.Font(bold=True, color="FFFFFF")
    header_fill = openpyxl.styles.PatternFill(start_color="00B0A0", end_color="00B0A0", fill_type="solid")
    
    # Headers
    headers = ["Shipment ID", "Type", "Ship Date", "BOL", "Pick Ticket", "Packing List", "Missing Documents", "Created By", "Created At"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
    
    row_num = 2
    open_count = 0
    
    for s in shipments:
        shipment_id = s[0]
        shipment_type = s[6] or 'LTL'
        
        # Get document counts
        cursor.execute(
            "SELECT doc_type, COUNT(*) FROM documents WHERE shipment_id = %s GROUP BY doc_type",
            (shipment_id,)
        )
        doc_counts = {d[0]: d[1] for d in cursor.fetchall()}
        
        has_bol = doc_counts.get('bol', 0) > 0
        has_pick = doc_counts.get('pick_ticket', 0) > 0
        has_pack = doc_counts.get('packing_list', 0) > 0
        
        # Determine if shipment is complete based on type
        # UPS: needs Pick Ticket + Packing List (no BOL)
        # LTL: needs BOL + Pick Ticket + Packing List
        if shipment_type == 'UPS':
            is_complete = has_pick and has_pack
        else:  # LTL
            is_complete = has_bol and has_pick and has_pack
        
        # Only include open (incomplete) shipments
        if is_complete:
            continue
        
        open_count += 1
        
        # Determine missing docs based on type
        missing = []
        if shipment_type == 'LTL' and not has_bol:
            missing.append("BOL")
        if not has_pick:
            missing.append("Pick Ticket")
        if not has_pack:
            missing.append("Packing List")
        
        ws.cell(row=row_num, column=1, value=shipment_id)
        ws.cell(row=row_num, column=2, value=shipment_type)
        ws.cell(row=row_num, column=3, value=s[2] or "")
        ws.cell(row=row_num, column=4, value="N/A" if shipment_type == 'UPS' else ("✓" if has_bol else "✗"))
        ws.cell(row=row_num, column=5, value="✓" if has_pick else "✗")
        ws.cell(row=row_num, column=6, value="✓" if has_pack else "✗")
        ws.cell(row=row_num, column=7, value=", ".join(missing))
        ws.cell(row=row_num, column=8, value=s[4])
        ws.cell(row=row_num, column=9, value=s[5].strftime("%Y-%m-%d %H:%M") if s[5] else "")
        
        # Color code the checkmarks
        for col in [4, 5, 6]:
            cell = ws.cell(row=row_num, column=col)
            if cell.value == "✗":
                cell.font = openpyxl.styles.Font(color="FF0000")
            elif cell.value == "✓":
                cell.font = openpyxl.styles.Font(color="00AA00")
            elif cell.value == "N/A":
                cell.font = openpyxl.styles.Font(color="888888")
        
        row_num += 1
    
    cursor.close()
    conn.close()
    
    # Auto-adjust column widths
    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column].width = min(max_length + 2, 50)
    
    # Save to BytesIO
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    
    # Generate filename with date
    filename = f"open_shipments_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=filename
    )

if __name__ == '__main__':
    print("=" * 50)
    print("ShipRealm - Shipment Document Management v9")
    print("=" * 50)
    print("\nDefault credentials:")
    print("  Admin - Username: akshay_usring, Password: Akshay@#$")
    print("  User  - Username: user,  Password: user123")
    print("\nFeatures:")
    print("  - Packing List upload (xlsx) with SKU extraction")
    print("  - Search by SKU")
    print("  - Mobile optimized")
    print("  - Export Open Shipments to Excel")
    print("\nServer starting at http://localhost:5000")
    print("=" * 50)
    app.run(host='0.0.0.0', port=5000, debug=True)
