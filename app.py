import os
import sys
from flask import Flask, render_template, jsonify, request, send_file
import json
import datetime
import io
import webbrowser
import threading
import time
import openpyxl
from openpyxl.utils import get_column_letter

def get_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

BASE_DIR = get_base_dir()
TEMPLATES_DIR = os.path.join(BASE_DIR, 'templates')
STATIC_DIR = os.path.join(BASE_DIR, 'static')

app = Flask(__name__, template_folder=TEMPLATES_DIR, static_folder=STATIC_DIR, static_url_path='/static')

PRODUCTS_FILE = os.path.join(BASE_DIR, 'products.json')
CONFIG_FILE = os.path.join(BASE_DIR, 'config.json')
UPLOAD_FOLDER = os.path.join(STATIC_DIR, 'uploads')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

# --- Data Management ---
def load_products():
    if os.path.exists(PRODUCTS_FILE):
        try:
            with open(PRODUCTS_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            return {}
    return {}

def save_products(data):
    with open(PRODUCTS_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

def load_config():
    default_config = {
        "shop_name": "图文制作报价单",
        "contact_info": "",
        "address": "",
        "admin_password": "admin" # Default password
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                return {**default_config, **json.load(f)}
        except:
            return default_config
    return default_config

def save_config(data):
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

# --- Routes ---
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/products', methods=['GET'])
def get_products():
    return jsonify(load_products())

@app.route('/api/config', methods=['GET', 'POST'])
def handle_config():
    if request.method == 'POST':
        # Don't overwrite password if not provided in update (unless we want to allow password change here)
        # For now, let's assume this endpoint updates shop info. 
        # If we want to update password, we'll need a specific flow.
        # Let's just merge.
        current = load_config()
        new_data = request.json
        # Only allow updating shop info via this route usually, but for simplicity let's allow all
        current.update(new_data)
        save_config(current)
        return jsonify({'success': True})
    return jsonify(load_config())

@app.route('/api/login', methods=['POST'])
def login():
    password = request.json.get('password')
    config = load_config()
    if password == config.get('admin_password'):
        return jsonify({'success': True})
    return jsonify({'success': False, 'message': '密码错误'})

@app.route('/api/category/add', methods=['POST'])
def add_category():
    data = load_products()
    name = request.json.get('name')
    if name and name not in data:
        data[name] = []
        save_products(data)
        return jsonify({'success': True})
    return jsonify({'success': False, 'message': '分类已存在或名称为空'})

@app.route('/api/category/delete', methods=['POST'])
def delete_category():
    data = load_products()
    name = request.json.get('name')
    if name in data:
        del data[name]
        save_products(data)
        return jsonify({'success': True})
    return jsonify({'success': False, 'message': '分类不存在'})

@app.route('/api/product/add', methods=['POST'])
def add_product():
    data = load_products()
    
    if request.content_type and 'multipart/form-data' in request.content_type:
        def to_float(value, default=0.0):
            try:
                return float(value)
            except (TypeError, ValueError):
                return default

        category = request.form.get('category')
        name = request.form.get('name')
        price = to_float(request.form.get('price'), 0.0)
        unit = request.form.get('unit')
        cost = to_float(request.form.get('cost'), 0.0)
        tiers_str = request.form.get('tiers', '[]')

        if not category or not name or not unit:
            return jsonify({'success': False, 'message': '分类不存在或数据不完整'})
        
        try:
            tiers = json.loads(tiers_str)
        except:
            tiers = []
            
        product = {
            'name': name,
            'price': price,
            'unit': unit,
            'cost': cost,
            'tiers': tiers
        }
        
        # Handle Image Upload
        if 'image' in request.files:
            file = request.files['image']
            if file and file.filename:
                ext = os.path.splitext(file.filename)[1]
                safe_base = f"{int(time.time())}_{name or 'product'}{ext}"
                safe_name = "".join([c for c in safe_base if c.isalnum() or c in ('._-')])
                if safe_name:
                    file.save(os.path.join(app.config['UPLOAD_FOLDER'], safe_name))
                    product['image'] = safe_name
                
    else:
        category = request.json.get('category')
        product = request.json.get('product') # {name, price, unit, cost}
    
    if category in data and product:
        # Check duplicate name
        for p in data[category]:
            if p['name'] == product['name']:
                 return jsonify({'success': False, 'message': '商品名称已存在'})
        
        # Ensure cost is stored
        if 'cost' not in product:
            product['cost'] = 0.0
            
        data[category].append(product)
        save_products(data)
        return jsonify({'success': True})
    return jsonify({'success': False, 'message': '分类不存在或数据不完整'})

@app.route('/api/product/delete', methods=['POST'])
def delete_product():
    data = load_products()
    category = request.json.get('category')
    idx = request.json.get('index')
    
    if category in data and 0 <= idx < len(data[category]):
        data[category].pop(idx)
        save_products(data)
        return jsonify({'success': True})
    return jsonify({'success': False, 'message': '删除失败'})

@app.route('/api/download_html', methods=['POST'])
def download_html():
    data = request.json
    cart = data.get('cart', [])
    total_sum = data.get('total', 0)
    
    # Load shop info
    config = load_config()
    shop_name = config.get('shop_name', '图文制作报价单')
    contact = config.get('contact_info', '')
    address = config.get('address', '')
    
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    
    html = f"""
    <!DOCTYPE html>
    <html lang="zh-CN">
    <head>
        <meta charset="UTF-8">
        <title>{shop_name}</title>
        <style>
            body {{ font-family: 'Microsoft YaHei', sans-serif; max-width: 800px; margin: 0 auto; padding: 20px; }}
            .header {{ text-align: center; border-bottom: 2px solid #333; padding-bottom: 15px; margin-bottom: 20px; }}
            .header h1 {{ margin: 0 0 10px 0; }}
            .header p {{ margin: 5px 0; color: #666; }}
            .table {{ width: 100%; border-collapse: collapse; margin-bottom: 20px; }}
            .table th, .table td {{ border: 1px solid #ddd; padding: 12px; text-align: left; }}
            .table th {{ background-color: #f8f9fa; }}
            .total {{ text-align: right; font-size: 1.5em; font-weight: bold; margin-top: 20px; }}
        </style>
    </head>
    <body>
        <div class="header">
            <h1>{shop_name}</h1>
            <p>日期: {timestamp}</p>
            {f'<p>电话: {contact}</p>' if contact else ''}
            {f'<p>地址: {address}</p>' if address else ''}
        </div>
        <table class="table">
            <thead>
                <tr>
                    <th>项目名称</th>
                    <th>单价</th>
                    <th>数量</th>
                    <th>小计</th>
                </tr>
            </thead>
            <tbody>
    """
    for item in cart:
        html += f"""
            <tr>
                <td>{item['name']}</td>
                <td>{item['price']} / {item['unit']}</td>
                <td>{item['qty']}</td>
                <td>{item['total']:.2f}</td>
            </tr>
        """
    html += f"""
            </tbody>
        </table>
        <div class="total">总计: {total_sum:.2f} 元</div>
    </body>
    </html>
    """
    
    mem = io.BytesIO()
    mem.write(html.encode('utf-8'))
    mem.seek(0)
    filename = f"报价单_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.html"
    return send_file(mem, as_attachment=True, download_name=filename, mimetype='text/html')

@app.route('/api/export/excel', methods=['GET'])
def export_excel():
    data = load_products()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "商品报价数据"
    
    # Headers
    headers = ["分类", "商品名称", "基础单价", "单位", "底价(成本)", "阶梯报价详情"]
    for col_num, header in enumerate(headers, 1):
        col_letter = get_column_letter(col_num)
        ws[f'{col_letter}1'] = header
        ws[f'{col_letter}1'].font = openpyxl.styles.Font(bold=True)
    
    row_num = 2
    for category, products in data.items():
        for p in products:
            # Format tiers
            tiers_str = ""
            if 'tiers' in p and p['tiers']:
                # Sort tiers for readability
                sorted_tiers = sorted(p['tiers'], key=lambda x: x['min_qty'])
                tiers_parts = [f"满{t['min_qty']}:{t['price']}元" for t in sorted_tiers]
                tiers_str = "; ".join(tiers_parts)
            
            ws.cell(row=row_num, column=1, value=category)
            ws.cell(row=row_num, column=2, value=p.get('name', ''))
            ws.cell(row=row_num, column=3, value=p.get('price', 0))
            ws.cell(row=row_num, column=4, value=p.get('unit', ''))
            ws.cell(row=row_num, column=5, value=p.get('cost', 0))
            ws.cell(row=row_num, column=6, value=tiers_str)
            row_num += 1
            
    # Auto-adjust column width
    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2) * 1.2
        ws.column_dimensions[column].width = min(adjusted_width, 50)

    mem = io.BytesIO()
    wb.save(mem)
    mem.seek(0)
    filename = f"报价系统数据备份_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(mem, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    threading.Timer(1.0, lambda: webbrowser.open('http://127.0.0.1:5000')).start()
    app.run(host='127.0.0.1', port=5000, debug=False, use_reloader=False)
