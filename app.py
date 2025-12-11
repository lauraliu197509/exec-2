from flask import Flask, request, render_template, send_file, redirect, url_for
import os
import openpyxl
from werkzeug.utils import secure_filename

app = Flask(__name__)

# 配置上传文件夹 - Vercel使用/tmp作为临时存储
app.config['UPLOAD_FOLDER'] = os.environ.get('UPLOAD_FOLDER', '/tmp/uploads' if os.environ.get('VERCEL') else 'uploads')
app.config['ALLOWED_EXTENSIONS'] = {'xlsx'}

# 创建上传文件夹
if not os.path.exists(app.config['UPLOAD_FOLDER']):
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# 检查文件扩展名是否允许
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']

# 脱敏处理函数
def mask_data(value, column_type='string'):
    if not value or value == '':
        return value
    
    value_str = str(value)
    length = len(value_str)
    
    if column_type == 'phone':
        # 手机号脱敏：保留前3位和后4位
        if length >= 7:
            return value_str[:3] + '*' * (length - 7) + value_str[-4:]
    elif column_type == 'idcard':
        # 身份证号脱敏：保留前6位和后4位
        if length >= 10:
            return value_str[:6] + '*' * (length - 10) + value_str[-4:]
    elif column_type == 'email':
        # 邮箱脱敏：保留前2位和域名
        if '@' in value_str:
            username, domain = value_str.split('@')
            if len(username) > 2:
                return username[:2] + '*' * (len(username) - 2) + '@' + domain
    elif column_type == 'name':
        # 姓名脱敏：保留姓，名用*代替
        if length > 1:
            return value_str[0] + '*' * (length - 1)
    
    # 默认字符串脱敏：保留前2位和后2位
    if length <= 4:
        return '*' * length
    return value_str[:2] + '*' * (length - 4) + value_str[-2:]

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return redirect(request.url)
    
    file = request.files['file']
    if file.filename == '':
        return redirect(request.url)
    
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        # 解析Excel文件获取表头
        workbook = openpyxl.load_workbook(filepath)
        sheet = workbook.active
        headers = [cell.value for cell in sheet[1]]
        workbook.close()
        
        return render_template('select_columns.html', filename=filename, headers=headers)
    
    return redirect(request.url)

@app.route('/desensitize', methods=['POST'])
def desensitize_file():
    filename = request.form['filename']
    selected_columns = request.form.getlist('columns')
    column_types = request.form.to_dict()
    
    # 移除非列类型的键
    column_types.pop('filename', None)
    # 处理columns列表参数
    if 'columns' in column_types:
        del column_types['columns']
    
    # 解析列类型
    column_type_map = {}
    for key, value in column_types.items():
        if key.startswith('type_'):
            column_name = key.replace('type_', '')
            column_type_map[column_name] = value
    
    # 处理文件
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    workbook = openpyxl.load_workbook(filepath)
    sheet = workbook.active
    
    # 获取表头
    headers = [cell.value for cell in sheet[1]]
    
    # 脱敏处理
    for row in sheet.iter_rows(min_row=2):
        for i, cell in enumerate(row):
            column_name = headers[i]
            if column_name in selected_columns:
                column_type = column_type_map.get(column_name, 'string')
                cell.value = mask_data(cell.value, column_type)
    
    # 保存脱敏后的文件
    desensitized_filename = f"{os.path.splitext(filename)[0]}已脱敏.xlsx"
    desensitized_filepath = os.path.join(app.config['UPLOAD_FOLDER'], desensitized_filename)
    workbook.save(desensitized_filepath)
    workbook.close()
    
    return redirect(url_for('download_file', filename=desensitized_filename))

@app.route('/download/<filename>')
def download_file(filename):
    return send_file(os.path.join(app.config['UPLOAD_FOLDER'], filename), as_attachment=True)

# Vercel需要的应用入口
# 如果是本地运行，使用5000端口；如果是Vercel，使用环境变量PORT
if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=os.environ.get('FLASK_ENV') != 'production')
