from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
import numpy as np
import sqlite3
import os
import io
from datetime import datetime
from flask_caching import Cache
import logging
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

app = Flask(__name__)

# 缓存配置
cache_config = {
    "CACHE_TYPE": "SimpleCache",
    "CACHE_DEFAULT_TIMEOUT": 300
}
cache = Cache(app, config=cache_config)

# 数据库配置
DB_PATH = 'data.db'
UPLOAD_FOLDER = 'uploads'
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

if os.path.exists(DB_PATH):
    os.chmod(DB_PATH, 0o666)  # 设置数据库文件权限

# 配置日志
logging.basicConfig(
    filename='app.log',
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

def get_db_connection():
    """获取数据库连接"""
    try:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row  # 启用行工厂，使结果可以通过列名访问
        return conn
    except sqlite3.Error as e:
        print(f"数据库连接错误: {e}")
        return None

def check_db_status():
    """检查数据库状态"""
    try:
        conn = get_db_connection()
        if conn is None:
            return False
        cursor = conn.cursor()
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tables = cursor.fetchall()
        conn.close()
        return len(tables) > 0
    except sqlite3.Error:
        return False

def init_db():
    """初始化数据库"""
    try:
        conn = get_db_connection()
        if conn is None:
            raise Exception("无法连接到数据库")
        
        # 优化数据库设置
        conn.execute('PRAGMA page_size = 4096')  # 优化页大小
        conn.execute('PRAGMA cache_size = -8000')  # 增加缓存到8MB
        conn.execute('PRAGMA temp_store = MEMORY')  # 临时表使用内存
        conn.execute('PRAGMA mmap_size = 30000000000')  # 启用内存映射
        conn.execute('PRAGMA journal_mode = WAL')  # 使用WAL模式提高写入性能
        
        # 删除旧表
        conn.execute('DROP TABLE IF EXISTS excel_data')
        conn.execute('DROP TABLE IF EXISTS excel_columns')  # 新增列信息表
        
        # 创建列信息表
        conn.execute('''
            CREATE TABLE excel_columns (
                column_name TEXT PRIMARY KEY,
                column_order INTEGER
            )
        ''')
        
        # 创建主数据表
        conn.execute('''
            CREATE TABLE excel_data (
                record_id INTEGER,
                data TEXT,
                column_name TEXT,
                FOREIGN KEY(column_name) REFERENCES excel_columns(column_name),
                PRIMARY KEY (record_id, column_name)
            ) WITHOUT ROWID
        ''')
        
        # 优化索引
        conn.execute('CREATE INDEX idx_data ON excel_data(data) WHERE data IS NOT NULL')
        conn.execute('CREATE INDEX idx_record_col ON excel_data(record_id, column_name)')
        
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        print(f"初始化数据库错误: {e}")
        return False

def store_data_in_db(df):
    """将DataFrame存储到数据库"""
    try:
        conn = get_db_connection()
        if conn is None:
            raise Exception("无法连接到数据库")
        
        try:
            # 优化数据库设置
            conn.execute('PRAGMA synchronous = OFF')
            conn.execute('PRAGMA journal_mode = MEMORY')
            conn.execute('PRAGMA cache_size = -8000')
            conn.execute('PRAGMA temp_store = MEMORY')
            conn.execute('PRAGMA page_size = 4096')
            
            # 开始事务
            conn.execute('BEGIN TRANSACTION')
            
            # 存储列信息
            columns = list(df.columns)
            conn.executemany(
                'INSERT INTO excel_columns (column_name, column_order) VALUES (?, ?)',
                [(col, idx) for idx, col in enumerate(columns)]
            )
            
            # 预处理数据
            data_list = []
            batch_size = 10000  # 增加批处理大小
            
            # 使用numpy进行高效数据处理
            values = df.values
            for record_id, row in enumerate(values, 1):
                for col_idx, value in enumerate(row):
                    if pd.notna(value) and str(value).strip():  # 只存储非空值
                        data_list.append((
                            record_id,
                            str(value).strip(),
                            columns[col_idx]
                        ))
                        
                        if len(data_list) >= batch_size:
                            conn.executemany(
                                'INSERT INTO excel_data (record_id, data, column_name) VALUES (?, ?, ?)',
                                data_list
                            )
                            data_list = []
            
            # 插入剩余数据
            if data_list:
                conn.executemany(
                    'INSERT INTO excel_data (record_id, data, column_name) VALUES (?, ?, ?)',
                    data_list
                )
            
            # 提交事务
            conn.commit()
            return True
            
        except Exception as e:
            conn.rollback()
            raise e
        finally:
            # 恢复数据库设置
            conn.execute('PRAGMA synchronous = NORMAL')
            conn.execute('PRAGMA journal_mode = DELETE')
            conn.close()
    except Exception as e:
        print(f"存储数据错误: {e}")
        return False

@cache.cached(timeout=60, key_prefix='get_columns')
def get_db_columns():
    """获取数据库中的列名"""
    with sqlite3.connect(DB_PATH) as conn:
        cursor = conn.execute('SELECT DISTINCT column_name FROM excel_data')
        return [row[0] for row in cursor.fetchall()]

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': '没有上传文件'})
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '未选择文件'})
    
    if file and file.filename.endswith(('.xlsx', '.xls')):
        try:
            # 读取Excel文件
            df = pd.read_excel(
                file,
                engine='openpyxl',
                dtype=str
            )
            
            # 初始化数据库
            if not init_db():
                return jsonify({'error': '数据库初始化失败'})
            
            # 存储数据
            if not store_data_in_db(df):
                return jsonify({'error': '数据存储失败'})
            
            # 获取列名
            columns = list(df.columns)
            
            return jsonify({
                'success': '文件上传成功',
                'columns': columns,
                'total_rows': len(df)
            })
        except Exception as e:
            logging.error(f"文件处理错误: {str(e)}")
            return jsonify({'error': f'文件处理错误: {str(e)}'})
    else:
        return jsonify({'error': '请上传Excel文件'})

@app.route('/get_categories', methods=['POST'])
def get_categories():
    """获取指定列的分类值"""
    column = request.form.get('column')
    if not column:
        return jsonify({'error': '未选择分类列'})
    
    try:
        conn = get_db_connection()
        if conn is None:
            return jsonify({'error': '数据库连接失败'})
        
        try:
            # 获取指定列的所有唯一值
            cursor = conn.execute('''
                SELECT DISTINCT data 
                FROM excel_data 
                WHERE column_name = ? 
                AND data != ''
                ORDER BY data
            ''', (column,))
            
            categories = [row[0] for row in cursor.fetchall()]
            
            return jsonify({
                'success': True,
                'categories': categories,
                'column': column
            })
        finally:
            conn.close()
    except Exception as e:
        logging.error(f"获取分类值失败: {str(e)}")
        return jsonify({'error': f'获取分类值失败: {str(e)}'})

@app.route('/search', methods=['POST'])
def search():
    try:
        conn = get_db_connection()
        if conn is None:
            return jsonify({'error': '数据库连接失败'})
        
        # 优化查询性能设置
        conn.execute('PRAGMA temp_store = MEMORY')
        conn.execute('PRAGMA cache_size = -8000')
        conn.execute('PRAGMA mmap_size = 30000000000')
        
        keyword = request.form.get('keyword', '').strip()
        selected_columns = request.form.getlist('columns[]')
        category_column = request.form.get('category_column', '')
        category_value = request.form.get('category_value', '')
        page = int(request.form.get('page', 1))
        rows_per_page = 10
        
        try:
            # 获取列的原始顺序
            cursor = conn.execute('''
                SELECT column_name
                FROM excel_columns
                ORDER BY column_order
            ''')
            columns = [row[0] for row in cursor.fetchall()]
            
            # 构建基础查询条件
            where_conditions = []
            params = []
            
            # 添加分类筛选
            if category_column and category_value:
                where_conditions.append('''
                    record_id IN (
                        SELECT record_id FROM excel_data 
                        WHERE column_name = ? AND data = ?
                    )
                ''')
                params.extend([category_column, category_value])
            
            # 添加关键词搜索
            if keyword:
                keywords = [k.strip() for k in keyword.split() if k.strip()]
                if keywords:
                    keyword_conditions = []
                    if selected_columns:
                        for col in selected_columns:
                            for kw in keywords:
                                keyword_conditions.append('(column_name = ? AND data LIKE ?)')
                                params.extend([col, f'%{kw}%'])
                    else:
                        for kw in keywords:
                            keyword_conditions.append('data LIKE ?')
                            params.append(f'%{kw}%')
                    if keyword_conditions:
                        where_conditions.append(f"({' OR '.join(keyword_conditions)})")
            
            # 构建完整的WHERE子句
            where_clause = ' AND '.join(where_conditions) if where_conditions else '1=1'
            
            # 获取总记录数
            count_query = f'''
                SELECT COUNT(DISTINCT record_id)
                FROM excel_data
                WHERE {where_clause}
            '''
            cursor = conn.execute(count_query, params)
            total_rows = cursor.fetchone()[0]
            
            # 获取分页的记录ID
            record_query = f'''
                SELECT DISTINCT record_id
                FROM excel_data
                WHERE {where_clause}
                ORDER BY record_id
                LIMIT ? OFFSET ?
            '''
            page_params = params.copy()
            page_params.extend([rows_per_page, (page - 1) * rows_per_page])
            cursor = conn.execute(record_query, page_params)
            record_ids = [row[0] for row in cursor.fetchall()]
            
            if record_ids:
                # 获取完整记录数据
                placeholders = ','.join('?' * len(record_ids))
                data_query = f'''
                    SELECT e.record_id, e.column_name, e.data
                    FROM excel_data e
                    WHERE e.record_id IN ({placeholders})
                    ORDER BY e.record_id, (
                        SELECT column_order 
                        FROM excel_columns 
                        WHERE column_name = e.column_name
                    )
                '''
                cursor = conn.execute(data_query, record_ids)
                results = cursor.fetchall()
                
                # 使用字典整理数据
                records_dict = {}
                for record_id, col_name, value in results:
                    if record_id not in records_dict:
                        records_dict[record_id] = {col: '' for col in columns}
                    records_dict[record_id][col_name] = str(value)
                
                # 构建HTML表格
                html_parts = []
                html_parts.append('<table class="table table-striped table-hover">')
                
                # 表头
                html_parts.append('<thead><tr>')
                html_parts.extend(f'<th>{col}</th>' for col in columns)
                html_parts.append('</tr></thead>')
                
                # 数据行
                html_parts.append('<tbody>')
                for record_id in sorted(records_dict.keys()):
                    html_parts.append('<tr>')
                    html_parts.extend(f'<td>{records_dict[record_id][col]}</td>' for col in columns)
                    html_parts.append('</tr>')
                html_parts.append('</tbody></table>')
                
                return jsonify({
                    'success': ''.join(html_parts),
                    'total_pages': (total_rows + rows_per_page - 1) // rows_per_page,
                    'current_page': page,
                    'total_rows': total_rows
                })
            else:
                return jsonify({
                    'success': '<p>未找到匹配结果</p>',
                    'total_pages': 0,
                    'total_rows': 0
                })
        finally:
            conn.close()
    except Exception as e:
        print(f"搜索错误: {str(e)}")
        logging.error(f"搜索错误: {str(e)}")
        return jsonify({'error': f'搜索错误: {str(e)}'})

def init_app(app):
    """应用初始化函数"""
    with app.app_context():
        if not check_db_status():
            print("数据库连接测试失败")
            init_db()

@app.route('/export', methods=['POST'])
def export():
    """导出搜索结果为Excel文件"""
    try:
        conn = get_db_connection()
        if conn is None:
            return jsonify({'error': '数据库连接失败'})

        # 获取搜索参数
        keyword = request.form.get('keyword', '').strip()
        selected_columns = request.form.getlist('columns[]')
        category_column = request.form.get('category_column', '')
        category_value = request.form.get('category_value', '')

        try:
            # 获取列的原始顺序
            cursor = conn.execute('''
                SELECT column_name
                FROM excel_columns
                ORDER BY column_order
            ''')
            columns = [row[0] for row in cursor.fetchall()]

            # 构建基础查询条件
            where_conditions = []
            params = []

            # 添加分类筛选
            if category_column and category_value:
                where_conditions.append('''
                    record_id IN (
                        SELECT record_id FROM excel_data 
                        WHERE column_name = ? AND data = ?
                    )
                ''')
                params.extend([category_column, category_value])

            # 添加关键词搜索
            if keyword:
                keywords = [k.strip() for k in keyword.split() if k.strip()]
                if keywords:
                    keyword_conditions = []
                    if selected_columns:
                        for col in selected_columns:
                            for kw in keywords:
                                keyword_conditions.append('(column_name = ? AND data LIKE ?)')
                                params.extend([col, f'%{kw}%'])
                    else:
                        for kw in keywords:
                            keyword_conditions.append('data LIKE ?')
                            params.append(f'%{kw}%')
                    if keyword_conditions:
                        where_conditions.append(f"({' OR '.join(keyword_conditions)})")

            # 构建完整的WHERE子句
            where_clause = ' AND '.join(where_conditions) if where_conditions else '1=1'

            # 获取符合条件的record_id
            record_query = f'''
                SELECT DISTINCT record_id
                FROM excel_data
                WHERE {where_clause}
                ORDER BY record_id
            '''
            cursor = conn.execute(record_query, params)
            record_ids = [row[0] for row in cursor.fetchall()]

            if record_ids:
                # 获取完整记录数据
                placeholders = ','.join('?' * len(record_ids))
                data_query = f'''
                    SELECT e.record_id, e.column_name, e.data
                    FROM excel_data e
                    WHERE e.record_id IN ({placeholders})
                    ORDER BY e.record_id, (
                        SELECT column_order 
                        FROM excel_columns 
                        WHERE column_name = e.column_name
                    )
                '''
                cursor = conn.execute(data_query, record_ids)
                results = cursor.fetchall()

                # 使用字典整理数据
                records_dict = {}
                for record_id, col_name, value in results:
                    if record_id not in records_dict:
                        records_dict[record_id] = {col: '' for col in columns}
                    records_dict[record_id][col_name] = str(value)

                # 创建Excel工作簿
                wb = Workbook()
                ws = wb.active
                ws.title = '搜索结果'

                # 写入表头
                for col_idx, column in enumerate(columns, 1):
                    ws.cell(row=1, column=col_idx, value=column)

                # 写入数据
                for row_idx, record_id in enumerate(sorted(records_dict.keys()), 2):
                    for col_idx, column in enumerate(columns, 1):
                        ws.cell(row=row_idx, column=col_idx, value=records_dict[record_id][column])

                # 调整列宽
                for col_idx, column in enumerate(columns, 1):
                    ws.column_dimensions[get_column_letter(col_idx)].width = max(
                        len(column) + 2,
                        max((len(str(records_dict[rid][column])) for rid in records_dict), default=10) + 2
                    )

                # 保存到内存
                excel_file = io.BytesIO()
                wb.save(excel_file)
                excel_file.seek(0)

                # 设置时间戳文件名
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                filename = f'搜索结果_{timestamp}.xlsx'

                return send_file(
                    excel_file,
                    mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    as_attachment=True,
                    download_name=filename
                )
            else:
                return jsonify({'error': '没有找到匹配的记录'})
        finally:
            conn.close()
    except Exception as e:
        logging.error(f"导出错误: {str(e)}")
        return jsonify({'error': f'导出错误: {str(e)}'})

if __name__ == '__main__':
    init_app(app)  # 在启动应用前初始化
    app.run(host='0.0.0.0', port=5000, debug=True)
