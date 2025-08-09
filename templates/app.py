from flask import Flask, request, jsonify, render_template, send_file
import pandas as pd
import os
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max-limit

# 确保上传目录存在
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# 全局变量存储当前的DataFrame
current_df = None
ROWS_PER_PAGE = 20

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    global current_df
    
    if 'file' not in request.files:
        return jsonify({'error': '没有文件被上传'})
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '没有选择文件'})
    
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'error': '只支持Excel文件格式(.xlsx, .xls)'})
    
    try:
        # 保存文件
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        # 读取Excel文件
        current_df = pd.read_excel(filepath)
        
        # 返回列名列表
        columns = current_df.columns.tolist()
        
        return jsonify({
            'success': '文件上传成功',
            'columns': columns
        })
    except Exception as e:
        return jsonify({'error': f'处理文件时出错: {str(e)}'})

@app.route('/get_categories', methods=['POST'])
def get_categories():
    global current_df
    
    if current_df is None:
        return jsonify({'error': '请先上传Excel文件'})
    
    column = request.form.get('column')
    if not column:
        return jsonify({'error': '未指定分类列'})
    
    try:
        categories = current_df[column].dropna().unique().tolist()
        return jsonify({
            'success': True,
            'categories': categories
        })
    except Exception as e:
        return jsonify({'error': f'获取分类值时出错: {str(e)}'})

@app.route('/search', methods=['POST'])
def search():
    global current_df
    
    if current_df is None:
        return jsonify({'error': '请先上传Excel文件'})
    
    try:
        # 获取搜索参数
        keyword = request.form.get('keyword', '').strip()
        selected_columns = request.form.getlist('columns[]')
        category_column = request.form.get('category_column')
        category_value = request.form.get('category_value')
        page = int(request.form.get('page', 1))
        
        # 复制DataFrame进行搜索
        result_df = current_df.copy()
        
        # 应用分类筛选
        if category_column and category_value:
            result_df = result_df[result_df[category_column] == category_value]
        
        # 应用关键词搜索
        if keyword:
            if selected_columns:
                # 在选定列中搜索
                mask = pd.DataFrame(False, index=result_df.index, columns=[1])
                for col in selected_columns:
                    mask = mask | result_df[col].astype(str).str.contains(keyword, case=False, na=False)
                result_df = result_df[mask[1]]
            else:
                # 在所有列中搜索
                mask = pd.DataFrame(False, index=result_df.index, columns=[1])
                for col in result_df.columns:
                    mask = mask | result_df[col].astype(str).str.contains(keyword, case=False, na=False)
                result_df = result_df[mask[1]]
        
        # 计算总行数和总页数
        total_rows = len(result_df)
        total_pages = (total_rows + ROWS_PER_PAGE - 1) // ROWS_PER_PAGE
        
        # 分页
        start_idx = (page - 1) * ROWS_PER_PAGE
        end_idx = start_idx + ROWS_PER_PAGE
        page_df = result_df.iloc[start_idx:end_idx]
        
        # 生成HTML表格
        table_html = '''
        <table class="table table-striped">
            <thead>
                <tr>
                    {}
                </tr>
            </thead>
            <tbody>
                {}
            </tbody>
        </table>
        '''.format(
            ''.join(f'<th>{col}</th>' for col in page_df.columns),
            ''.join(
                '<tr>{}</tr>'.format(
                    ''.join(f'<td>{str(val)}</td>' for val in row)
                ) for _, row in page_df.iterrows()
            )
        )
        
        return jsonify({
            'success': table_html,
            'total_pages': total_pages,
            'current_page': page,
            'total_rows': total_rows
        })
        
    except Exception as e:
        return jsonify({'error': f'搜索时出错: {str(e)}'})

@app.route('/export', methods=['POST'])
def export():
    global current_df
    
    if current_df is None:
        return jsonify({'error': '请先上传Excel文件'})
    
    try:
        # 获取搜索参数
        keyword = request.form.get('keyword', '').strip()
        selected_columns = request.form.getlist('columns[]')
        category_column = request.form.get('category_column')
        category_value = request.form.get('category_value')
        
        # 复制DataFrame进行搜索
        result_df = current_df.copy()
        
        # 应用分类筛选
        if category_column and category_value:
            result_df = result_df[result_df[category_column] == category_value]
        
        # 应用关键词搜索
        if keyword:
            if selected_columns:
                mask = pd.DataFrame(False, index=result_df.index, columns=[1])
                for col in selected_columns:
                    mask = mask | result_df[col].astype(str).str.contains(keyword, case=False, na=False)
                result_df = result_df[mask[1]]
            else:
                mask = pd.DataFrame(False, index=result_df.index, columns=[1])
                for col in result_df.columns:
                    mask = mask | result_df[col].astype(str).str.contains(keyword, case=False, na=False)
                result_df = result_df[mask[1]]
        
        # 导出到临时Excel文件
        export_path = os.path.join(app.config['UPLOAD_FOLDER'], 'export_result.xlsx')
        result_df.to_excel(export_path, index=False)
        
        return send_file(
            export_path,
            as_attachment=True,
            download_name='搜索结果.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        return jsonify({'error': f'导出时出错: {str(e)}'})

if __name__ == '__main__':
    app.run(debug=True) 