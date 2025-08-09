# Excel 数据查询系统

![Python](https://img.shields.io/badge/Python-3.10-blue.svg)
![Flask](https://img.shields.io/badge/Flask-3.1.1-green.svg)
![License](https://img.shields.io/badge/license-MIT-blue.svg)

一个基于 Flask 的 Web 应用程序，用于上传 Excel 文件并进行高效的数据查询、筛选和导出。

## 功能特性

- 📤 **Excel 文件上传**：支持 .xlsx 和 .xls 格式的 Excel 文件上传
- 🔍 **多条件搜索**：支持关键词搜索和分类筛选
- 🧭 **列选择搜索**：可选择特定列进行搜索，提高查询效率
- 📊 **分页显示**：支持大数据量的分页展示
- 📥 **结果导出**：可将查询结果导出为 Excel 文件
- ⚡ **高性能查询**：使用 SQLite 数据库存储和查询数据，支持大数据量处理
- 🐳 **Docker 支持**：提供 Docker 部署方案，便于快速部署和运行

## 技术栈

- **后端**：Python 3.10, Flask 3.1.1
- **前端**：HTML5, Bootstrap 5, jQuery, Select2
- **数据处理**：Pandas 2.3.1, NumPy 2.2.6, OpenPyXL 3.1.5
- **数据库**：SQLite
- **缓存**：Flask-Caching 2.3.1
- **容器化**：Docker, Docker Compose

## 安装和运行

### 方法一：直接运行（需要 Python 环境）

1. 克隆项目：
   ```bash
   git clone https://github.com/wangfeiwest/excel-query-app.git
   cd excel-query-app
   ```

2. 安装依赖：
   ```bash
   pip install -r requirements.txt
   ```

3. 运行应用：
   ```bash
   python 数据查询小程序.py
   ```

4. 访问应用：打开浏览器访问 `http://localhost:5000`

### 方法二：使用 Docker（推荐）

1. 确保已安装 Docker 和 Docker Compose

2. 克隆项目：
   ```bash
   git clone https://github.com/wangfeiwest/excel-query-app.git
   cd excel-query-app
   ```

3. 构建并启动容器：
   ```bash
   docker-compose up -d
   ```

4. 访问应用：打开浏览器访问 `http://localhost:5000`

5. 停止容器：
   ```bash
   docker-compose down
   ```

## 使用说明

1. **上传文件**：
   - 点击"上传Excel文件"区域选择并上传 Excel 文件
   - 上传成功后会显示文件的列信息

2. **数据查询**：
   - **分类筛选**：选择分类列和分类值进行筛选
   - **关键词搜索**：在搜索框中输入关键词进行搜索
   - **列选择**：选择特定列进行搜索（可多选）
   - 点击"搜索"按钮执行查询

3. **查看结果**：
   - 查询结果会以表格形式显示
   - 支持分页浏览大数据量

4. **导出数据**：
   - 点击"导出搜索结果"按钮将当前查询结果导出为 Excel 文件

## 项目结构

```
excel-query-app/
├── 数据查询小程序.py      # 主应用文件
├── requirements.txt       # Python 依赖
├── Dockerfile             # Docker 配置
├── docker-compose.yml     # Docker Compose 配置
├── templates/
│   ├── index.html         # 主页面模板
│   └── app.py             # Flask 应用配置
├── uploads/               # 上传文件存储目录
├── data.db                # SQLite 数据库文件
├── app.log                # 应用日志文件
└── README.md              # 项目说明文档
```

## 开发说明

### 数据库优化

项目采用了多种数据库优化技术：
- 使用 SQLite 的 WAL 模式提高写入性能
- 合理的索引设计提高查询效率
- 内存映射和缓存设置优化性能
- 批量插入减少数据库操作次数

### 性能优化

- 使用 Flask-Caching 缓存常用数据
- 前端使用防抖技术优化搜索体验
- 后端使用高效的 Pandas 进行数据处理
- 数据库查询优化减少响应时间

## 贡献

欢迎提交 Issue 和 Pull Request 来改进这个项目。

## 许可证

本项目采用 MIT 许可证，详情请见 [LICENSE](LICENSE) 文件。

## 联系方式

如有任何问题或建议，请联系项目维护者。
