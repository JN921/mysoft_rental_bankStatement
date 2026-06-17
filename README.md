# 银行流水转换工具

将中国建设银行 PDF 银行流水转换为 Excel 导入模板格式。

## 快速启动

### 方式一：Docker 运行（推荐）

```bash
# 构建并启动
docker-compose up -d

# 打开浏览器访问
# http://localhost:8000
```

### 方式二：本地 Python 运行

```bash
# 安装依赖
pip install -r requirements.txt

# 启动服务
python app/main.py

# 访问 http://localhost:8000
```

### 方式三：单次命令行转换

```bash
python app/parser.py "你的银行流水.pdf"
```

## 使用说明

1. 打开浏览器访问 Web 页面
2. 上传建行 PDF 银行流水文件
3. 系统自动解析并生成 Excel 导入模板
4. 下载转换结果

## 技术栈

- 后端: Python FastAPI
- PDF解析: pdfminer.six
- Excel生成: openpyxl
- 容器化: Docker + docker-compose
