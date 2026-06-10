# 医疗行业研报智能助手

[![Python](https://img.shields.io/badge/Python-3.9+-blue.svg)](https://www.python.org/)
[![Flask](https://img.shields.io/badge/Flask-3.0+-green.svg)](https://flask.palletsprojects.com/)
[![LangChain](https://img.shields.io/badge/LangChain-0.1+-orange.svg)](https://www.langchain.com/)

> 基于 RAG（检索增强生成）架构的医疗行业研报智能分析系统

## 📋 项目简介

一个面向医疗行业的**智能文档问答系统**。用户上传医疗研报 PDF/DOCX 后，系统自动解析文档内容、建立向量索引，然后用户可以用自然语言提问，系统结合检索到的文档内容和 LLM 能力给出专业回答。

## 🏗️ 系统架构

```
用户 → Flask Web 前端 (index.html)
              ↓
        Flask API (app.py)
              ↓
    ┌─────────┼──────────┐
    ↓         ↓          ↓
文档解析   向量检索    LLM Agent
(PDF/DOCX) (TF-IDF)  (ChatOpenAI)
    ↓         ↓          ↓
document_parser  vector_store   main.py
    ↓         ↓          ↓
    └─────────┼──────────┘
              ↓
         工具调用
         (计算器、天气、时间等)
```

## 🎯 核心功能

- **文档智能解析**：支持 PDF、DOCX、TXT 格式，自动提取文本内容
- **向量语义检索**：基于 TF-IDF 的文档向量化 + 相似度搜索
- **LLM 对话**：接入大语言模型（智谱 GLM-5 / OpenAI），理解问题并生成回答
- **工具调用 Agent**：LLM 可自动调用计算器、天气查询、时间查询等工具
- **Web 交互界面**：简洁的聊天式界面，支持文档上传和在线问答

## 🖼️ 界面截图

> 运行 `python app.py` 后在浏览器访问 `http://localhost:5000`

## 📂 项目结构

```
├── app.py                  # Flask Web 应用入口
├── main.py                 # 命令行 Agent（终端交互）
├── config.py               # 配置管理（API Key、模型参数）
├── document_parser.py      # 文档解析器（PDF/DOCX/TXT）
├── vector_store.py         # 向量存储与检索（TF-IDF + FAISS）
├── tools.py                # Agent 工具集（计算器、天气、时间）
├── generate_report.py      # 批量报告生成
├── requirements.txt        # 依赖清单
├── frontend/
│   └── index.html          # Web 聊天界面
├── day1.py / day2.py       # 开发过程中的原型脚本
├── my_math.py              # 数学工具函数
└── test_vector_store.py    # 向量存储单元测试
```

## 🚀 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 配置 API Key

在项目根目录创建 `.env` 文件：

```
API_KEY=你的API密钥
MODEL=glm-5
BASE_URL=https://open.bigmodel.cn/api/paas/v4/
TEMPERATURE=0.7
```

> 支持所有兼容 OpenAI API 格式的 LLM 服务（智谱 GLM、DeepSeek、通义千问等）

### 3. 运行

**Web 模式**：
```bash
python app.py
# 浏览器访问 http://localhost:5000
```

**命令行模式**：
```bash
python main.py
# 输入 add_doc <文件路径> 上传文档
# 输入问题即可获取回答
```

## 🛠️ 技术栈

| 技术 | 用途 |
|------|------|
| **Flask** | Web 应用框架 |
| **LangChain** | LLM 应用编排框架 |
| **ChatOpenAI** | LLM 接口（兼容多平台） |
| **FAISS** | 向量相似度检索 |
| **scikit-learn** | TF-IDF 文本向量化 |
| **PyPDF2 / python-docx** | 文档解析 |
| **智谱 GLM-5** | 大语言模型（可替换） |

## 🧪 测试

```bash
python test_vector_store.py
```

## 👤 作者

- **罗楠** - 西南医科大学 生物医学工程专业
- GitHub: [@nan2342](https://github.com/nan2342)
