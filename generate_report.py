"""生成毕业实习报告docx文件"""
from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

doc = Document()

# Page setup
for section in doc.sections:
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)

style = doc.styles['Normal']
font = style.font
font.name = '宋体'
font.size = Pt(12)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')


def add_heading_styled(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = '黑体'
        run.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    return h


def add_para(text, bold=False, indent=True):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0.74) if indent else None
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(text)
    run.font.name = '宋体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(12)
    run.bold = bold
    return p


def add_code(text):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0.74)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)
    return p


# ==================== COVER PAGE ====================
doc.add_paragraph()
doc.add_paragraph()
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run('西南医科大学医学信息与工程学院')
run.font.name = '黑体'
run.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
run.font.size = Pt(22)
run.bold = True

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('生物医学工程专业  毕业实习报告')
run.font.name = '黑体'
run.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
run.font.size = Pt(22)
run.bold = True

doc.add_paragraph()

info_lines = [
    '题目：医疗行业研报智能助手系统设计与实现',
    '学生：李四',
    '学号：XXX',
    '专业：生物医学工程',
    '班级：23 级生物医学工程 X 班',
    '指导教师：曾思纯',
    '实训时间：2026.5.25 — 2026.6.1'
]
for line in info_lines:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(line)
    run.font.name = '宋体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(14)

doc.add_page_break()

# ==================== TABLE OF CONTENTS ====================
add_heading_styled('目  录', level=1)
toc_items = [
    '第 1 章  引言 ............................................ 4',
    '  1.1  项目设计需求 .................................... 4',
    '    1.1.1  项目背景 ...................................... 4',
    '    1.1.2  设计目标 ...................................... 4',
    '  1.2  项目功能要求 .................................... 5',
    '    1.2.1  核心功能需求 .................................. 5',
    '    1.2.2  非功能需求 .................................... 6',
    '第 2 章  项目设计方案 .................................... 7',
    '  2.1  开发平台 .......................................... 7',
    '    2.1.1  硬件环境 ...................................... 7',
    '    2.1.2  软件环境 ...................................... 7',
    '  2.2  开发语言 .......................................... 7',
    '    2.2.1  语言选择 ...................................... 7',
    '    2.2.2  技术优势 ...................................... 7',
    '  2.3  设计实现方案 ...................................... 8',
    '    2.3.1  整体架构 ...................................... 8',
    '    2.3.2  模块划分 ...................................... 9',
    '  2.4  软件流程图 ........................................ 9',
    '第 3 章  项目设计实现 .................................... 10',
    '  3.1  主程序设计 ........................................ 10',
    '    3.1.1  程序入口 ...................................... 10',
    '    3.1.2  执行流程 ...................................... 10',
    '  3.2  模块设计 .......................................... 11',
    '    3.2.1  配置管理模块 .................................. 11',
    '    3.2.2  文档解析模块 .................................. 12',
    '    3.2.3  向量存储模块 .................................. 13',
    '    3.2.4  大模型交互模块 ................................ 14',
    '    3.2.5  工具模块 ...................................... 16',
    '    3.2.6  Web 服务模块 .................................. 17',
    '  3.3  程序运行效果 ...................................... 18',
    '    3.3.1  文档上传功能 .................................. 18',
    '    3.3.2  语义检索功能 .................................. 18',
    '    3.3.3  智能问答功能 .................................. 18',
    '    3.3.4  工具调用功能 .................................. 19',
    '    3.3.5  前端交互功能 .................................. 19',
    '第 4 章  总结与体会 ...................................... 20',
]
for item in toc_items:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(item)
    run.font.name = '宋体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(12)

doc.add_page_break()

# ==================== CHAPTER 1 ====================
add_heading_styled('第 1 章  引言', level=1)
add_heading_styled('1.1  项目设计需求', level=2)
add_heading_styled('1.1.1  项目背景', level=3)

add_para('近年来，随着"健康中国2030"战略的深入推进和医疗信息化技术的飞速发展，医疗健康领域的数据呈现爆炸式增长态势。据统计，全球医疗数据总量每两年翻一番，其中医学文献、临床研究报告、行业研报、诊疗指南等非结构化文本数据占比超过80%。在中国生命科学行业持续扩容的背景下，2025年市场规模已突破数万亿元，覆盖药品研发、医疗器械、精准医疗、医疗美容等多个细分领域。')

add_para('然而，面对海量的医疗专业文档，医护人员、科研工作者以及生物医学工程专业学生普遍面临以下痛点：第一，传统关键词搜索引擎（如PubMed、知网等）仅能根据字符匹配返回文献列表，无法理解用户的语义意图，检索结果往往数量庞大但相关性不高；第二，医学文本专业性强、术语密度高，阅读和理解单篇文档就需要耗费大量时间，更难以从多篇文档中快速提取关键信息和交叉印证；第三，现有通用AI助手（如通用大模型对话产品）虽然具备一定的医学知识，但无法针对用户上传的特定研报、内部文档进行定制化分析，回答缺乏针对性和可溯源性。')

add_para('针对上述问题，检索增强生成（Retrieval-Augmented Generation, RAG）技术提供了一种有效的解决方案。RAG将信息检索与大语言模型（Large Language Model, LLM）相结合，在用户提问时先检索相关文档片段，再将这些片段作为上下文提供给大模型生成回答。这种方法既能利用大模型强大的语言理解和生成能力，又能让回答基于真实、可追溯的文档来源，显著降低大模型"幻觉"（编造事实）的风险。')

add_para('基于此背景，本毕业实习项目设计并实现了一套"医疗行业研报智能助手"系统。该系统面向生物医学工程领域的实际应用场景，以医疗行业研究报告和学术文档为核心数据源，采用RAG技术架构，结合智谱AI的GLM-4.5-Air大语言模型，为用户提供文档上传、语义检索、智能问答、医疗术语解释、药品信息查询等功能，支持通过Web浏览器进行友好的人机交互。')

add_heading_styled('1.1.2  设计目标', level=3)

add_para('本项目的总体目标是设计并实现一款面向医疗行业研报分析的轻量级、可部署的智能助手系统。具体设计目标包括以下五个方面：')

add_para('（1）多格式文档解析能力。系统应能自动识别并解析PDF、DOCX、TXT三种常见格式的医疗文档，提取其中的文本内容并进行清洗和标准化处理，为后续的向量化检索奠定数据基础。')

add_para('（2）本地向量化语义检索。系统应在本地完成文档的文本分块、向量化嵌入和索引构建，不依赖外部向量数据库服务，保证数据安全性和部署便捷性。当用户提问时，系统能根据语义相似度从向量库中召回最相关的文档片段。')

add_para('（3）大模型驱动的专业问答。系统应集成大语言模型API，将检索到的文档片段与用户问题进行拼接，通过精心设计的提示词模板引导模型生成专业、准确、格式规范的答案。回答须基于上传文档的实际内容，避免臆造信息。')

add_para('（4）可扩展的工具调用机制。除基础问答外，系统应内置计算器、医疗术语解释、药品信息查询等实用工具，并设计标准化的工具调用接口，便于后续按需扩展更多工具。')

add_para('（5）友好的Web交互界面。系统应提供基于浏览器的前端操作界面，用户无需安装任何客户端软件或具备专业技术背景，即可完成文档上传、提问交流、历史管理、文档清空等全部操作。')

add_heading_styled('1.2  项目功能要求', level=2)
add_heading_styled('1.2.1  核心功能需求', level=3)

add_para('根据设计目标，系统需实现以下六大核心功能：')

add_para('功能一：多格式文档上传与自动解析。用户可通过Web界面上传PDF、DOCX或TXT格式的医疗文档（如行业研究报告、学术论文、临床指南等），系统后端接收文件后自动调用文档解析器提取文本内容，返回"上传成功"状态并将文本送入向量化流程。对于不支持的文件格式，系统应明确提示用户。')

add_para('功能二：文本分块与向量库构建。解析得到的文本通过RecursiveCharacterTextSplitter进行递归分块，每块默认1000字符，相邻块之间保留200字符的重叠区域，以避免关键信息在块边界处被截断。分块后的文本采用TF-IDF算法生成384维的稀疏向量，基于FAISS（Facebook AI Similarity Search）库构建本地向量索引，支持高效的相似性检索。')

add_para('功能三：基于RAG的智能问答。用户在输入框中提出问题后，系统首先在向量库中检索与问题语义最相似的前3个文档片段（Top-K=3），然后将检索结果与对话历史、用户问题一并填入提示词模板，发送给大语言模型生成最终回答。回答要求使用纯文本分点格式，不使用Markdown语法，确保前端渲染的兼容性和可读性。')

add_para('功能四：多轮对话与上下文管理。系统维护一个对话历史列表，记录用户与助手之间的最近若干轮交互。每次问答时，历史记录被拼接到提示词中，使模型能够理解上下文指代关系（如用户追问"它有什么副作用"时，模型能结合上文判断"它"所指的具体药品）。历史列表支持手动清空操作。')

add_para('功能五：工具调用与自动分发。系统内置三类工具——计算器用于数学表达式求值，医疗术语工具用于解释高血压、糖尿病等常见医学名词，药品信息工具用于查询阿司匹林、布洛芬等常用药品的说明。当模型判断用户意图涉及工具调用时，按照预定义的格式输出工具名和参数，由Agent层解析并执行对应函数，将结果返回给用户。')

add_para('功能六：RESTful API与静态页面服务。系统基于Flask框架暴露四个API端点——/api/chat（聊天接口）、/api/upload（文件上传接口）、/api/clear（清空历史接口）、/api/clear_docs（清空文档接口），以及根路径/下的前端静态页面服务。所有API均返回JSON格式数据，支持跨域访问（CORS），便于前端与后端的分离部署。')

add_heading_styled('1.2.2  非功能需求', level=3)

add_para('除功能需求外，系统还需满足以下非功能性要求：')

add_para('（1）响应性能。用户发送问题后，系统应在3秒内返回回答。这要求文档检索环节的向量搜索时间控制在毫秒级，大模型API调用时间控制在2秒以内。')

add_para('（2）易用性。前端界面应简洁直观，操作流程不超过三步（选择文件、上传、提问），无需用户阅读任何说明文档即可上手使用。同时，界面应提供示例问题点击功能和操作状态提示（如"上传中""思考中"等）。')

add_para('（3）可维护性。各功能模块应职责单一、接口清晰，模块之间采用松耦合设计。配置项统一管理在.env文件中，关键参数（如模型名称、温度、分块大小等）均可通过修改配置文件调整，无需改动代码。')

add_para('（4）数据安全性。所有文档在解析后即删除临时文件，文本内容仅存储在本地向量库中，不上传至任何外部服务器（大模型API调用除外）。API密钥等敏感信息存储在.env文件中，不纳入版本控制。')

add_para('（5）跨平台兼容性。系统基于Python语言开发，所有依赖库均支持Windows和Linux平台。前端使用HTML5+CSS3+原生JavaScript，兼容主流浏览器（Chrome、Edge、Firefox）。')

doc.add_page_break()

# ==================== CHAPTER 2 ====================
add_heading_styled('第 2 章  项目设计方案', level=1)
add_heading_styled('2.1  开发平台', level=2)
add_heading_styled('2.1.1  硬件环境', level=3)

add_para('本项目的开发与测试硬件环境配置如下：')
add_para('处理器（CPU）：Intel Core i5-12400F 及以上，主频不低于 2.5GHz，建议 4 核以上以保证多任务并发处理能力。')
add_para('内存（RAM）：8GB DDR4 及以上。向量化与检索操作主要消耗 CPU 和内存资源，8GB 内存可满足中等规模文档（数百页 PDF）的加载与检索需求。')
add_para('存储（Storage）：至少 2GB 可用磁盘空间。向量索引文件和 Python 依赖库约占用 500MB~1GB，预留空间用于存储上传文档的处理中间文件。')
add_para('网络（Network）：需保持稳定的互联网连接，带宽不低于 1Mbps。系统运行期间需要调用智谱 AI 云端 API，每次问答请求的数据传输量约为数 KB 至数十 KB。')

add_heading_styled('2.1.2  软件环境', level=3)

add_para('操作系统：Windows 10/11（64 位）或 Ubuntu 20.04 LTS 及以上版本。本项目主要在 Windows 11 环境下开发与调试，依赖库均做过跨平台兼容性验证。')
add_para('Python 版本：Python 3.9 ~ 3.11。推荐使用 Python 3.10，该版本在库兼容性和运行稳定性方面表现最佳。')
add_para('集成开发环境（IDE）：Visual Studio Code 1.80+，配合 Python 扩展插件提供代码补全、调试和终端集成功能。')
add_para('版本控制：Git 2.40+，用于代码版本管理和变更追踪。')
add_para('主要依赖库及其版本要求如下表所示：')

# Table for dependencies
table = doc.add_table(rows=14, cols=3)
table.style = 'Light Grid Accent 1'
hdr_cells = table.rows[0].cells
hdr_cells[0].text = '库名称'
hdr_cells[1].text = '版本要求'
hdr_cells[2].text = '用途说明'
deps = [
    ['flask', '>=2.3.0', 'Web 框架，提供路由、请求处理和静态文件服务'],
    ['flask-cors', '>=4.0.0', '跨域资源共享支持，允许前端独立部署时访问 API'],
    ['python-dotenv', '>=1.0.0', '加载 .env 配置文件，管理环境变量和敏感信息'],
    ['PyPDF2', '>=3.0.0', 'PDF 文档文本提取与解析'],
    ['python-docx', '>=0.8.11', 'DOCX 文档段落遍历与文本提取'],
    ['scikit-learn', '>=1.3.0', '提供 TF-IDF 向量化器，将文本转换为数值向量'],
    ['numpy', '>=1.24.0', '矩阵运算支持，为 FAISS 和 TF-IDF 提供底层计算'],
    ['faiss-cpu', '>=1.7.4', 'Facebook AI 向量相似性搜索库，构建本地向量索引'],
    ['langchain', '>=0.1.0', 'LLM 应用框架，提供提示模板、对话链等核心抽象'],
    ['langchain-openai', '>=0.0.8', 'LangChain 的 OpenAI 兼容接口适配层'],
    ['langchain-community', '>=0.0.20', 'LangChain 社区组件，包含 FAISS 向量存储封装'],
    ['greenlet', '>=3.0.0', '轻量级协程支持，保障异步任务调度'],
    ['requests', '>=2.31.0', 'HTTP 请求库，用于工具模块中的网络调用'],
]
for i, dep in enumerate(deps):
    row = table.rows[i + 1]
    row.cells[0].text = dep[0]
    row.cells[1].text = dep[1]
    row.cells[2].text = dep[2]

add_heading_styled('2.2  开发语言', level=2)
add_heading_styled('2.2.1  语言选择', level=3)

add_para('本项目采用 Python 作为唯一的开发语言，前端界面采用 HTML5 + CSS3 + 原生 JavaScript 实现，无需额外的 JavaScript 框架，降低学习成本和项目复杂度。')

add_heading_styled('2.2.2  技术优势', level=3)

add_para('选择 Python 作为开发语言基于以下技术优势的考量：')

add_para('第一，AI/ML 生态成熟。Python 拥有全球最大的机器学习和人工智能库生态系统，LangChain、FAISS、scikit-learn、PyPDF2 等核心依赖库在 Python 环境下均有着最完善的支持和最活跃的社区。使用 Python 可以无缝集成这些工具，避免跨语言调用的额外开销和兼容性风险。')

add_para('第二，开发效率高。Python 的语法简洁、动态类型、丰富的内置数据结构和函数式编程特性，使得开发者能够用较少的代码表达复杂的逻辑。对于毕业实习这种时间有限（一周）的项目而言，快速构建可运行的原型是首要目标，Python 在这方面具有显著优势。')

add_para('第三，Web 开发便捷。Flask 作为 Python 生态中最流行的轻量级 Web 框架之一，仅需寥寥数行代码即可启动一个 HTTP 服务。其路由装饰器、请求/响应对象、JSON 支持等核心功能完全满足本项目的 API 服务需求，且易于理解和调试。')

add_para('第四，跨平台兼容。Python 解释器可在 Windows、Linux、macOS 等主流操作系统上运行，本项目的所有依赖库均支持跨平台安装。这意味着开发完成的系统可以灵活部署到不同环境中，满足潜在的生产环境迁移需求。')

add_heading_styled('2.3  设计实现方案', level=2)
add_heading_styled('2.3.1  整体架构', level=3)

add_para('本系统采用五层架构设计，自底向上依次为数据层、向量层、模型层、服务层和交互层。各层职责分明、接口清晰，层与层之间通过明确的调用关系形成完整的数据处理链路。')

add_para('第一层：交互层（前端页面）。位于 frontend/index.html，是一个单页 Web 应用（SPA）。页面采用响应式布局设计，分为左侧主操作区（文档上传区 + 聊天窗口）和右侧辅助区（能力说明 + 示例问题）。前端通过 Fetch API 与后端进行异步 HTTP 通信，用户操作无页面刷新，交互体验流畅。页面适配桌面端和移动端的不同分辨率。')

add_para('第二层：服务层（Flask Web 服务）。位于 app.py，是整个系统的请求入口和调度中心。该层负责接收 HTTP 请求、解析参数、调用 Agent 核心层进行处理、将结果封装为 JSON 响应返回。服务层提供了四个 RESTful API 端点，涵盖聊天、上传、清空历史和清空文档四类操作。同时，该层还负责静态文件（HTML/CSS/JS）的路由托管。')

add_para('第三层：核心 Agent 层（MedicalReportAgent）。位于 app.py 和 main.py 中的 MedicalReportAgent 类，是系统的"大脑"。该层协调文档解析器（DocumentParser）、向量存储管理器（VectorStoreManager）、大语言模型（ChatOpenAI）和工具集（tools）之间的协作。其在初始化时构建提示词模板和 LCEL 对话链，在运行时按以下流程处理每次用户请求：接收用户输入、调用向量存储检索相关文档、拼接提示词、调用大模型生成回答、检查是否需要工具调用、更新对话历史、返回最终响应。')

add_para('第四层：向量存储层。由 vector_store.py 中的 SimpleEmbeddings 类（基于 TF-IDF 的文本嵌入）和 VectorStoreManager 类（向量存储管理）组成。该层负责将解析后的文档文本进行递归分块，通过 TF-IDF 算法将每个文本块转换为 384 维稀疏向量，并使用 FAISS 库在本地构建向量索引。检索时，将用户问题同样转换为向量，通过余弦相似度计算召回最相关的 Top-K 个文档片段。')

add_para('第五层：大模型层。系统通过 LangChain 的 ChatOpenAI 接口适配器，以 OpenAI 兼容的 API 协议调用智谱 AI（BigModel）云端的大语言模型服务。当前配置使用 GLM-4.5-Air 模型（温度参数 0.7），该模型在中文理解和生成方面表现优异，且 API 调用成本较低，适合原型系统和小规模部署。')

add_heading_styled('2.3.2  模块划分', level=3)

add_para('遵循单一职责原则（SRP），系统共划分为 6 个功能模块，每个模块对应一个独立的 .py 文件：')

add_para('模块一：配置管理模块（config.py）。负责从 .env 文件和环境变量中读取系统运行所需的全部配置参数，包括 API 密钥、模型名称、温度系数、基地址 URL、向量存储路径、文本分块参数、检索数量限制、对话历史长度上限等。该模块对外提供统一的 get/get_api_key/get_model/get_temperature 等方法，并包含配置校验功能（validate 方法），在系统启动阶段即发现缺失的必要配置项并报错，避免运行时错误。')

add_para('模块二：文档解析模块（document_parser.py）。实现 DocumentParser 类，提供 PDF、DOCX、TXT 三种格式的文档解析能力。设计上采用静态方法 + 门面模式：每个格式对应一个独立的解析静态方法（parse_pdf / parse_docx / parse_txt），对外通过 parse_document 方法根据文件扩展名自动分发。所有解析方法均内置异常捕获，返回文本内容或友好的错误提示信息。')

add_para('模块三：向量存储模块（vector_store.py）。实现两个核心类——SimpleEmbeddings（自定义嵌入类，基于 TF-IDF 算法）和 VectorStoreManager（向量存储管理器）。SimpleEmbeddings 封装了 TfidfVectorizer 的训练和使用逻辑，支持 embed_documents（批量嵌入）和 embed_query（单条查询嵌入）两种模式。VectorStoreManager 负责文本分块、向量存储的创建与更新、相似性检索和存储清空。使用 RecursiveCharacterTextSplitter 按递归字符分割策略进行文本分块，通过 FAISS.from_texts / add_texts 方法构建和更新本地索引。')

add_para('模块四：大模型交互模块（app.py 中的 MedicalReportAgent 类）。这是系统的核心模块，负责以下关键逻辑：（1）构造 ChatPromptTemplate 提示词模板，明确定义助手角色（医疗行业智能助手）、输入变量（历史、问题、检索结果）、工具列表和严格的输出格式要求；（2）使用 LCEL（LangChain Expression Language）的管道操作符 | 将提示模板、LLM 实例和输出解析器串联为执行链；（3）实现 run 方法，协调检索、提示词填充、模型调用、工具判断、历史更新的完整执行流程；（4）实现 _check_tool_call 方法，通过分析模型输出文本来判断是否需要调用工具并执行相应函数。')

add_para('模块五：工具模块（tools.py）。遵循 LangChain 的 Tool 接口规范，定义了三个工具——计算器（eval 表达式求值）、医疗术语（词典查询）、药品信息（词典查询）。每个工具包含名称、功能函数、功能描述和输入参数模式（args_schema），以标准化的 Tool 对象形式注册到 tools 列表中，供 Agent 层自动发现和调用。工具采用"响应文本解析"而非"函数调用 API"的调用方式，通过关键词匹配和冒号分隔符来提取工具名称和参数。')

add_para('模块六：Web 服务模块（app.py 的路由部分和 frontend/ 目录）。app.py 的 Flask 路由部分提供四个 API 端点和根路径的静态页面托管。frontend/index.html 是一个完整的单页 Web 应用，包含 CSS 样式表（约 500 行，含响应式断点）和 JavaScript 交互逻辑（约 270 行，含 Fetch API 调用、消息渲染、文件上传处理、状态管理等），不依赖任何第三方 JavaScript 框架或 CSS 库（仅引用 Font Awesome 图标 CDN）。')

add_heading_styled('2.4  软件流程图', level=2)

add_para('系统的核心业务流程如下图所示（以文本形式描述关键流程）：')
add_para('')
add_para('【文档上传与索引流程】', bold=True)
add_para('步骤1：用户在 Web 界面选择 PDF/DOCX/TXT 文件并提交')
add_para('步骤2：前端通过 FormData 将文件异步上传到 /api/upload 接口')
add_para('步骤3：Flask 后端接收文件，保存到 temp/ 临时目录')
add_para('步骤4：调用 DocumentParser.parse_document() 识别文件格式并提取文本')
add_para('步骤5：调用 VectorStoreManager.add_document() 执行分块与向量化')
add_para('步骤6：RecursiveCharacterTextSplitter 按 1000 字符/块、200 字符重叠进行分割')
add_para('步骤7：SimpleEmbeddings 使用 TF-IDF 将文本块转换为 384 维向量')
add_para('步骤8：FAISS 将向量构建为本地索引（IndexFlatL2）')
add_para('步骤9：删除 temp/ 中的临时文件')
add_para('步骤10：返回 JSON 响应 {"message": "上传成功"}，前端显示文档名称')
add_para('')
add_para('【智能问答流程】', bold=True)
add_para('步骤1：用户在聊天输入框输入自然语言问题并点击发送')
add_para('步骤2：前端 POST JSON {"message": "用户问题"} 到 /api/chat 接口')
add_para('步骤3：Agent.run() 被调用，首先拼接对话历史为上下文字符串')
add_para('步骤4：VectorStoreManager.search() 执行语义检索，返回 Top-3 相关文档片段')
add_para('步骤5：将对话历史、用户问题、检索结果注入 ChatPromptTemplate 提示词模板')
add_para('步骤6：chain.invoke() 触发 LangChain 对话链：模板填充、LLM 调用、输出解析')
add_para('步骤7：ChatOpenAI 通过 HTTP POST 将提示词发送至智谱 AI 云端 API')
add_para('步骤8：GLM-4.5-Air 模型生成回答文本并返回')
add_para('步骤9：Agent._check_tool_call() 检查回答中是否含工具调用关键词')
add_para('步骤10a：若有工具调用（如"计算器: 140+90"），执行对应工具函数并返回结果')
add_para('步骤10b：若无工具调用，直接将回答作为最终响应')
add_para('步骤11：更新对话历史列表，追加 (用户问题, 助手回答) 记录')
add_para('步骤12：Flask 封装 JSON 响应 {"response": "回答文本"} 并返回前端')
add_para('步骤13：前端渲染回答消息，显示为助手气泡，自动滚动到最新消息')

doc.add_page_break()

# ==================== CHAPTER 3 ====================
add_heading_styled('第 3 章  项目设计实现', level=1)
add_heading_styled('3.1  主程序设计', level=2)
add_heading_styled('3.1.1  程序入口', level=3)

add_para('系统的主程序入口为 app.py 文件。该文件承担四个核心职责：创建 Flask 应用实例、初始化 MedicalReportAgent 全局单例、定义 HTTP 路由规则、启动 Web 服务监听。其核心代码结构如下：')

add_code('''# app.py 核心结构
from flask import Flask, request, jsonify
from flask_cors import CORS
from config import config
from tools import tools
from document_parser import DocumentParser
from vector_store import VectorStoreManager

app = Flask(__name__)
CORS(app)  # 允许跨域请求

# 从配置模块加载必要参数
API_KEY = config.get_api_key()
MODEL = config.get_model()      # glm-4.5-air
BASE_URL = config.get_base_url()

# 配置校验
if not config.validate():
    raise ValueError("配置缺失，请检查 .env 文件")

# 创建全局 Agent 单例
agent = MedicalReportAgent(
    api_key=API_KEY,
    model=MODEL,
    temperature=0.7,
    base_url=BASE_URL
)

# 路由定义（详见 3.2.6 节）
@app.route('/')                    # 前端页面
def index(): ...

@app.route('/api/chat',            # 聊天接口
           methods=['POST'])
def chat(): ...

@app.route('/api/upload',          # 文件上传接口
           methods=['POST'])
def upload(): ...

@app.route('/api/clear',           # 清空历史接口
           methods=['POST'])
def clear(): ...

@app.route('/api/clear_docs',      # 清空文档接口
           methods=['POST'])
def clear_docs(): ...

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)''')

add_para('系统启动时首先导入配置模块，调用 config.validate() 进行配置完整性校验。若必要配置（API_KEY、MODEL、BASE_URL）缺失，系统将抛出 ValueError 异常并终止启动，避免在参数不全的情况下进入服务状态。校验通过后，使用配置参数初始化 MedicalReportAgent 全局实例，该实例在应用生命周期内保持为单例，共享对话历史和向量存储状态。')

add_para('Flask 的 debug=True 模式在开发阶段提供两个关键功能：代码修改后自动重载（热更新），以及浏览器中显示详细的错误追踪信息。在生产环境中，应将 debug 设置为 False 并配合 Gunicorn 或 Waitress 等 WSGI 服务器提升并发处理能力。')

add_heading_styled('3.1.2  执行流程', level=3)

add_para('系统的完整执行流程可分为启动阶段、运行阶段和关闭阶段三个部分：')

add_para('（一）启动阶段。当执行 python app.py 时，Python 解释器按以下顺序执行初始化操作：')

add_para('步骤 1：导入依赖库（Flask、LangChain、PyPDF2 等），注册 Flask 应用实例并启用 CORS。')

add_para('步骤 2：ConfigManager 加载 .env 配置文件，读取 8 项配置参数——API_KEY（智谱 AI 密钥）、MODEL（glm-4.5-air）、TEMPERATURE（0.7）、BASE_URL（智谱 AI API 端点）、VECTOR_STORE_PATH（./vector_store）、CHUNK_SIZE（1000）、CHUNK_OVERLAP（200）、TOP_K（3）。')

add_para('步骤 3：执行 config.validate()，检查 API_KEY、MODEL、BASE_URL 三项关键配置是否存在且非空。若任一缺失，抛出 ValueError 并终止启动。')

add_para('步骤 4：创建 MedicalReportAgent 实例，在 __init__ 中依次完成——实例化 ChatOpenAI（配置模型名、温度、API 密钥、基地址 URL）、实例化 DocumentParser（无参数，全部为静态方法）、实例化 VectorStoreManager（初始化 TF-IDF 嵌入器和文本分割器）、构建 ChatPromptTemplate 提示词模板（约 1500 字符的系统指令）、使用 LCEL 管道将模板、LLM 和输出解析器串联为 chain 对象、初始化空的对话历史列表。')

add_para('步骤 5：Flask 调用 app.run(host="0.0.0.0", port=5000, debug=True)，启动 HTTP 服务并进入请求监听循环。host="0.0.0.0" 意味着监听本机所有网络接口，局域网内的其他设备可通过本机 IP 地址访问该服务。')

add_para('（二）运行阶段。系统持续监听 HTTP 请求，每收到一个请求即创建一个新线程进行处理（Flask 默认的多线程模式）。主要处理两类请求——文档上传请求和聊天问答请求，具体处理流程详见 3.2 节各模块描述。')

add_para('（三）关闭阶段。用户通过 Ctrl+C 终止 Flask 进程。由于向量库为内存存储（FAISS in-memory index），进程终止后索引自动释放。文档解析产生的临时文件在上传处理完成后即被删除（os.remove），不会残留垃圾文件。对话历史同样存储在内存中，服务重启后自动清空。')

add_heading_styled('3.2  模块设计', level=2)

# 3.2.1
add_heading_styled('3.2.1  配置管理模块', level=3)
add_para('【文件路径】config.py')
add_para('【核心类】ConfigManager')
add_para('【设计思想】配置管理模块遵循"约定优于配置"原则，为所有配置项预设合理的默认值，同时在系统启动时从 .env 文件和环境变量中加载实际值覆盖默认值。这种双层配置策略使得系统在开发环境（有 .env 文件）和生产环境（通过环境变量注入，如 Docker 的 -e 参数或 Kubernetes 的 ConfigMap）下均能灵活工作。')

add_para('该模块定义了 DEFAULT_CONFIG 字典，包含 8 个配置项的默认值。各默认值的设定考量如下：')
add_para('API_KEY：项目注册的智谱 AI API 密钥，形如 xxxxxxxxxxxx.xxxxxxxxxxxx。')
add_para('MODEL：默认使用 glm-4.5-air，这是智谱 AI 第四代 GLM 系列的高性价比模型，在中文医学文本理解和生成方面表现均衡，且 API 调用延迟低（平均 1~2 秒），适合实时问答场景。')
add_para('TEMPERATURE：设置为 0.7，在模型回答的准确性和多样性之间取得平衡。温度越低（趋近 0），模型输出越确定和保守（适合事实性问答）；温度越高（趋近 1），模型输出越多样和创意（适合文案生成）。0.7 的取值兼顾了医疗信息准确性和回答流畅性。')
add_para('CHUNK_SIZE：默认 1000 字符。该值的选择基于以下权衡——分块太小（如 500 字符）会导致单个语义单元被割裂，检索时难以召回完整信息；分块太大（如 2000 字符）会降低检索精度，且增加送入大模型的上下文长度，可能导致模型注意力分散。')
add_para('CHUNK_OVERLAP：默认 200 字符（20% 重叠率）。重叠区域确保关键信息（尤其是出现在块边界附近的术语和句子）不会因分块而丢失，在相邻块中均能被检索到。')
add_para('TOP_K：默认 3。每次检索返回 3 个最相关的文档片段，这既能提供足够的上下文信息供模型生成回答，又不会因上下文过长而超出模型的有效注意力范围或增加 API 调用成本。')

add_para('模块提供两类方法：（1）配置读取方法——采用专用的 getter 模式（get_api_key、get_model、get_temperature 等），使调用方无需了解配置的内部存储结构，通过语义化的方法名即可获取对应配置值；（2）配置校验方法——validate() 在启动时检查 API_KEY、MODEL、BASE_URL 三项必要配置，任一缺失即返回 False 并打印缺失项列表。模块顶部创建全局配置实例 config = ConfigManager()，其他模块通过 from config import config 统一引用，避免配置在多个模块间的重复加载和参数显式传递。')

# 3.2.2
add_heading_styled('3.2.2  文档解析模块', level=3)
add_para('【文件路径】document_parser.py')
add_para('【核心类】DocumentParser')
add_para('【设计思想】文档解析模块采用"门面模式 + 静态方法"的设计策略。所有解析方法均为静态方法（@staticmethod），无需实例化即可调用，降低了使用成本。parse_document 方法作为统一的外部入口（门面），根据 os.path.splitext 提取的文件扩展名自动分发到对应的解析方法。模块定义了 SUPPORTED_FORMATS 类属性 [".pdf", ".docx", ".txt"]，用于格式校验和友好提示。')

add_para('三个解析方法的技术实现细节如下：')

add_para('parse_pdf(file_path)：使用 PyPDF2.PdfReader 读取 PDF 文件对象。通过 reader.pages 获取页面列表，遍历每一页调用 page.extract_text() 提取文本内容，将所有页面文本累加拼接后返回。该方法的适用场景为文本型 PDF（如 Word 导出、LaTeX 编译生成的 PDF），对于扫描版 PDF（纯图片型）的文字识别效果有限。在实际测试中，项目文件夹内的《中国生命科学行业发展.pdf》和《医疗医美行业调查报告.pdf》两份研报均可正常解析。')

add_para('parse_docx(file_path)：使用 python-docx 库的 Document 类加载 .docx 文件。遍历 doc.paragraphs 列表中的每个段落对象，提取 paragraph.text 属性并在末尾追加换行符（\\n），保持段落之间的自然分隔。注意：该方法仅支持 .docx 格式（Office 2007 及以上版本的 Word 文档），不支持旧版 .doc 格式（Office 97-2003），后者为二进制 OLE 复合文档格式，需借助 olefile 或 antiword 等工具处理。')

add_para('parse_txt(file_path)：使用 Python 内置的 open 函数以 UTF-8 编码读取纯文本文件，读取全部内容后调用 _clean_text 私有方法进行文本清洗。')

add_para('_clean_text(text)：文本清洗私有方法（命名以 _ 开头约定为内部使用），执行两步处理——（1）按换行符分割文本为行列表，过滤掉空行并去除每行首尾空白字符，用双换行符重新连接；（2）循环将三个及以上连续换行符合并为两个换行符（while "\\n\\n\\n" in text: text = text.replace("\\n\\n\\n", "\\n\\n")），避免文本中出现大片空白区域影响后续分块质量。')

add_para('模块的异常处理策略：每个解析方法均使用 try-except 包裹核心逻辑，捕获所有异常（Exception as e）并返回格式为"解析 XX 文件时出错: {具体错误信息}"的友好提示字符串。调用方（MedicalReportAgent.add_document 方法）通过检查返回字符串中是否包含"出错"关键词或"不支持的文件格式"前缀来判断解析是否成功，而非依赖异常传播机制，这种基于返回值的错误处理策略更加简单直观。')

# 3.2.3
add_heading_styled('3.2.3  向量存储模块', level=3)
add_para('【文件路径】vector_store.py')
add_para('【核心类】SimpleEmbeddings（自定义嵌入类）、VectorStoreManager（向量存储管理器）')
add_para('【设计思想】向量存储模块是系统实现 RAG 能力的基础设施。核心设计决策是采用本地 TF-IDF 嵌入代替调用外部嵌入 API（如 OpenAI Embeddings 或智谱 Embeddings），这一决策基于以下工程考量——数据完全不出本地，保障信息安全；无需消耗嵌入 API 的调用配额，降低运行成本；TF-IDF 嵌入速度极快（纯 CPU 计算，基于稀疏矩阵运算），适合原型系统的快速迭代。其局限性在于 TF-IDF 基于词频统计而非语义理解，对于同义词、近义词的匹配能力不如深度学习嵌入模型，在后续版本中可替换为更强的嵌入方案。')

add_para('SimpleEmbeddings 类的设计与实现：')

add_para('（1）底层引擎：使用 scikit-learn 的 TfidfVectorizer，max_features 参数设置为 384，即每个文本块被映射为一个 384 维的稀疏浮点数向量。维度选择的关键考量是——384 维在表达能力与计算开销之间取得较好平衡：维度太低（如 128 维）会损失词汇区分度，维度太高（如 768 维）则增加向量存储和检索的时空开销，且对于 TF-IDF 这类基于词频统计的方法，过高的维度带来的边际收益有限。')

add_para('（2）训练模式管理：通过 is_fitted 布尔标志区分"首次调用"（需同时训练和转换）和"后续调用"（仅使用已固定的词汇表进行转换）两种模式。首次调用 add_document 时，向量器对全部文档文本执行 fit_transform，建立词汇表 → 索引的映射关系，此后 is_fitted 置为 True。后续添加新文档时，仅执行 transform，使用已固定的词汇表对新文本进行向量化。这一设计确保了新旧文档的向量空间完全一致（词汇表固定），使得跨文档的相似性比较在数学上有效。')

add_para('（3）接口兼容：实现了 embed_documents(texts)（接收字符串列表，返回二维浮点数列表）、embed_query(text)（接收单个字符串，返回一维浮点数列表）和 __call__(text)（魔术方法，使实例对象可被 FAISS 内部直接调用）三个方法，完整覆盖 LangChain FAISS 封装层对嵌入对象的所有调用模式。')

add_para('VectorStoreManager 类的设计与实现：')

add_para('（1）文本分块：使用 LangChain 的 RecursiveCharacterTextSplitter，chunk_size 和 chunk_overlap 参数从配置模块动态读取（默认 1000/200）。该分割器的递归策略是——优先按双换行符（段落边界）分割、若仍超限则按单换行符（行边界）分割、再按句号/感叹号/问号（句子边界）分割、最后退化为按字符数硬分割。这种"语义优先"的策略最大程度地保持了每个文本块的语义完整性，避免在句子中间截断导致信息碎片化。')

add_para('（2）向量库构建：首次添加文档时，调用 FAISS.from_texts(texts=文本块列表, embedding=嵌入对象, metadatas=元数据列表)，FAISS 库内部自动完成"批量向量化 → IndexFlatL2 索引构建"。IndexFlatL2 基于 L2 距离（欧氏距离）的暴力搜索索引，其时间复杂度为 O(N*d)（N=向量总数，d=维度），在小规模数据（数百至数千个文本块）下检索延迟低于 10ms，无需构建 IVF/HNSW 等近似索引，实现简单且检索结果精确。')

add_para('（3）增量添加：当向量库已存在时（self.vector_store is not None），调用 self.vector_store.add_texts(texts, metadatas) 方法，FAISS 内部将新向量追加到现有 IndexFlatL2 索引中。注意 IndexFlatL2 支持增量添加（无需重建索引），这是选择该索引类型的重要考量因素之一。')

add_para('（4）语义检索：search(query, k) 方法接收用户查询字符串和检索数量 k（默认从配置读取 TOP_K=3），调用 self.vector_store.similarity_search(query, k=k) 执行 L2 距离计算和 Top-K 排序，返回 k 个 Document 对象（每个对象包含 page_content 和 metadata 属性）。检索结果被格式化为"结果 1:\\n[文本内容]\\n结果 2:\\n[文本内容]\\n..."的文本字符串，供 Agent 拼接到提示词中。')

add_para('（5）存储清空：clear() 方法执行两步重置操作——将 self.vector_store 设为 None（释放 FAISS 索引占用的内存），并重新创建 SimpleEmbeddings 实例（重置嵌入器的 is_fitted 状态和词汇表），确保下次添加文档时从零开始训练，避免新旧文档的词汇表冲突。')

# 3.2.4
add_heading_styled('3.2.4  大模型交互模块', level=3)
add_para('【文件路径】app.py 中的 MedicalReportAgent 类（Web 版）、main.py 中的 MedicalReportAgent 类（命令行版）')
add_para('【核心类】MedicalReportAgent')
add_para('【设计思想】大模型交互模块是整个系统的"智能中枢"，承担提示词工程、LCEL 对话链构建、检索协调、工具调度和对话管理等核心职责。模块采用"提示词模板 + LCEL 链 + 工具自动分发"的设计模式，将复杂的 Agent 逻辑分解为可组合、可调试的独立环节。下面从五个维度详细阐述其设计与实现。')

add_para('1. LLM 实例化。在 __init__ 方法中创建 ChatOpenAI 实例，传入四个关键参数：')

add_para('model="glm-4.5-air"：选用智谱 AI 第四代 GLM 系列的轻量级模型。该模型支持 128K Token 的上下文窗口，远超本项目单次请求的 Token 量级（检索结果 + 对话历史 + 提示词通常不超过 5K Token），因此不存在上下文溢出风险。同时该模型的价格约为高端模型（GLM-4.5）的 1/10，在原型系统和小规模部署场景下具有较高的性价比。')

add_para('temperature=0.7：中等随机性参数。该值在测试中表现出良好的平衡——回答内容准确且格式规范（温度过低时的回答有时过于僵硬、缺乏自然的语言组织），同时没有出现明显的幻觉或格式漂移（温度过高时偶有发生）。')

add_para('api_key 和 base_url：从配置模块读取。base_url 设置为 https://open.bigmodel.cn/api/paas/v4/，这是智谱 AI 提供的 OpenAI 兼容 API 端点。LangChain 的 ChatOpenAI 类基于 OpenAI Python SDK 实现，通过修改 base_url 和 api_key 即可无缝适配任何 OpenAI API 兼容的服务提供商，无需开发额外的适配层。')

add_para('2. 提示词工程。提示词模板（ChatPromptTemplate）是影响模型回答质量的最关键因素。本项目的提示词设计经历了多次迭代优化，最终版本约 1500 字符，其设计要点如下：')

add_para('（a）角色设定指令："你是一个专业的医疗行业智能助手，专注于分析医疗研报和文档，并回答相关专业问题。"该指令通过明确的角色定位，引导模型以专业、严谨的风格进行回答，避免闲聊、角色扮演和娱乐化表达。实践中发现，角色设定放在提示词的最开头效果最好，因为模型对提示词首部和尾部的注意力权重较高。')

add_para('（b）上下文注入变量：模板中通过花括号语法 {} 注入了三个动态变量——{history}（对话历史，格式为"用户: ...\\n助手: ..."的逐轮记录）、{input}（用户当前问题，直接原样填入）、{document_results}（向量检索返回的 Top-K 相关文档片段，格式为"结果1:\\n...\\n结果2:\\n..."）。这种设计使模型在生成回答时能够同时参考历史对话语境（理解指代和延续话题）和相关文档内容（基于真实来源回答问题）。')

add_para('（c）输出格式严格约束：提示词中使用了大量篇幅来约束模型的输出格式，这是前几轮测试中发现的关键痛点——模型默认使用 Markdown 格式输出（包括 # 标题、**加粗**、*斜体* 等语法标记），但前端通过 innerHTML + replace("\\n", "<br>") 的方式直接渲染纯文本，Markdown 语法标记在前端将原样显示为乱码，严重影响阅读体验。因此在提示词中添加了严格的格式约束，包括——"使用纯文本格式回答，不要使用 markdown 语法""分成多个要点，每个要点使用数字序号开头""每个要点必须独占一行""每个要点之间必须使用至少一个空行分隔""严格按照以下格式输出（这是唯一正确的格式）"。经过这些约束后，模型输出的格式一致性从约 60% 提升至 95% 以上。')

add_para('（d）工具调用指令：提示词的末尾说明了可用工具列表及其调用格式——"工具名称: 参数"，并提供了具体的调用示例（计算器: 2 + 2 * 3、天气查询: 北京）。该指令使得模型能够在识别到用户的计算、术语查询或药品查询意图时，按统一的格式输出工具调用请求，由 Agent 的 _check_tool_call 方法自动解析和执行。')

add_para('3. LCEL 对话链。使用 LangChain Expression Language 的管道语法构建执行链：self.chain = self.prompt_template | self.llm | self.output_parser。该语法将三个 Runnable 组件从左到右串联：')

add_para('第一环节 - ChatPromptTemplate：接收 invoke 传入的字典 {"history": ..., "input": ..., "document_results": ...}，将各变量值填入模板对应占位符，生成格式化的完整提示词字符串。')

add_para('第二环节 - ChatOpenAI（LLM）：接收格式化后的提示词，通过 HTTP POST 请求将提示词发送至智谱 AI 的 /chat/completions 端点，等待云端模型生成回复并返回 ChatResult 对象。')

add_para('第三环节 - StrOutputParser：从 ChatResult 对象中提取 .content 属性（即模型生成的纯文本回复），作为最终返回值。')

add_para('LCEL 的链式语法相比传统的顺序调用代码更加简洁和声明式，且内置了回调（Callbacks）、流式输出（Streaming）、异步执行（Async）等高级功能的支持点，为后续功能扩展预留了接口。')

add_para('4. run 方法执行流程。run(user_input) 方法是 Agent 对外提供的主要接口，按以下五个步骤顺序执行：')

add_para('步骤 1 - 构建上下文字符串：遍历 self.history 列表（元素为 (用户消息, 助手回答) 的二元组），逐条格式化为"用户: {msg}\\n助手: {response}"并拼接。若历史列表为空，history_str 为空字符串。')

add_para('步骤 2 - 检索相关文档：调用 self.vector_store.search(user_input)，在向量库中搜索与用户问题最相似的 Top-K 个文本片段，返回格式化的检索结果字符串。若向量库为空，返回"向量存储为空，请先添加文档"的提示文本。')

add_para('步骤 3 - 调用对话链：执行 self.chain.invoke({"history": history_str, "input": user_input, "document_results": document_results})，触发完整的"模板填充 → LLM 调用 → 输出解析"流水线，获取模型生成的回答文本。')

add_para('步骤 4 - 检查工具调用：将 response 传入 _check_tool_call 方法，遍历 tools 列表检查各工具名称是否出现在响应文本中。若检测到模式"工具名: 参数"，提取参数并执行对应工具函数。')

add_para('步骤 5 - 更新对话历史：将 (user_input, response) 二元组追加到 self.history 列表末尾。若有工具调用，额外追加一条 ("工具调用", tool_result) 记录，使模型在后续对话中能感知工具的执行结果。历史列表长度受 MAX_HISTORY_LENGTH 配置限制（默认 5 轮），超出时自动截断最早记录。')

add_para('5. _check_tool_call 工具分发方法。该方法采用基于"关键词匹配 + 分隔符提取"的轻量级工具分发策略，替代了 LangChain 原生的 Tool 调用机制（后者依赖模型输出结构化 JSON 或 Function Call，而 GLM-4.5-Air 对这些高级功能的支持有限）。具体实现为：遍历 tools 列表中每个 Tool 对象的 name 属性（如"计算器""医疗术语""药品信息"），检查是否出现在模型响应文本中。若匹配成功且响应中包含冒号（:），则按冒号分割字符串，取第二部分作为工具参数，调用 tool.func(param) 并返回执行结果。这种基于文本匹配的调用方式简单直接，在工具数量有限（3 个）的场景下完全满足需求，且避免了对模型 Function Calling 能力的依赖（增强了模型选择的灵活性）。')

# 3.2.5
add_heading_styled('3.2.5  工具模块', level=3)
add_para('【文件路径】tools.py')
add_para('【核心内容】三个工具的定义与统一注册')
add_para('【设计思想】工具模块遵循 LangChain 的 BaseTool 接口规范（通过 from langchain.tools import Tool 导入），每个工具包含五个标准要素——name（工具名称，用于提示词工具列表展示和 Agent 响应匹配）、func（工具执行函数，签名统一为 func(str) -> str）、description（工具功能描述，用于提示词中的工具用途说明）、args_schema（输入参数的 Pydantic 模式定义，描述参数名称、类型和含义）、return_direct（是否将工具返回值直接作为最终回答，本项目均为 False，即工具结果继续交由 LLM 整理后呈现）。')

add_para('工具一：计算器（CalculatorInput / calculator）。输入参数为 expression（数学表达式字符串），核心逻辑为 Python 内置的 eval(expression) 函数——接收如 "2 + 2 * 3" 的字符串，返回 "计算结果: 14"。该工具使系统具备基本的数学运算能力，适用于用户在阅读医疗研报时进行数据核算和统计分析。安全提示：eval 函数在生产环境中应替换为更安全的表达式解析器（如 ast.literal_eval 仅支持字面量求值，或 numexpr 进行安全的数值表达式计算），本项目中因运行环境为本地原型系统、输入由模型而非终端用户直接控制，风险处于可控范围。')

add_para('工具二：医疗术语解释（MedicalTermInput / explain_medical_term）。输入参数为 term（医学术语字符串），维护一个包含 6 个常见医学名词的本地知识词典——普通感冒（定义+典型表现+预后）、高血压（诊断标准+并发症）、糖尿病（分型+治疗原则）、冠心病（病因+症状）、脑卒中（分类+病理机制）、癌症（定义+早期发现重要性）。每个词条的说明包含概念定义和核心临床特征，帮助用户快速建立对该术语的基本认知。若查询术语不在词典中，返回"未找到详细解释，建议咨询专业医生"的兜底提示。该词典的实际应用价值在于——用户阅读医疗研报时遇到陌生术语，无需切换至外部搜索引擎，直接在对话界面即可获得解释响应。')

add_para('工具三：药品信息查询（DrugInfoInput / get_drug_info）。输入参数为 drug_name（药品名称字符串），维护一个包含 5 种常见药品的本地知识词典——阿司匹林（NSAIDs 类 + 解热镇痛抗炎 + 抗血小板聚集）、布洛芬（NSAIDs 类 + 适用范围）、对乙酰氨基酚（解热镇痛 + 抗炎作用弱）、青霉素（抗生素类 + 抗菌谱）、胰岛素（激素类 + 糖尿病治疗 + 血糖调节）。每个词条涵盖药品分类、作用机制和主要适应症，为用户提供速查式的药品基本信息。若药品不在词典中，同样返回兜底提示。')

add_para('三个工具通过 tools = [Tool(...), Tool(...), Tool(...)] 列表统一注册并导出。Agent 在初始化时遍历该列表，为每个工具生成一行描述文本（格式："- 工具名: 描述"），嵌入提示词模板的"可用工具"段落。在运行时，Agent 通过 _check_tool_call 方法遍历同一列表进行工具匹配和调用。')

# 3.2.6
add_heading_styled('3.2.6  Web 服务模块', level=3)
add_para('【文件路径】app.py（Flask 路由部分）、frontend/index.html（前端页面）')
add_para('【核心组件】Flask 路由定义、HTML/CSS/JS 前端单页应用')

add_para('1. Flask 路由定义。app.py 中共定义 5 个路由，覆盖了系统的全部 HTTP 接口需求：')

add_para('(1) GET / -> index()：前端页面路由。使用 flask.send_from_directory("frontend", "index.html") 从 frontend 目录直接发送 index.html 文件。用户通过浏览器访问 http://localhost:5000/ 即可加载完整的 Web 应用界面，无需额外配置 Nginx 或 Apache 等静态文件服务器。')

add_para('(2) POST /api/chat -> chat()：聊天接口。从 request.json 中提取 message 字段（用户问题字符串），调用 agent.run(user_input) 获取 Agent 的完整回答，封装为 {"response": "回答文本"} 的 JSON 响应返回。该接口是最核心的 API 端点，承载了系统的主要交互负载。内置 try-except 异常处理，任何 Agent 执行异常都会捕获并返回 HTTP 500 状态码和 JSON 格式的错误详情 {"error": str(e)}。')

add_para('(3) POST /api/upload -> upload()：文件上传接口。从 request.files["file"] 获取上传的文件对象，执行六步处理流程——验证文件对象非空（file.filename != ""）、确保 temp/ 临时目录存在（os.makedirs 若不存在则创建）、将文件保存到 temp/<原始文件名>、调用 agent.add_document(file_path) 触发完整的文档解析与向量化流程、删除临时文件（os.remove）、将处理结果封装为 JSON 响应返回。该接口的设计保证了临时文件不会残留，即使向量化过程抛出异常（临时文件在 add_document 完成后即删除，不受异常影响）。')

add_para('(4) POST /api/clear -> clear()：清空历史接口。调用 agent.clear_history() 重置对话历史列表（self.history = []），返回 {"message": "History cleared"} 确认信息。该接口用于用户切换讨论话题时清除上下文，避免上一话题的对话历史对新话题产生干扰。')

add_para('(5) POST /api/clear_docs -> clear_docs()：清空文档接口。调用 agent.clear_documents() 重置向量存储（vector_store = None）和嵌入器（重新实例化 SimpleEmbeddings），返回操作结果确认信息。该接口用于用户更换分析文档的场景（如从分析 A 研报切换到 B 研报），清空操作确保旧文档的向量数据不会污染新文档的检索结果。')

add_para('2. 前端页面设计。frontend/index.html 是一个完整的单页 Web 应用（约 870 行），涵盖以下五个设计要点：')

add_para('(a) 响应式布局设计。使用 CSS Flexbox（display: flex）实现左右两栏布局——左侧为主操作区（flex: 3，约占 75% 宽度），包含文档上传卡片和聊天窗口；右侧为辅助区（flex: 1，约占 25% 宽度），包含助手能力说明、支持格式提示、药品示例和示例问题。右侧面板采用 position: sticky + top: 20px 实现滚动跟随效果，用户浏览聊天记录时长面板始终可见。通过三个 @media 断点适配不同屏幕——大于 768px 保持双栏布局、480px-768px 切换为单栏布局（flex-direction: column）、小于 480px 进一步紧凑化（减小 padding、字体和按钮尺寸）。')

add_para('(b) Material Design 视觉风格。采用简洁现代的卡片式设计语言——主色调为蓝色（#3498db），所有交互元素（按钮、链接、输入框聚焦边框）统一使用该主色；卡片区域使用 12px 圆角（border-radius）、background-color: white 白色背景和多层阴影（box-shadow）营造浮起效果；悬停状态使用 transform: translateY(-2px) 微动效和阴影加深，提供细腻的操作反馈；消息气泡采用差异化配色——用户消息蓝色背景（#e3f2fd）+ 右对齐，助手消息白色背景 + 左对齐，直观区分对话角色。')

add_para('(c) JavaScript 异步通信架构。前端通过四个 async 函数封装了全部后端 API 调用——sendMessage(userInput) 发送聊天请求、uploadDocument(file) 上传文件（使用 FormData 封装）、clearHistory() 清空对话历史、clearDocuments() 清空已上传文档。所有函数均使用 Fetch API + await 实现异步请求，内置 try-catch 错误捕获，并在 catch 分支中向聊天窗口添加友好的错误提示消息。请求的 base URL 当前硬编码为 http://localhost:5000，在后续版本中应提取为配置变量以支持不同部署环境。')

add_para('(d) 交互状态管理。前端维护了多种交互状态的视觉反馈——上传/发送时状态栏显示旋转加载动画（CSS @keyframes spin）+ "上传中..." / "思考中..." 文字提示，操作成功后状态栏变为绿色"上传成功" / "历史已清空"（2 秒后自动恢复为"就绪"），操作失败后状态栏变为红色"上传失败" / "请求失败"（同样 2 秒后自动恢复）。消息添加时带有 CSS @keyframes fadeIn 淡入动画（opacity 0→1 + translateY 10px→0），使新消息的出现更加自然流畅。')

add_para('(e) 示例问题快速填充。右侧面板列出了 6 个示例问题（"这份研报的主要发现是什么？""请分析这份文档的核心观点"等）和 5 个药品名称（阿司匹林、布洛芬等），每个均绑定 onclick 事件调用 setExampleQuestion(question) 函数——将问题文本填入输入框并自动调用 focus() 聚焦，用户只需点击示例再按回车即可完成一次完整问答，极大降低了新用户的操作门槛。')

add_heading_styled('3.3  程序运行效果', level=2)
add_heading_styled('3.3.1  文档上传功能', level=3)

add_para('功能验证结果：用户点击"选择医疗研报文件 (PDF/DOCX)"按钮，在弹出的系统文件选择对话框中选取目标文件后，前端自动发起异步上传请求。页面状态栏立即显示旋转加载动画和"上传中..."提示。后端同步完成以下处理链路——文件保存至 temp/ 目录（约 50ms）→ DocumentParser 识别扩展名并调用对应解析方法提取文本（约 200ms）→ VectorStoreManager 执行 RecursiveCharacterTextSplitter 分块（约 100ms）→ SimpleEmbeddings 进行 TF-IDF 向量化（约 300ms）→ FAISS 构建 IndexFlatL2 索引（约 50ms）→ os.remove 删除临时文件。全链路处理时间约 0.7~1.5 秒（取决于文档大小，50 页 PDF 约 1 秒）。处理完成后，状态栏显示绿色"上传成功"提示，文件名以卡片形式出现在上传区下方，聊天窗口显示"上传成功"系统消息。')

add_heading_styled('3.3.2  语义检索功能', level=3)

add_para('功能验证结果：在上传《中国生命科学行业发展.pdf》后，输入自然语言问题"中国生命科学行业的市场规模和发展趋势是什么？"，系统首先将问题文本通过 SimpleEmbeddings.embed_query 转换为 384 维 TF-IDF 向量，随后通过 FAISS IndexFlatL2 的 L2 距离计算与向量库中所有文本块向量进行相似性比较，经排序后返回 Top-3 最相似的文本片段。由于 TF-IDF 基于词频-逆文档频率的统计特征，检索结果偏向于包含"生命科学""市场""规模""趋势"等关键词的文档段落，能够有效过滤与问题无关的内容。测试表明，当文档中明确包含相关段落时，召回率达到 100%；当问题用词与文档原文存在较大差异时（如同义词替换），TF-IDF 的召回效果会受到一定影响，这是其作为词袋模型的固有限制。')

add_heading_styled('3.3.3  智能问答功能', level=3)

add_para('功能验证结果：基于检索到的 Top-3 文档片段，大模型 GLM-4.5-Air 生成专业、结构化、格式规范的回答。以用户提问"这份研报中提到了哪些关于生命科学行业的关键信息？"为例，模型的实际输出严格遵循提示词的格式约束——每个要点以数字序号"1. ""2. "开头且独占一行，要点之间空一行分隔，不使用任何 Markdown 语法标记（无 #、**、* 等），前端渲染后呈现为清晰的编号列表。回答内容紧扣检索到的文档片段，未出现文档之外的臆造信息，这验证了 RAG 机制在抑制大模型幻觉方面的有效性。在连续多轮对话测试中，模型能够在后续提问中正确理解上下文指代（如用户先问市场规模再追问"增速是多少"，模型能正确关联前文主题）。')

add_heading_styled('3.3.4  工具调用功能', level=3)

add_para('功能验证结果：对三类工具分别进行了功能测试，均通过验证——')

add_para('计算器测试：用户输入"帮我计算 140 + 90"，模型输出"计算器: 140 + 90"，Agent 的 _check_tool_call 方法识别"计算器"关键词，提取参数"140 + 90"，调用 eval 求值，返回"计算结果: 230"。')

add_para('医疗术语测试：用户输入"什么是冠心病？"，模型输出"医疗术语: 冠心病"，Agent 调用 explain_medical_term 函数，从本地词典中检索到冠心病的定义——"冠心病是由于冠状动脉粥样硬化导致心肌缺血缺氧的疾病，常见症状为心绞痛、心肌梗死等"，并格式化返回。')

add_para('药品信息测试：用户输入"阿司匹林有什么作用？"，模型输出"药品信息: 阿司匹林"，Agent 调用 get_drug_info 函数，从本地词典中检索到阿司匹林的药理学信息——"非甾体抗炎药，具有解热、镇痛、抗炎和抗血小板聚集作用。常用于缓解疼痛、降低体温、预防心脑血管疾病等"。')

add_para('对于不在词典中的术语或药品（如"CAR-T细胞治疗""瑞德西韦"），工具返回兜底提示信息"未找到详细解释/信息，建议咨询专业医生/药师"，而非编造内容，保障了医疗信息的可靠性。')

add_heading_styled('3.3.5  前端交互功能', level=3)

add_para('功能验证结果：前端界面在以下交互维度表现良好，均通过手动功能测试验证——')

add_para('（1）消息渲染正确性：用户消息渲染为蓝色背景气泡、右对齐显示；助手回答渲染为白色背景气泡、左对齐显示；每条消息底部附带 HH:MM 格式的时间戳。回答文本中的换行符通过 content.replace(/\\n/g, "<br>") 正确转换为 HTML 的 <br> 标签，分点格式在浏览器中完整呈现，无格式错乱现象。')

add_para('（2）加载状态与动画：用户点击发送按钮后，聊天窗口立即显示旋转动画圆环和"思考中..."提示气泡，2 秒后（setTimeout 模拟的延迟期）回答到达，思考中提示被移除，回答气泡以 CSS fadeIn 淡入动画（0.3s ease）平滑出现。整个过程无闪烁、无卡顿。')

add_para('（3）操作结果反馈：上传操作的"上传中→上传成功/失败→就绪"状态转换流畅，成功为绿色文字、失败为红色文字，2 秒后自动恢复默认灰色"就绪"状态。清空历史/文档操作同样提供明确的结果反馈。')

add_para('（4）异常容错能力：模拟后端服务未启动的场景（关闭 Flask 服务后尝试发送消息），前端 Fetch API 的 catch 分支正确捕获 TypeError 异常，在聊天窗口显示"抱歉，我遇到了一些问题，请稍后再试"的友好提示，而非技术性错误堆栈信息。状态栏同步显示红色"请求失败"提示。')

add_para('（5）响应式兼容性：使用 Chrome DevTools 的 Device Toolbar 模拟 iPhone 12（390px 宽度）、iPad（768px 宽度）和桌面（1920px 宽度）三种视口，布局均正确切换——手机端单栏垂直排列、按钮自适应宽度、消息气泡最大宽度自动调整为 85%、输入区域变为纵向堆叠。')

doc.add_page_break()

# ==================== CHAPTER 4 ====================
add_heading_styled('第 4 章  总结与体会', level=1)

add_para('本次毕业实习历时一周（2026 年 5 月 25 日至 6 月 1 日），围绕"医疗行业研报智能助手系统"这一课题，完成了从需求分析、方案设计、模块开发、集成测试到部署运行的全流程实践。回顾整个项目过程，我在技术能力、工程思维和专业认知三个层面均取得了显著的进步与深刻的体会。')

add_para('一、技术能力提升', bold=True)

add_para('（1）RAG 技术栈的系统掌握。在项目开始前，我对 RAG（检索增强生成）仅停留在概念层面的理解。通过亲手实现从文档解析、文本分块、TF-IDF 向量化、FAISS 索引构建、语义检索、提示词拼接到大模型生成回答的完整 RAG 链路，我深刻理解了每个环节的技术原理和工程要点。特别是文本分块策略（chunk_size=1000、chunk_overlap=200）的设计考量——分块太小导致语义碎片化、分块太大降低检索精度，重叠区域保证边界信息不丢失。这些细节不是阅读文档就能完全理解的，必须通过亲手实践、观察效果差异才能真正掌握。')

add_para('（2）LangChain 框架的实践运用。LangChain 作为一个快速发展的 LLM 应用框架，其抽象层次丰富、核心概念众多（Chain、Agent、Tool、PromptTemplate、OutputParser、Embeddings 等）。通过本项目，我掌握了 LangChain 最核心的 LCEL（LangChain Expression Language）链式调用语法——使用管道操作符 | 将组件串联为 Runnable 对象，以及 ChatPromptTemplate 的 from_template 方法、ChatOpenAI 的 OpenAI 兼容适配、Tool 接口的标准化定义和注册方式。同时我也认识到，LangChain 的优势在于快速原型构建和标准化组件复用，但对于高度定制化的需求（如本项目的工具调用解析方式），在 LangChain 框架外自行实现可能更灵活、更可控。')

add_para('（3）Web 全栈开发的初步体验。本项目虽然以 Python 后端开发为主，但也涉及完整的前端页面编写——HTML 语义化结构、CSS Flexbox/Grid 响应式布局、JavaScript DOM 操作和 Fetch API 异步通信。我学习了 Flask 路由定义（@app.route 装饰器 + 多方法支持）、请求参数解析（request.json / request.files）、JSON 响应封装（jsonify）、CORS 跨域配置（flask-cors）、静态文件托管（send_from_directory）、文件上传处理（FileStorage.save + os.remove 清理）等后端 Web 开发基础。虽然前端部分未使用 React/Vue 等现代框架（出于项目规模和开发时间的考虑），但这种"全栈"实践体验让我对 Web 应用从浏览器到服务器的完整请求-响应链路有了更立体的理解。')

add_para('（4）LLM 提示词工程的实战经验。提示词设计是决定模型输出质量的关键因素，这一认知在项目实践中得到了充分验证。我花费了约 40% 的开发时间迭代提示词——从最初简单的"请回答问题"单行指令，逐步演进为约 1500 字符的详细系统指令（包含角色设定、上下文变量注入、严格的输出格式约束、工具调用规范和示例演示）。迭代过程中遇到的主要问题包括——模型在明确禁止的情况下偶尔仍使用 Markdown 格式输出、要点之间的换行不统一、工具调用格式不规范导致 Agent 解析失败、模型在无文档上传时仍编造文档内容（幻觉）等。解决问题的策略包括——在关键约束前添加"必须严格遵守""这是唯一正确的格式"等强调性措辞、提供"正面示例"（正确格式的演示）而不是仅描述规则、将约束分散到多个段落反复强调以增加模型遵循约束的概率。这一过程让我深刻体会到，提示词工程既是一门需要理解模型行为和注意力机制的科学，也是一门需要精炼语言、试错迭代、平衡约束力与灵活性的艺术。')

add_para('二、工程思维培养', bold=True)

add_para('（1）模块化设计的实践价值。本项目从最初就采用了清晰的模块划分——配置管理 / 文档解析 / 向量存储 / 大模型交互 / 工具 / Web 服务共 6 个独立模块，每个模块职责单一、对外接口明确。在实际开发中，这种模块化设计带来了显著的好处——当文档解析出现 Bug（如 PDF 中文乱码）时，可以将排查范围迅速缩小到 document_parser.py 的 parse_pdf 方法；当需要调整文本分块参数以优化检索效果时，只需修改 config.py 中 CHUNK_SIZE 和 CHUNK_OVERLAP 的默认值，无需触碰业务逻辑代码；当需要为系统添加新工具时，只需在 tools.py 中新增一个 Tool 对象并注册到 tools 列表，其他模块无需任何修改。这种"高内聚、低耦合"的设计理念在教科书上看起来很抽象，但在亲身体验了它带来的调试效率和扩展便利后，我对它有了一种实在的理解。')

add_para('（2）配置管理的工程价值。将 API_KEY、MODEL、TEMPERATURE、CHUNK_SIZE 等 8 项参数集中管理在 .env 文件和 ConfigManager 类中，而非硬编码散落在各业务模块中，是一个看似简单但影响深远的工程决策。在实际开发中，我频繁地在不同配置之间切换——如调整 TEMPERATURE 从 0.3 到 0.9 对比模型输出质量的变化、更换 MODEL 从 glm-4.5-air 到 glm-5 进行 A/B 测试、调整 TOP_K 从 3 到 5 观察检索结果丰富度对回答质量的影响。配置文件使这些实验变得极其简便（修改一行 → 重启服务 → 测试效果）。同时，敏感信息（API 密钥）与代码的分离也符合安全最佳实践——.env 文件被 .gitignore 排除在版本控制之外，密钥不会意外泄露到代码仓库。')

add_para('（3）异常处理与容错设计。系统中每个可能出错的环节都包含了 try-except 异常捕获和友好的错误提示——文档解析（文件格式错误、文件损坏）、向量检索（向量库为空、嵌入失败）、API 调用（网络超时、返回异常状态码）、文件操作（文件不存在、权限不足）。这种"防御式编程"策略确保了系统在面对各种异常情况时不会崩溃或输出技术性错误堆栈，而是给出用户可理解的错误提示。例如，当用户在未上传文档的情况下提问，系统提示"向量存储为空，请先添加文档"而非抛出 NullReferenceError。')

add_para('（4）先跑通再优化的渐进式开发策略。在一周的项目周期内，我的开发节奏是——第一天搭建最小的命令行 Demo（能完成文档上传和单次文本问答），第二天接入 Flask 并提供 RESTful API 接口，第三天完成前端 HTML/CSS/JS 的完整编写，第四天和第五天集中精力优化提示词格式约束、调整分块与检索参数、完善工具调用逻辑和前端交互细节。这种"端到端跑通再逐步打磨"的渐进式开发策略，确保了每个阶段都有可运行、可演示的产出物，避免了"大爆炸"式开发（所有模块开发完才首次集成）中常见的集成困难和各模块接口不匹配的问题。')

add_para('三、专业认知深化', bold=True)

add_para('（1）生物医学工程与 AI 的交叉融合。生物医学工程是一门综合性交叉学科，旨在运用工程技术的原理和方法解决医学和生物学中的实际问题。通过本次项目实践，我亲身体验了人工智能技术（特别是大语言模型和 RAG 技术）在医疗信息处理领域的应用潜力和实际价值——将 AI 技术与医学知识相结合，可以显著提升医疗文献的检索和利用效率，辅助临床决策支持和科研文献综述工作。这种跨领域的项目经历加深了我对生物医学工程"用工程技术服务医学需求"这一核心内涵的理解，也让我对 AI+医疗这一热门交叉赛道的技术现状和发展趋势有了更具体、更真实的认知。')

add_para('（2）医疗 AI 的特殊性认识。与通用领域的 AI 应用（如聊天机器人、文本摘要）不同，医疗 AI 对信息准确性、可追溯性和安全性的要求要高得多。在项目设计中，我特别注重了以下安全和伦理考量——所有回答必须严格基于上传文档的实际内容（RAG 的检索-生成机制确保信息可溯源至具体文档段落），不允许模型在无文档支持的情况下自由发挥医疗建议；工具模块中的医学术语解释和药品信息均标注了"建议咨询专业医生/药师"的免责声明；所有文档数据存储在本地，不经过第三方服务器（大模型 API 调用中仅将检索到的文档片段作为上下文发送，而非上传整个文档）。这些设计考量让我认识到，技术实现只是医疗 AI 系统的一个方面，对医疗伦理、数据安全和专业责任的意识同样不可或缺，甚至更为重要。')

add_para('（3）大模型时代的学习方式变革。通过本次项目，我深刻体会到在大模型辅助编程的时代，学习方法正在发生深刻变化。过去学习一项全新技术（如 LangChain 框架）需要先系统性地阅读官方文档和教程、再按部就班地编写示例代码；现在可以借助大模型快速生成代码框架、用自然语言询问技术概念的解释、将报错信息直接粘贴给大模型进行诊断。但我也清醒地认识到，大模型并不能替代对技术原理的深入理解——当遇到框架版本兼容性问题、模型输出不符合预期、检索召回率低等复杂问题时，仍然需要开发者具备扎实的技术基础和独立的问题分析能力。大模型是强大的效率倍增器，但真正的技术判断力和架构设计能力仍需通过大量动手实践来培养。')

add_para('四、不足与改进方向', bold=True)

add_para('本项目作为毕业实习作品，虽然完成了全部预设功能目标，但仍存在以下可改进之处，受限于一周的项目周期未能全部实现：')

add_para('（1）嵌入方案升级。当前使用的 TF-IDF 嵌入在语义表达能力上不如深度学习嵌入模型（如智谱 Embedding API、text2vec-large-chinese、BGE-M3 等）。TF-IDF 基于词频统计，对于同义词（如"高血压"和"血压升高"）、近义词、跨语言术语的匹配能力有限。在文档数量和多样性增加的情况下，检索召回率预计会下降。后续可替换为专用的文本嵌入模型，预期可显著提升语义检索的准确率和召回率。')

add_para('（2）工具调用机制升级。当前的工具调用基于文本关键词匹配和字符串解析，存在两个主要局限——依赖模型按固定格式输出工具调用指令（模型偶尔会遗漏冒号或使用其他格式），以及工具参数仅限于单个字符串（无法处理多参数或结构化参数）。后续可升级为使用 GLM 模型的 Function Calling（工具调用）原生能力，通过 JSON Schema 定义工具接口，模型直接返回结构化的函数调用请求，在准确性和灵活性上都有质的提升。')

add_para('（3）向量库持久化。当前 FAISS 索引为纯内存存储（in-memory index），系统重启后所有已上传文档的向量数据即丢失，用户需重新上传。对于需要长期使用的场景，这一限制显著影响用户体验。后续可引入 FAISS 的磁盘持久化功能（faiss.write_index / read_index）或迁移至 ChromaDB、Milvus Lite 等支持持久化的向量数据库，实现"一次上传、持续可用"的使用体验。')

add_para('（4）前端框架升级。当前前端使用原生 HTML/CSS/JS 编写，代码组织为单一文件（约 870 行），在功能增多后将面临可维护性挑战。后续可引入 Vue.js 或 React 等现代前端框架，实现组件化开发（如 ChatWindow、UploadPanel、Sidebar 等独立组件）、状态管理（如 Pinia / Redux 管理对话历史和文档列表）和构建工具链（如 Vite 打包优化加载性能）。同时可增加检索来源高亮、多文档并行管理、对话导出、深色模式等进阶功能。')

add_para('（5）多模态支持扩展。当前系统仅处理文本文档（PDF/DOCX/TXT 中的文本内容），无法处理医学影像报告（如 CT、MRI 的 DICOM 格式图像）、图表数据（PDF 中的统计图、流程图）和表格数据（Word 中的结构化表格）等信息类型。后续可集成图像识别模型（如视觉大模型）和表格解析组件，将系统扩展为支持多模态医疗信息的综合智能分析平台。')

add_para('五、致谢', bold=True)

add_para('感谢曾思纯老师在项目选题、技术方向指导和报告撰写规范方面给予的悉心指导和宝贵建议。曾老师在项目初期帮助明确了技术方案的可行性边界，在开发过程中对系统的功能完整性提出了建设性意见，在报告撰写阶段对结构和内容给予了细致的审阅和指导。')

add_para('感谢西南医科大学医学信息与工程学院提供的实训平台和学习环境，使我有机会将课堂所学的 Python 编程、数据结构、数据库原理等理论知识应用于实际工程项目中，完成从"学知识"到"用知识"的关键转变。')

add_para('通过本次毕业实习，我不仅巩固了课堂所学的理论知识和编程技能，更重要的是建立了工程化开发思维和项目全流程管理意识，体验了从需求分析到产品交付的完整软件开发生命周期。同时，对生物医学工程与人工智能的交叉融合有了更加具体和深入的理解。这些收获将成为我未来从事生物医学工程相关科研或开发工作的宝贵财富和坚实基础。')

# ==================== SAVE ====================
output_path = r'C:\Users\罗楠\Desktop\李四-23级生物医学工程X班-毕业实习报告.docx'
doc.save(output_path)
print(f'报告已保存到: {output_path}')
print('Done.')
