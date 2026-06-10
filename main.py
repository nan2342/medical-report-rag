"""实现agent应用"""
from langchain_openai import ChatOpenAI          # LLM接口
from langchain_core.prompts import ChatPromptTemplate  # 提示模板
from langchain_core.output_parsers import StrOutputParser  # 输出解析
from tools import tools                          # 工具列表
from document_parser import DocumentParser        # 文档解析器
from vector_store import VectorStoreManager       # 向量存储管理器
from config import config                        # 配置模块

class MedicalReportAgent:
    def __init__(self, api_key=None, model="glm-5", temperature=0.7, base_url=None):
        # 初始化LLM大语言模型
        self.llm = ChatOpenAI(model=model,temperature=temperature,api_key=api_key,base_url=base_url)
        
        # 初始化文档解析器
        self.parser = DocumentParser()

        # 初始化向量存储管理器
        self.vector_store = VectorStoreManager(api_key=api_key, base_url=base_url)
        
        # 创建工具描述文本
        tools_description = "\n".join([f"- {tool.name}: {tool.description}" for tool in tools])
        
        # 创建提示模板
        self.prompt_template = ChatPromptTemplate.from_template(
            f"""你是一个专业的医疗行业智能助手，专注于分析医疗研报和文档，并回答相关专业问题。

            对话历史：
            {{history}}

            用户问题：
            {{input}}
            
            文档检索结果：
            {{document_results}}
            
            可用工具：
            {tools_description}
            
            请根据文档内容和你的专业知识，提供详细、准确的回答。
            重要要求：
            1. 请使用纯文本格式回答，不要使用 markdown 语法（如 #、**、* 等）。
            2. 请将回答分成多个段落，每个段落集中表达一个主题，使重点清晰。
            3. 对于重要信息，可以适当使用换行来突出显示。
            
            如果用户的问题需要使用工具，请按照以下格式调用工具：
            工具名称: 参数
            
            例如：
            - 计算器: 2 + 2 * 3
            - 天气查询: 北京
            - 时间查询: (无参数)
            """
        )
        
        # 输出解析器
        self.output_parser = StrOutputParser()
        
        # 构建链，lcel链式调用
        #模板、llm、解析器
        self.chain = self.prompt_template | self.llm | self.output_parser
        
        # 对话历史
        self.history = []
    
    def run(self, user_input):
        """运行agent，处理用户输入"""
        # 构建上下文
        history_str = "\n".join([f"用户: {h[0]}\n助手: {h[1]}" for h in self.history])
        
        # 检索相关文档
        document_results = self.vector_store.search(user_input)
        
        # 调用链
        response = self.chain.invoke({
            "history": history_str,   
            "input": user_input,
            "document_results": document_results
        })
        
        # 检查是否需要调用工具
        tool_result = self._check_tool_call(response)
        
        if tool_result:
            # 更新对话历史
            self.history.append((user_input, response))
            # 添加工具结果到历史
            self.history.append(("工具调用", tool_result))
            return tool_result
        else:
            # 更新对话历史
            self.history.append((user_input, response))
            return response
    
    def _check_tool_call(self, response):
        """检查响应中是否包含工具调用"""
        for tool in tools:
            if tool.name in response: #检查工具名是否在响应中
                try:
                    if ":" in response:   #检查是否有参数分隔符
                        parts = response.split(":")  #分割工具名和参数
                        if len(parts) > 1:
                            param = parts[1].strip()  #提取参数
                            return tool.func(param)   #调用工具函数
                except Exception as e:
                    return f"工具调用错误: {str(e)}"
        return None  #没有工具调用
    
    def clear_history(self):
        """清空对话历史"""
        self.history = []
    
    def add_document(self, file_path):
        """添加文档到系统"""
        # 解析文档
        text = self.parser.parse_document(file_path)
        
        # 检查解析是否成功
        if "错误" in text:
            return text
        
        # 添加到向量存储
        result = self.vector_store.add_document(text, metadata={"file_path": file_path})
        return result
    
    def clear_documents(self):
        """清空所有文档"""
        return self.vector_store.clear()

def main():
    # 从配置模块获取参数
    API_KEY = config.get_api_key()
    MODEL = config.get_model()
    TEMPERATURE = config.get_temperature()
    BASE_URL = config.get_base_url()
    
    # 验证配置
    if not config.validate():
        print("配置验证失败，请检查.env文件")
        return
    
    # 使用配置参数初始化agent
    agent = MedicalReportAgent(api_key=API_KEY, model=MODEL, temperature=TEMPERATURE, base_url=BASE_URL)
    
    # 显示欢迎信息和命令提示
    print("=" * 50)
    print("        医疗行业研报智能助手")
    print("=" * 50)
    print("欢迎使用医疗研报智能助手！")
    print("请先上传医疗研报文档，然后提问。")
    print()
    print("可用命令：")
    print("  add_doc <文件路径>   - 上传医疗研报文档")
    print("  clear                - 清空对话历史")
    print("  clear_docs           - 清空所有已上传文档")
    print("  exit                 - 退出程序")
    print()
    print("支持的文件格式：PDF、DOCX、TXT")
    print("=" * 50)
    
    while True:
        user_input = input("你: ")
        
        if user_input.lower() == 'exit':
            print("助手: 再见！")
            break
        
        if user_input.lower() == 'clear':
            agent.clear_history()
            print("助手: 历史已清空")
            continue
        
        if user_input.lower() == 'clear_docs':
            result = agent.clear_documents()
            print(f"助手: {result}")
            continue
        
        if user_input.lower().startswith('add_doc'):
            # 提取文件路径
            parts = user_input.split(' ', 1)
            if len(parts) > 1:
                file_path = parts[1].strip()
                result = agent.add_document(file_path)
                print(f"助手: {result}")
            else:
                print("助手: 请提供文件路径")
            continue
        
        try:
            response = agent.run(user_input)
            print(f"助手: {response}\n")
        except Exception as e:
            print(f"错误: {e}")
            print("请检查OpenAI API Key是否正确配置")

if __name__ == "__main__":
    main()
