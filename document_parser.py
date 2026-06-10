#- **文档解析**：支持 PDF 和 Word 格式的医疗研报解析
import os
from PyPDF2 import PdfReader
from docx import Document

class DocumentParser:
    """文档解析器，支持PDF和Word格式"""
    
    SUPPORTED_FORMATS = ['.pdf', '.docx', '.txt']
    
    @staticmethod
    def is_supported_format(file_path):
        """检查文件格式是否支持"""
        _, ext = os.path.splitext(file_path)
        #lower()转小写，检查是否在列表中
        return ext.lower() in DocumentParser.SUPPORTED_FORMATS
    
    @staticmethod
    def parse_pdf(file_path):
        """解析PDF文件"""
        try:
            #实例化对象，传入文件路径
            reader = PdfReader(file_path)
            #字符串初始化，空字符串用于存储提取的文本
            text = ""
            #列表索引，获取指定页码的页面对象，遍历pdf所有页面，reader.pages返回页面列表
            for page_num in range(len(reader.pages)):
                #列表索引,获取指定页码的页面对象
                page = reader.pages[page_num]
                #字符串拼接，调用ex_text（）提取页面文本并且累加
                text += page.extract_text()
            #返回提取的完整文本
            return text
        #捕获异常，e为异常对象
        except Exception as e:
            return f"解析PDF文件时出错: {str(e)}"
    
    @staticmethod
    def parse_docx(file_path):
        """解析Word文件"""
        try:
            #实例化对象
            doc = Document(file_path)
            text = ""
            #遍历迭代对象，返回文档的段落列表
            for paragraph in doc.paragraphs:
                #字符串拼接，提取段落文本，添加换行符
                text += paragraph.text + "\n"
            return text
        except Exception as e:
            return f"解析Word文件时出错: {str(e)}"
    
    @staticmethod
    def parse_txt(file_path):
        """解析TXT文件"""
        try:
            #上下文管理器，with语句自动管理文件资源，无需手动关闭
            #r代表制度，utf-8代表指定编码
            with open(file_path, 'r', encoding='utf-8') as f:
                #读取文件内容，一次性读取整个文件内容
                text = f.read()
            #调用类方法，调用私有方法_clean_text清洗文本
            return DocumentParser._clean_text(text)
        except Exception as e:
            return f"解析TXT文件时出错: {str(e)}"
    
    @staticmethod
    #_开头的方法表示约定内部使用
    def _clean_text(text):
        """清洗文本内容"""
        # 去除多余空白和换行
        #列表推导式，过滤空行并去除每行首尾空白
        lines = [line.strip() for line in text.split('\n') if line.strip()]
        #字符串join方法，用两个换行符连接所有行
        cleaned_text = '\n\n'.join(lines)
        
        # 去除多个连续空行
        #当存在三个以上连续换行时继续处理
        while '\n\n\n' in cleaned_text:
            #字符串替换，将三个换行替换成两个
            cleaned_text = cleaned_text.replace('\n\n\n', '\n\n')
        
        return cleaned_text
    
    @staticmethod
    #根据拓展名自动选择解析器，统一入口的方法
    def parse_document(file_path):
        """根据文件扩展名解析文档"""
        try:
            #获取拓展名字
            _, ext = os.path.splitext(file_path)
            #转小写，确保拓展名匹配不区分大小写
            ext = ext.lower()
            
            #条件分支，根据拓展名调用对应的解析方法
            #静态方法，无需实例化就可以使用，每一个方法只负责一种文件格式的解析
            #parse_document作为门面方法，对外提供统一接口
            #所有方法都有异常捕捉，返回友好的错误信息
            #私有方法以_开头，约定为内部方法
            if ext == '.pdf':
                return DocumentParser.parse_pdf(file_path)
            elif ext == '.docx':
                return DocumentParser.parse_docx(file_path)
            elif ext == '.txt':
                return DocumentParser.parse_txt(file_path)
            else:
                #列表转字符串，将支持格式列表转换为逗号分隔的字符串
                return f"不支持的文件格式: {ext}。支持的格式: {', '.join(DocumentParser.SUPPORTED_FORMATS)}"
        except Exception as e:
            return f"解析文档时出错: {str(e)}"
