"""配置管理模块"""
import os
from dotenv import load_dotenv

class ConfigManager:
    """配置管理器 - 统一管理项目配置"""
    
    # 默认配置值
    DEFAULT_CONFIG = {
        'API_KEY': '01cc99cdb4644fdba78e9f65ad3af3dd.dusMxmd50tCbmtUr',
        'MODEL': 'glm-4.5-air',
        'TEMPERATURE': 0.7,
        'BASE_URL': 'https://open.bigmodel.cn/api/paas/v4/',
        'VECTOR_STORE_PATH': './vector_store',
        'CHUNK_SIZE': 1000,
        'CHUNK_OVERLAP': 200,
        'TOP_K': 3,
        'MAX_HISTORY_LENGTH': 5
    }
    
    def __init__(self, env_file='.env'):
        self.env_file = env_file
        self.config = {}
        self.load_config()
    
    def load_config(self):
        """加载配置：先从环境变量，再从.env文件"""
        # 初始化默认配置
        self.config = self.DEFAULT_CONFIG.copy()
        
        try:
            # 加载.env文件
            load_dotenv(self.env_file)
            
            # 从环境变量读取配置，覆盖默认值
            for key in self.DEFAULT_CONFIG.keys():
                env_value = os.getenv(key)
                if env_value is not None:
                    # 根据类型转换值
                    if isinstance(self.DEFAULT_CONFIG[key], int):
                        self.config[key] = int(env_value)
                    elif isinstance(self.DEFAULT_CONFIG[key], float):
                        self.config[key] = float(env_value)
                    else:
                        self.config[key] = env_value
            
            return True
        except Exception as e:
            print(f"配置加载失败: {str(e)}")
            return False
    
    def get(self, key, default=None):
        """获取配置值"""
        return self.config.get(key, default)
    
    def get_api_key(self):
        """获取API密钥"""
        return self.config.get('API_KEY', '')
    
    def get_model(self):
        """获取模型名称"""
        return self.config.get('MODEL', 'glm-4.5-air')
    
    def get_temperature(self):
        """获取温度参数"""
        return self.config.get('TEMPERATURE', 0.7)
    
    def get_base_url(self):
        """获取API基础URL"""
        return self.config.get('BASE_URL', '')
    
    def get_vector_store_path(self):
        """获取向量存储路径"""
        return self.config.get('VECTOR_STORE_PATH', './vector_store')
    
    def get_chunk_size(self):
        """获取文本分割大小"""
        return self.config.get('CHUNK_SIZE', 1000)
    
    def get_chunk_overlap(self):
        """获取文本分割重叠大小"""
        return self.config.get('CHUNK_OVERLAP', 200)
    
    def get_top_k(self):
        """获取检索数量"""
        return self.config.get('TOP_K', 3)
    
    def get_max_history_length(self):
        """获取最大历史记录长度"""
        return self.config.get('MAX_HISTORY_LENGTH', 5)
    
    def validate(self):
        """验证必要配置"""
        required_keys = ['API_KEY', 'MODEL', 'BASE_URL']
        missing_keys = [k for k in required_keys if not self.config.get(k)]
        
        if missing_keys:
            print(f"缺少必要配置: {', '.join(missing_keys)}")
            return False
        return True
    
    def print_config(self):
        """打印当前配置（隐藏敏感信息）"""
        print("\n=== 当前配置 ===")
        for key, value in self.config.items():
            if key == 'API_KEY' and value:
                print(f"{key}: {value[:10]}...")  # 隐藏部分密钥
            else:
                print(f"{key}: {value}")
        print("===============\n")

# 创建全局配置实例
config = ConfigManager()
