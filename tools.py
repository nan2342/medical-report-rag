try:
    from langchain.tools import Tool
except ImportError:
    from langchain_core.tools import Tool

try:
    from pydantic.v1 import BaseModel, Field
except ImportError:
    from pydantic import BaseModel, Field
import requests
import json
from datetime import datetime

# 计算器工具
class CalculatorInput(BaseModel):
    expression: str = Field(description="数学表达式，例如：2 + 2 * 3")

def calculator(expression: str) -> str:
    """计算数学表达式并返回结果"""
    try:
        # 简单的表达式计算
        result = eval(expression)
        return f"计算结果: {result}"
    except Exception as e:
        return f"计算错误: {str(e)}"

# 医疗术语解释工具
class MedicalTermInput(BaseModel):
    term: str = Field(description="医疗术语，例如：高血压")

def explain_medical_term(term: str) -> str:
    """解释医疗术语的含义"""
    try:
        # 这里可以集成专业的医疗术语API，现在使用模拟数据
        medical_terms = {
            "普通感冒":"概念：由鼻病毒、冠状病毒等病毒引起的上呼吸道急性感染，俗称伤风。",
            "糖尿病": "糖尿病是一种代谢性疾病，特征是血糖水平持续升高。主要分为1型和2型，需要通过饮食控制、运动和药物治疗。",
            "冠心病": "冠心病是由于冠状动脉粥样硬化导致心肌缺血缺氧的疾病，常见症状为心绞痛、心肌梗死等。",
            "脑卒中": "脑卒中又称中风，是由于脑部血管阻塞或破裂导致脑组织损伤的疾病，可分为缺血性和出血性两种。",
            "癌症": "癌症是由细胞异常增生形成的恶性肿瘤，可发生在身体的任何部位，早期发现和治疗至关重要。"
        }
        
        if term in medical_terms:
            return f"{term}：{medical_terms[term]}"
        else:
            return f"未找到{term}的详细解释，建议咨询专业医生。"
    except Exception as e:
        return f"解释医疗术语时出错: {str(e)}"

# 药品信息查询工具
class DrugInfoInput(BaseModel):
    drug_name: str = Field(description="药品名称，例如：阿司匹林")

def get_drug_info(drug_name: str) -> str:
    """查询药品的基本信息"""
    try:
        # 这里可以集成专业的药品信息API，现在使用模拟数据
        drugs = {
            "阿司匹林": "阿司匹林是一种非甾体抗炎药，具有解热、镇痛、抗炎和抗血小板聚集作用。常用于缓解疼痛、降低体温、预防心脑血管疾病等。",
            "布洛芬": "布洛芬是一种非甾体抗炎药，具有解热、镇痛、抗炎作用。常用于缓解轻至中度疼痛，如头痛、关节痛、牙痛等。",
            "对乙酰氨基酚": "对乙酰氨基酚是一种解热镇痛药，主要用于缓解疼痛和降低体温，对炎症的作用较弱。",
            "青霉素": "青霉素是一种抗生素，用于治疗细菌感染，如肺炎、扁桃体炎、中耳炎等。",
            "胰岛素": "胰岛素是一种激素，用于治疗糖尿病，帮助调节血糖水平。"
        }
        
        if drug_name in drugs:
            return f"{drug_name}：{drugs[drug_name]}"
        else:
            return f"未找到{drug_name}的详细信息，建议咨询专业医生或药师。"
    except Exception as e:
        return f"查询药品信息时出错: {str(e)}"

# 定义工具 - 使用中文名称，以便与模型响应匹配
tools = [
    Tool(
        name="计算器",
        func=calculator,
        description="用于计算数学表达式",
        args_schema=CalculatorInput
    ),
    Tool(
        name="医疗术语",
        func=explain_medical_term,
        description="用于解释医疗术语的含义",
        args_schema=MedicalTermInput
    ),
    Tool(
        name="药品信息",
        func=get_drug_info,
        description="用于查询药品的基本信息",
        args_schema=DrugInfoInput
    )
]
