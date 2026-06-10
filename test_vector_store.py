"""向量存储测试"""
from vector_store import VectorStoreManager

def test_vector_store():
    print("=== 向量存储测试 ===")
    
    # 创建向量存储管理器
    VectorStore = VectorStoreManager()
    
    # 测试空检索
    result = VectorStore.search("测试查询")
    print("空检索测试:")
    print(result)
    print()
    
    # 添加测试文档
    test_text ="""烽火燃峡谷，战意冲云天。各路英雄齐聚于此，技能碰撞交织热血，每一次走位、每一波团战，都是勇气与技巧的较量。不问出身，只凭实力说话，在兵线与防御塔之间，书写属于自己的传奇。"""
    
    add_result = VectorStore.add_document(test_text, metadata={"source": "test_report"})
    print("添加文档测试:")
    print(add_result)
    print()
    
    # 测试检索
    search_result = VectorStore.search("医疗行业趋势")
    print("检索测试:")
    print(search_result)
    
    # 测试清空
    clear_result = VectorStore.clear()
    print("\n清空测试:")
    print(clear_result)

if __name__ == '__main__':
    test_vector_store()