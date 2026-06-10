
print("hello world")
print("============")
counter=100
miles=100.0
name="J"
print(counter)
print(miles)
print(name)

print("=============")
config={
    'API_KEY':'',
    'MODEL':'glm-5',
    'TEMPERATUER':0.7,
    'BASE_URL':'https://open.bigmodel.cn/api/paas/v4/',
    'VECTOR_STORE_PATH':'./vector_store',
    'CHUNK_SIZE':1000,
    'CHUNK_OVERLAP':200,
    'TOP_K':3,
    'MAX_HISTORY_LENGTH':5
}
print(config)
print(config['MODEL'])
print(config.get('TOP_KEY'))
print(config.keys())
print(config.values)

#字典遍历
print("=============")
for Key,value in config.items():
    print(f"{Key}:{value}")

