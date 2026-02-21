import chromadb
client = chromadb.PersistentClient(path='./chrome_langchain_db')
col = client.get_collection('restaurant_reviews')
result = col.get(ids=['7'])
print(result)