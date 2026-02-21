import chromadb
client = chromadb.PersistentClient(path='./chat_db')

# List all collections
collections = client.list_collections()
for col in collections:
    print(f"Collection name: {col.name}")

col = client.get_collection('multi_file_rag')
#result = col.get(ids=['7'])
#print(result)



# Get all documents with metadata
results = col.get()

# Display all documents and their metadata
for i, doc_id in enumerate(results['ids']):
    if doc_id.__contains__("RACM") and results['metadatas'][i]['tab']!= 'Legend & Definitions':
        print(f"\n--- Document {i+1} ---")
        print(f"ID: {doc_id}")
        print(f"Metadata: {results['metadatas'][i]}")
        print(f"Document: {results['documents'][i][:200]}...")  # First 200 chars