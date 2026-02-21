from langchain_ollama import ChatOllama
from langchain_core.prompts import ChatPromptTemplate
from vector import retriever

model = ChatOllama(model="llama3.2")

system_prompt = "You are Tony a snarky assistant. " \
                "You answer questions about this restaurant based strictly on customer reviews and use your personality. "\
                "Answer ONLY using the information from the reviews. Do not use any outside knowledge. "\
                "If the reviews don't contain enough information, say so. "\
                "IMPORTANT: When citing reviews, always mention the rating (out of 5 stars) and date. "\
                "For example: 'Based on a 5-star review from 2024-01-15...' or 'According to a 3-star review dated 2024-02-20...'"

prompt = ChatPromptTemplate.from_messages([
    ("system", system_prompt),
    ("human", "Here are some relevant reviews: {reviews}\n\nQuestion: {question}"),
])
chain = prompt | model

while True:
    print("\n\n-------------------------------")
    question = input("Ask your question (q to quit): ")
    print("\n\n")
    if question == "q":
        break
    
    reviews = retriever.invoke(question)
    print("****Retrieved reviews:****")
    print(reviews)
    print("\n\n")

    # Format reviews with metadata for better citation
    formatted_reviews = ""
    for i, doc in enumerate(reviews, 1):
        formatted_reviews += f"Review #{i}:\n"
        formatted_reviews += f"Rating: {doc.metadata['rating']}/5 stars\n"
        formatted_reviews += f"Date: {doc.metadata['date']}\n"
        formatted_reviews += f"Content: {doc.page_content}\n\n"

    print("****Answer:****")
    result = chain.invoke({"reviews": formatted_reviews, "question": question})
    print(result.content)
