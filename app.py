import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import os
import json
import pandas as pd
from langchain_ollama import OllamaEmbeddings, ChatOllama
from langchain_chroma import Chroma
from langchain_core.documents import Document
from langchain_core.prompts import ChatPromptTemplate
import pdfplumber


class MultiFileRAGChat:
    def __init__(self, root):
        self.root = root
        self.root.title("Multi-File RAG Chat Application")
        self.root.geometry("900x800")

        # Default configuration
        self.script_dir = os.path.dirname(os.path.abspath(__file__))
        self.default_db_location = os.path.join(self.script_dir, "chat_db")
        self.db_location = self.default_db_location
        self.uploaded_files = []
        self.vector_store = None
        self.embeddings = OllamaEmbeddings(model="mxbai-embed-large")

        # Default system prompt
        self.default_system_prompt = (
            "You are Tony a snarky assistant. "
            "You answer questions based strictly on the provided documents and use your personality. "
            "Answer ONLY using the information from the documents. Do not use any outside knowledge. "
            "If the documents don't contain enough information, say so. "
            "IMPORTANT: When citing information, always mention the source file and details. "
            "For example: 'Based on data from sales.csv...' or 'According to reviews.csv...'"
        )

        # Initialize UI
        self.create_widgets()

        # Initialize vector store
        self.initialize_vector_store()

        # Load previously uploaded files
        self.load_uploaded_files()

    def create_widgets(self):
        # Main container with two panels
        main_container = ttk.PanedWindow(self.root, orient=tk.VERTICAL)
        main_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # ===== TOP PANEL - Configuration =====
        config_frame = ttk.LabelFrame(main_container, text="Configuration", padding=10)
        main_container.add(config_frame, weight=1)

        # Database location
        db_frame = ttk.Frame(config_frame)
        db_frame.pack(fill=tk.X, pady=5)

        ttk.Label(db_frame, text="Database:").pack(side=tk.LEFT, padx=5)
        self.db_entry = ttk.Entry(db_frame, width=40)
        self.db_entry.insert(0, self.default_db_location)
        self.db_entry.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)

        ttk.Button(db_frame, text="Browse", command=self.browse_database).pack(side=tk.LEFT, padx=5)

        # Uploaded files list
        files_frame = ttk.Frame(config_frame)
        files_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        ttk.Label(files_frame, text="Uploaded Files:").pack(anchor=tk.W)

        # Listbox with scrollbar
        list_container = ttk.Frame(files_frame)
        list_container.pack(fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(list_container)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.files_listbox = tk.Listbox(list_container, height=4, yscrollcommand=scrollbar.set)
        self.files_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.files_listbox.yview)

        # Upload and Clear buttons
        buttons_frame = ttk.Frame(config_frame)
        buttons_frame.pack(fill=tk.X, pady=5)

        ttk.Button(buttons_frame, text="Upload File", command=self.upload_file).pack(side=tk.LEFT, padx=5)
        ttk.Button(buttons_frame, text="Clear Database", command=self.clear_database).pack(side=tk.LEFT, padx=5)

        # System prompt
        prompt_frame = ttk.Frame(config_frame)
        prompt_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        ttk.Label(prompt_frame, text="System Prompt:").pack(anchor=tk.W)

        self.system_prompt_text = scrolledtext.ScrolledText(prompt_frame, height=4, wrap=tk.WORD)
        self.system_prompt_text.insert(1.0, self.default_system_prompt)
        self.system_prompt_text.pack(fill=tk.BOTH, expand=True)

        # Model and K value
        settings_frame = ttk.Frame(config_frame)
        settings_frame.pack(fill=tk.X, pady=5)

        ttk.Label(settings_frame, text="Model:").pack(side=tk.LEFT, padx=5)
        self.model_var = tk.StringVar(value="llama3.2")
        model_entry = ttk.Entry(settings_frame, textvariable=self.model_var, width=20)
        model_entry.pack(side=tk.LEFT, padx=5)

        ttk.Label(settings_frame, text="K:").pack(side=tk.LEFT, padx=(20, 5))
        self.k_var = tk.StringVar(value="25")
        k_spinbox = ttk.Spinbox(settings_frame, textvariable=self.k_var, from_=1, to=100, width=10)
        k_spinbox.pack(side=tk.LEFT, padx=5)

        # ===== BOTTOM PANEL - Chat =====
        chat_frame = ttk.LabelFrame(main_container, text="Chat", padding=10)
        main_container.add(chat_frame, weight=2)

        # Chat history
        self.chat_history = scrolledtext.ScrolledText(chat_frame, wrap=tk.WORD, state=tk.DISABLED,
                                                      height=20, bg="#f0f0f0")
        self.chat_history.pack(fill=tk.BOTH, expand=True, pady=5)

        # Configure text tags for styling
        self.chat_history.tag_config("user", justify=tk.RIGHT, background="#D1E7FF",
                                     foreground="#000000", spacing1=5, spacing3=5)
        self.chat_history.tag_config("assistant", justify=tk.LEFT, background="#E8E8E8",
                                     foreground="#000000", spacing1=5, spacing3=5)
        self.chat_history.tag_config("user_label", justify=tk.RIGHT, foreground="#0066CC",
                                     font=("TkDefaultFont", 9, "bold"))
        self.chat_history.tag_config("assistant_label", justify=tk.LEFT, foreground="#006600",
                                     font=("TkDefaultFont", 9, "bold"))

        # Input area
        input_frame = ttk.Frame(chat_frame)
        input_frame.pack(fill=tk.X, pady=5)

        self.message_entry = ttk.Entry(input_frame)
        self.message_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.message_entry.bind("<Return>", lambda e: self.send_message())

        ttk.Button(input_frame, text="Send", command=self.send_message).pack(side=tk.LEFT)

    def initialize_vector_store(self):
        """Initialize or load the vector store"""
        try:
            self.db_location = self.db_entry.get()

            self.vector_store = Chroma(
                collection_name="multi_file_rag",
                persist_directory=self.db_location,
                embedding_function=self.embeddings
            )
        except Exception as e:
            messagebox.showerror("Error", f"Failed to initialize vector store: {str(e)}")

    def browse_database(self):
        """Browse for database directory"""
        directory = filedialog.askdirectory(title="Select Database Directory")
        if directory:
            self.db_entry.delete(0, tk.END)
            self.db_entry.insert(0, directory)
            self.initialize_vector_store()
            self.load_uploaded_files()

    def get_uploaded_files_path(self):
        """Get path to uploaded files JSON"""
        return os.path.join(self.db_location, "uploaded_files.json")

    def save_uploaded_files(self):
        """Save uploaded files list to JSON"""
        try:
            os.makedirs(self.db_location, exist_ok=True)
            with open(self.get_uploaded_files_path(), 'w') as f:
                json.dump(self.uploaded_files, f)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save uploaded files: {str(e)}")

    def load_uploaded_files(self):
        """Load uploaded files list from JSON"""
        try:
            files_path = self.get_uploaded_files_path()
            if os.path.exists(files_path):
                with open(files_path, 'r') as f:
                    self.uploaded_files = json.load(f)
                self.update_files_listbox()
        except Exception as e:
            print(f"No previous files to load: {str(e)}")

    def update_files_listbox(self):
        """Update the files listbox with current uploaded files"""
        self.files_listbox.delete(0, tk.END)
        for file_info in self.uploaded_files:
            self.files_listbox.insert(tk.END, f"- {file_info['filename']}")

    def upload_file(self):
        """Open file dialog and dispatch to the correct processor based on extension"""
        file_path = filedialog.askopenfilename(
            title="Select File",
            filetypes=[
                ("Supported Files", "*.csv *.xlsx *.xls *.pdf"),
                ("CSV Files", "*.csv"),
                ("Excel Files", "*.xlsx *.xls"),
                ("PDF Files", "*.pdf"),
                ("All Files", "*.*"),
            ]
        )
        if not file_path:
            return

        ext = os.path.splitext(file_path)[1].lower()
        if ext == ".csv":
            self._process_csv(file_path)
        elif ext in (".xlsx", ".xls"):
            self._process_excel(file_path)
        elif ext == ".pdf":
            self._process_pdf(file_path)
        else:
            messagebox.showwarning("Unsupported", f"File type '{ext}' is not supported.")

    def _confirm_reupload(self, filename):
        """Return False if file already exists and user declines re-upload"""
        if any(f['filename'] == filename for f in self.uploaded_files):
            return messagebox.askyesno(
                "File Already Exists",
                f"{filename} has already been uploaded. Upload again?"
            )
        return True

    def _finalize_upload(self, documents, ids, file_info):
        """Add documents to vector store and update UI"""
        self.vector_store.add_documents(documents=documents, ids=ids)
        filename = file_info["filename"]
        self.uploaded_files = [f for f in self.uploaded_files if f['filename'] != filename]
        self.uploaded_files.append(file_info)
        self.save_uploaded_files()
        self.update_files_listbox()

    def _process_csv(self, file_path):
        """Process a CSV file — one document per row"""
        filename = os.path.basename(file_path)
        if not self._confirm_reupload(filename):
            return
        try:
            df = pd.read_csv(file_path)
            if df.empty:
                messagebox.showwarning("Warning", "The CSV file is empty.")
                return

            documents, ids = [], []
            for i, row in df.iterrows():
                content_parts = []
                metadata = {"source_file": filename, "source_path": file_path, "row_number": i}
                for col in df.columns:
                    value = str(row[col])
                    content_parts.append(f"{col}: {value}")
                    metadata[col] = value
                documents.append(Document(
                    page_content=" | ".join(content_parts),
                    metadata=metadata,
                    id=f"{filename}_{i}"
                ))
                ids.append(f"{filename}_{i}")

            self._finalize_upload(documents, ids, {
                "filename": filename, "path": file_path,
                "type": "csv", "rows": len(df)
            })
            messagebox.showinfo("Success", f"Uploaded {filename}\n{len(df)} rows processed.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to process CSV: {str(e)}")

    def _process_excel(self, file_path):
        """Process an Excel file — one document per row, tab name stored in metadata"""
        filename = os.path.basename(file_path)
        if not self._confirm_reupload(filename):
            return
        try:
            xl = pd.ExcelFile(file_path)
            documents, ids = [], []
            total_rows = 0

            for sheet_name in xl.sheet_names:
                df = xl.parse(sheet_name)
                if df.empty:
                    continue
                for i, row in df.iterrows():
                    content_parts = []
                    metadata = {
                        "source_file": filename,
                        "source_path": file_path,
                        "tab": sheet_name,
                        "row_number": i,
                    }
                    for col in df.columns:
                        value = str(row[col])
                        content_parts.append(f"{col}: {value}")
                        metadata[col] = value
                    doc_id = f"{filename}_{sheet_name}_{i}"
                    documents.append(Document(
                        page_content=" | ".join(content_parts),
                        metadata=metadata,
                        id=doc_id
                    ))
                    ids.append(doc_id)
                    total_rows += 1

            if not documents:
                messagebox.showwarning("Warning", "No data found in any sheet.")
                return

            self._finalize_upload(documents, ids, {
                "filename": filename, "path": file_path,
                "type": "excel", "sheets": xl.sheet_names, "rows": total_rows
            })
            messagebox.showinfo("Success",
                                f"Uploaded {filename}\n{total_rows} rows across {len(xl.sheet_names)} sheet(s).")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to process Excel: {str(e)}")

    def _process_pdf(self, file_path):
        """Process a PDF — text and tables extracted per page, page number stored in metadata"""
        filename = os.path.basename(file_path)
        if not self._confirm_reupload(filename):
            return
        try:
            documents, ids = [], []

            with pdfplumber.open(file_path) as pdf:
                for page_num, page in enumerate(pdf.pages, 1):
                    base_meta = {
                        "source_file": filename,
                        "source_path": file_path,
                        "page_number": page_num,
                    }

                    # Extract plain text
                    text = page.extract_text() or ""
                    if text.strip():
                        doc_id = f"{filename}_p{page_num}_text"
                        documents.append(Document(
                            page_content=text,
                            metadata={**base_meta, "content_type": "text"},
                            id=doc_id
                        ))
                        ids.append(doc_id)

                    # Extract tables
                    for t_idx, table in enumerate(page.extract_tables()):
                        if not table:
                            continue
                        rows_text = [
                            " | ".join(str(cell) if cell else "" for cell in row)
                            for row in table
                        ]
                        doc_id = f"{filename}_p{page_num}_table{t_idx}"
                        documents.append(Document(
                            page_content="\n".join(rows_text),
                            metadata={**base_meta, "content_type": "table"},
                            id=doc_id
                        ))
                        ids.append(doc_id)

            if not documents:
                messagebox.showwarning("Warning", "No extractable content found in the PDF.")
                return

            num_pages = page_num
            self._finalize_upload(documents, ids, {
                "filename": filename, "path": file_path,
                "type": "pdf", "pages": num_pages
            })
            messagebox.showinfo("Success",
                                f"Uploaded {filename}\n{len(documents)} chunks from {num_pages} page(s).")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to process PDF: {str(e)}")

    def clear_database(self):
        """Clear the entire database"""
        response = messagebox.askyesno(
            "Confirm Clear",
            "Are you sure you want to clear the entire database?\nThis will delete all uploaded files and embeddings."
        )

        if not response:
            return

        try:
            # Drop the collection instead of deleting the directory —
            # shutil.rmtree would fail on Windows because ChromaDB keeps
            # chroma.sqlite3 locked while the client is alive.
            if self.vector_store is not None:
                self.vector_store.delete_collection()
                self.vector_store = None

            # Remove the uploaded_files.json tracker
            files_path = self.get_uploaded_files_path()
            if os.path.exists(files_path):
                os.remove(files_path)

            # Recreate an empty collection in the same directory
            self.initialize_vector_store()

            # Clear uploaded files list
            self.uploaded_files = []
            self.update_files_listbox()

            # Clear chat history
            self.chat_history.config(state=tk.NORMAL)
            self.chat_history.delete(1.0, tk.END)
            self.chat_history.config(state=tk.DISABLED)

            messagebox.showinfo("Success", "Database cleared successfully!")

        except Exception as e:
            messagebox.showerror("Error", f"Failed to clear database: {str(e)}")

    def format_documents_for_llm(self, docs):
        """Format retrieved documents with metadata"""
        formatted = ""
        for i, doc in enumerate(docs, 1):
            m = doc.metadata
            formatted += f"Document #{i}:\n"
            formatted += f"Source: {m.get('source_file', 'Unknown')}\n"
            if "tab" in m:
                formatted += f"Tab: {m['tab']}\n"
                formatted += f"Row: {m.get('row_number', 'Unknown')}\n"
            elif "page_number" in m:
                formatted += f"Page: {m['page_number']}\n"
                formatted += f"Content type: {m.get('content_type', 'text')}\n"
            else:
                formatted += f"Row: {m.get('row_number', 'Unknown')}\n"
            formatted += f"Content: {doc.page_content}\n\n"
        return formatted

    def add_message_to_chat(self, message, sender="user"):
        """Add a message to the chat history with styling"""
        self.chat_history.config(state=tk.NORMAL)

        if sender == "user":
            self.chat_history.insert(tk.END, "[You]\n", "user_label")
            self.chat_history.insert(tk.END, f"{message}\n\n", "user")
        else:
            self.chat_history.insert(tk.END, "[Assistant]\n", "assistant_label")
            self.chat_history.insert(tk.END, f"{message}\n\n", "assistant")

        self.chat_history.config(state=tk.DISABLED)
        self.chat_history.see(tk.END)

    def send_message(self):
        """Send a message and get response from LLM"""
        user_input = self.message_entry.get().strip()

        if not user_input:
            return

        # Check if any files uploaded
        if not self.uploaded_files:
            messagebox.showwarning("No Files", "Please upload at least one file (CSV, Excel, or PDF) first.")
            return

        # Clear input
        self.message_entry.delete(0, tk.END)

        # Display user message
        self.add_message_to_chat(user_input, "user")

        try:
            # Get configuration
            system_prompt = self.system_prompt_text.get(1.0, tk.END).strip()
            model_name = self.model_var.get()
            k_value = int(self.k_var.get())

            # Create retriever
            retriever = self.vector_store.as_retriever(
                search_kwargs={"k": k_value}
            )

            # Retrieve documents
            docs = retriever.invoke(user_input)

            # Format documents
            formatted_docs = self.format_documents_for_llm(docs)

            # Create prompt
            prompt = ChatPromptTemplate.from_messages([
                ("system", system_prompt),
                ("human", "Here are some relevant documents: {documents}\n\nQuestion: {question}"),
            ])

            # Create model and chain
            model = ChatOllama(model=model_name)
            chain = prompt | model

            # Get response
            result = chain.invoke({"documents": formatted_docs, "question": user_input})

            # Display assistant response
            self.add_message_to_chat(result.content, "assistant")

        except Exception as e:
            messagebox.showerror("Error", f"Failed to get response: {str(e)}")
            self.add_message_to_chat(f"Error: {str(e)}", "assistant")


def main():
    root = tk.Tk()
    app = MultiFileRAGChat(root)
    root.mainloop()


if __name__ == "__main__":
    main()
