import streamlit as st
import pandas as pd
import os
from typing import List, Dict, Any
import re
from collections import defaultdict
import tempfile
import pickle
from datetime import datetime
from dotenv import load_dotenv

# RAG and LLM imports
try:
    from langchain_huggingface import HuggingFaceEmbeddings
    from langchain.text_splitter import RecursiveCharacterTextSplitter
    from langchain_community.vectorstores import FAISS
    from langchain.schema import Document
    from langchain_openai import ChatOpenAI
    from langchain.chains import RetrievalQA
    from langchain.prompts import PromptTemplate
    ADVANCED_RAG = True
except ImportError as e:
    print(f"Advanced RAG imports failed: {e}")
    ADVANCED_RAG = False

# Load environment variables
load_dotenv()

class ExcelRAGChatbot:
    def __init__(self, use_advanced_rag=True):
        self.use_advanced_rag = use_advanced_rag and ADVANCED_RAG
        self.documents = []
        self.vectorstore = None
        self.qa_chain = None
        self.loaded = False
        self.document_index = {}
        
        if self.use_advanced_rag:
            try:
                # Initialize embeddings model
                self.embeddings = HuggingFaceEmbeddings(
                    model_name="sentence-transformers/all-MiniLM-L6-v2",
                    model_kwargs={'device': 'cpu'}
                )
                self.text_splitter = RecursiveCharacterTextSplitter(
                    chunk_size=1000,
                    chunk_overlap=200,
                    length_function=len,
                )
            except Exception as e:
                st.warning(f"Advanced RAG initialization failed: {e}. Using simple text search.")
                self.use_advanced_rag = False
        
        # Auto-load Excel files
        self.auto_load_files()
    
    def load_excel_files(self, excel_files: List[str]) -> Dict[str, Any]:
        """Load and process Excel files into documents"""
        results = {
            "success": False,
            "message": "",
            "documents_count": 0,
            "files_processed": []
        }
        
        documents = []
        processed_files = []
        
        for file_path in excel_files:
            try:
                if not os.path.exists(file_path):
                    continue
                
                # Read Excel file
                xl_file = pd.ExcelFile(file_path)
                file_docs = 0
                
                for sheet_name in xl_file.sheet_names:
                    df = pd.read_excel(file_path, sheet_name=sheet_name)
                    
                    # Skip empty sheets
                    if df.empty:
                        continue
                    
                    # Process each row as a document
                    for idx, row in df.iterrows():
                        doc_content = self._row_to_text(row, df.columns, file_path, sheet_name, idx + 1)
                        
                        if doc_content.strip():
                            if self.use_advanced_rag:
                                # Create LangChain Document
                                doc = Document(
                                    page_content=doc_content,
                                    metadata={
                                        "source": os.path.basename(file_path),
                                        "sheet_name": sheet_name,
                                        "row_number": idx + 1,
                                        "file_path": file_path
                                    }
                                )
                                documents.append(doc)
                            else:
                                # Create simple document for basic search
                                doc = {
                                    "id": f"{file_path}_{sheet_name}_{idx}",
                                    "content": doc_content,
                                    "metadata": {
                                        "source": os.path.basename(file_path),
                                        "sheet_name": sheet_name,
                                        "row_number": idx + 1,
                                        "file_path": file_path
                                    },
                                    "row_data": row.to_dict()
                                }
                                documents.append(doc)
                            
                            file_docs += 1
                
                if file_docs > 0:
                    processed_files.append(f"{os.path.basename(file_path)} ({file_docs} records)")
                
            except Exception as e:
                st.error(f"Error processing {file_path}: {str(e)}")
                continue
        
        if documents:
            self.documents = documents
            if self.use_advanced_rag:
                self._create_vector_store()
            else:
                self._create_search_index()
            self.loaded = True
            
            results["success"] = True
            results["documents_count"] = len(documents)
            results["files_processed"] = processed_files
            results["message"] = f"Successfully loaded {len(documents)} records from {len(processed_files)} files"
        else:
            results["message"] = "No data could be extracted from the Excel files"
        
        return results
    
    def _row_to_text(self, row: pd.Series, columns: List[str], file_path: str, sheet_name: str, row_num: int) -> str:
        """Convert DataFrame row to searchable text"""
        text_parts = []
        
        # Add context information
        text_parts.append(f"File: {os.path.basename(file_path)}")
        text_parts.append(f"Sheet: {sheet_name}")
        text_parts.append(f"Row: {row_num}")
        
        # Add column data
        for col in columns:
            if pd.notna(row[col]) and str(row[col]).strip():
                value = str(row[col]).strip()
                if value and value.lower() not in ['nan', 'none', '', 'null']:
                    text_parts.append(f"{col}: {value}")
        
        return " | ".join(text_parts)
    
    def _create_vector_store(self):
        """Create FAISS vector store for advanced RAG"""
        try:
            if not self.documents:
                return
            
            # Split documents into chunks
            split_docs = self.text_splitter.split_documents(self.documents)
            
            # Create vector store
            self.vectorstore = FAISS.from_documents(
                documents=split_docs,
                embedding=self.embeddings
            )
            
        except Exception as e:
            st.error(f"Error creating vector store: {e}")
            self.use_advanced_rag = False
            self._create_search_index()
    
    def _create_search_index(self):
        """Create simple keyword-based search index"""
        self.document_index = {}
        
        for i, doc in enumerate(self.documents):
            content = doc["content"].lower() if isinstance(doc, dict) else doc.page_content.lower()
            words = re.findall(r'\b\w+\b', content)
            
            for word in words:
                if len(word) > 2:  # Only index words longer than 2 characters
                    if word not in self.document_index:
                        self.document_index[word] = []
                    self.document_index[word].append(i)
    
    def setup_llm(self, api_key: str = None, model: str = "gpt-3.5-turbo"):
        """Setup LLM for answer generation"""
        if not self.use_advanced_rag:
            return False
        
        try:
            if api_key:
                os.environ["OPENAI_API_KEY"] = api_key
                
                # Create LLM
                llm = ChatOpenAI(
                    model=model,
                    temperature=0.3,
                    openai_api_key=api_key
                )
                
                # Create custom prompt
                prompt_template = """
                You are an AI assistant analyzing Excel data. Use the following context to answer the question.
                
                Context: {context}
                
                Question: {question}
                
                Instructions:
                - Provide a clear, specific answer based on the Excel data
                - Include relevant details from the data
                - If the information is not in the context, say so
                - Format your response in a professional manner
                - Cite specific rows, files, or sheets when relevant
                
                Answer:
                """
                
                prompt = PromptTemplate(
                    template=prompt_template,
                    input_variables=["context", "question"]
                )
                
                # Create QA chain
                self.qa_chain = RetrievalQA.from_chain_type(
                    llm=llm,
                    chain_type="stuff",
                    retriever=self.vectorstore.as_retriever(search_kwargs={"k": 5}),
                    chain_type_kwargs={"prompt": prompt},
                    return_source_documents=True
                )
                
                return True
            else:
                return False
                
        except Exception as e:
            st.error(f"Error setting up LLM: {e}")
            return False
    
    def query(self, question: str) -> Dict[str, Any]:
        """Query the chatbot and get response"""
        if not self.loaded:
            return {
                "answer": "Please load Excel files first.",
                "sources": [],
                "method": "error"
            }
        
        if self.use_advanced_rag and self.qa_chain:
            return self._query_with_llm(question)
        elif self.use_advanced_rag and self.vectorstore:
            return self._query_with_embeddings(question)
        else:
            return self._query_simple_search(question)
    
    def _query_with_llm(self, question: str) -> Dict[str, Any]:
        """Query using LLM with RAG"""
        try:
            result = self.qa_chain({"query": question})
            
            return {
                "answer": result["result"],
                "sources": [doc.metadata for doc in result["source_documents"]],
                "method": "llm_rag"
            }
        except Exception as e:
            st.error(f"LLM query error: {e}")
            return self._query_with_embeddings(question)
    
    def _query_with_embeddings(self, question: str) -> Dict[str, Any]:
        """Query using embeddings without LLM"""
        try:
            # Get relevant documents
            docs = self.vectorstore.similarity_search(question, k=5)
            
            if not docs:
                return {
                    "answer": "No relevant information found in the Excel data.",
                    "sources": [],
                    "method": "embeddings"
                }
            
            # Generate simple response
            answer_parts = ["Based on your Excel data:\n"]
            sources = []
            
            for i, doc in enumerate(docs, 1):
                content_lines = doc.page_content.split(" | ")
                relevant_info = [line for line in content_lines if any(word in line.lower() for word in question.lower().split())]
                
                if relevant_info:
                    answer_parts.append(f"{i}. {' | '.join(relevant_info[:3])}")
                else:
                    answer_parts.append(f"{i}. {' | '.join(content_lines[:3])}")
                
                sources.append(doc.metadata)
            
            return {
                "answer": "\n".join(answer_parts),
                "sources": sources,
                "method": "embeddings"
            }
            
        except Exception as e:
            st.error(f"Embeddings query error: {e}")
            return self._query_simple_search(question)
    
    def _query_simple_search(self, question: str) -> Dict[str, Any]:
        """Query using simple keyword search"""
        query_words = re.findall(r'\b\w+\b', question.lower())
        doc_scores = defaultdict(float)
        
        # Score documents based on keyword matches
        for word in query_words:
            if word in self.document_index:
                for doc_idx in self.document_index[word]:
                    doc_scores[doc_idx] += 1
        
        # Get top documents
        sorted_docs = sorted(doc_scores.items(), key=lambda x: x[1], reverse=True)
        top_docs = []
        
        for doc_idx, score in sorted_docs[:5]:
            if score > 0:
                top_docs.append(self.documents[doc_idx])
        
        if not top_docs:
            # If no matches, return first few documents
            top_docs = self.documents[:3]
        
        # Generate response
        answer_parts = ["Based on your Excel data:\n"]
        sources = []
        
        for i, doc in enumerate(top_docs, 1):
            metadata = doc["metadata"]
            row_data = doc["row_data"]
            
            # Extract relevant information
            relevant_fields = []
            for key, value in row_data.items():
                if pd.notna(value) and str(value).strip():
                    value_str = str(value).strip()
                    if any(word in key.lower() or word in value_str.lower() for word in query_words):
                        relevant_fields.append(f"{key}: {value_str}")
            
            if relevant_fields:
                answer_parts.append(f"{i}. From {metadata['source']} (Row {metadata['row_number']}):")
                answer_parts.extend([f"   - {field}" for field in relevant_fields[:3]])
            
            sources.append(metadata)
        
            return {
                "answer": "\n".join(answer_parts),
                "sources": sources,
                "method": "simple_search"
            }
    
    def auto_load_files(self):
        """Automatically detect and load Excel files in the current directory"""
        try:
            # Look for Excel files in current directory
            excel_extensions = ['.xlsx', '.xls']
            excel_files = []
            
            for file in os.listdir('.'):
                if any(file.lower().endswith(ext) for ext in excel_extensions):
                    excel_files.append(file)
            
            if excel_files:
                result = self.load_excel_files(excel_files)
                return result["success"]
            return False
        except Exception as e:
            return False# Initialize the chatbot
@st.cache_resource
def get_chatbot():
    return ExcelRAGChatbot()

# Streamlit App
def main():
    st.set_page_config(
        page_title="Excel RAG Chatbot",
        page_icon="🤖",
        layout="wide"
    )
    
    st.title("🤖 Excel RAG Chatbot")
    st.markdown("Ask questions about your Excel data using advanced RAG and LLM technology")
    
    # Initialize chatbot
    chatbot = get_chatbot()
    
    # Show auto-load status
    if chatbot.loaded:
        st.success("🚀 Excel files automatically loaded and ready for questions!")
    else:
        st.info("Looking for Excel files in the current directory...")
    
    # Sidebar for configuration
    with st.sidebar:
        st.header("⚙️ Configuration")
        
        # File loading section
        st.subheader("📁 Excel Data")
        
        # Check for existing Excel files
        excel_files_in_dir = [f for f in os.listdir('.') if f.lower().endswith(('.xlsx', '.xls'))]
        
        if excel_files_in_dir:
            st.success(f"Found {len(excel_files_in_dir)} Excel files:")
            for file in excel_files_in_dir:
                st.write(f"📊 {file}")
        
        if not chatbot.loaded and excel_files_in_dir:
            if st.button("🔄 Reload Excel Files", type="secondary", use_container_width=True):
                with st.spinner("Reloading Excel files..."):
                    result = chatbot.load_excel_files(excel_files_in_dir)
                    
                    if result["success"]:
                        st.success(f"✅ {result['message']}")
                        st.rerun()
                    else:
                        st.error(f"❌ {result['message']}")
        elif not excel_files_in_dir:
            st.warning("⚠️ No Excel files found in current directory")
        
        # LLM Configuration
        st.subheader("🧠 LLM Setup (Optional)")
        
        api_key = st.text_input(
            "OpenAI API Key",
            type="password",
            help="Enter your OpenAI API key for enhanced responses"
        )
        
        model_choice = st.selectbox(
            "Model",
            ["gpt-3.5-turbo", "gpt-4", "gpt-4-turbo-preview"],
            help="Choose the OpenAI model"
        )
        
        if st.button("🚀 Setup LLM") and api_key:
            with st.spinner("Setting up LLM..."):
                success = chatbot.setup_llm(api_key, model_choice)
                if success:
                    st.success("✅ LLM setup complete!")
                else:
                    st.error("❌ LLM setup failed")
        
        # Status
        st.subheader("📊 Status")
        if chatbot.loaded:
            st.success(f"✅ Data auto-loaded ({len(chatbot.documents)} records)")
        else:
            st.warning("⚠️ No data loaded")
        
        if chatbot.use_advanced_rag:
            if chatbot.qa_chain:
                st.success("✅ LLM with RAG active")
            elif chatbot.vectorstore:
                st.info("ℹ️ Embeddings search active")
            else:
                st.warning("⚠️ Setting up RAG...")
        else:
            st.info("ℹ️ Simple search mode")
    
    # Main chat interface
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.subheader("💬 Chat Interface")
        
        # Initialize chat history
        if "messages" not in st.session_state:
            st.session_state.messages = []
        
        # Display chat messages
        for message in st.session_state.messages:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])
                if "sources" in message and message["sources"]:
                    with st.expander("📚 Sources"):
                        for source in message["sources"]:
                            st.write(f"• {source.get('source', 'Unknown')} - Sheet: {source.get('sheet_name', 'Unknown')} - Row: {source.get('row_number', 'Unknown')}")
        
        # Chat input
        if prompt := st.chat_input("Ask about your Excel data..."):
            # Add user message
            st.session_state.messages.append({"role": "user", "content": prompt})
            with st.chat_message("user"):
                st.markdown(prompt)
            
            # Get response
            with st.chat_message("assistant"):
                with st.spinner("Thinking..."):
                    response = chatbot.query(prompt)
                    
                    st.markdown(response["answer"])
                    
                    # Add assistant message with sources
                    st.session_state.messages.append({
                        "role": "assistant",
                        "content": response["answer"],
                        "sources": response.get("sources", []),
                        "method": response.get("method", "unknown")
                    })
                    
                    # Show sources
                    if response.get("sources"):
                        with st.expander("📚 Sources"):
                            for source in response["sources"]:
                                st.write(f"• {source.get('source', 'Unknown')} - Sheet: {source.get('sheet_name', 'Unknown')} - Row: {source.get('row_number', 'Unknown')}")
    
    with col2:
        st.subheader("💡 Sample Questions")
        
        sample_questions = [
            "What are the main issues in the stiff vertical movement data?",
            "Show me all entries with problems or errors",
            "What design changes are mentioned?",
            "List items by organization",
            "What are the common status types?",
            "Show me high priority items",
            "What products have issues?",
            "Summarize the main problems"
        ]
        
        for question in sample_questions:
            if st.button(question, key=f"sample_{question[:20]}"):
                # Add question to chat
                st.session_state.messages.append({"role": "user", "content": question})
                st.rerun()
        
        st.subheader("📈 Data Overview")
        if chatbot.loaded:
            st.metric("Total Records", len(chatbot.documents))
            st.metric("Search Method", 
                     "Advanced RAG" if chatbot.use_advanced_rag else "Simple Search")
            st.metric("LLM Status", 
                     "Active" if chatbot.qa_chain else "Not Setup")

if __name__ == "__main__":
    main()
