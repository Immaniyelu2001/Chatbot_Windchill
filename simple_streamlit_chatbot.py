import streamlit as st
import pandas as pd
import os
from typing import List, Dict, Any
import re
from collections import defaultdict
from datetime import datetime, timedelta
from dotenv import load_dotenv
import dateutil.parse            # If we don't have enough relevant info, add some general fields
            if len(status_fields) + len(relevant_fields) < 3:
                for key, value in general_fields[:2]:
                    response_parts.append(f"   • **{key}**: {value}")
        
        return "\n".join(response_parts)
    
    def generate_llm_response(self, question: str, relevant_docs: List[Dict]) -> str:
        """Generate LLM-enhanced response with better reasoning"""
        if not self.use_llm or not self.llm:
            return self.generate_response(question, relevant_docs)
        
        if not relevant_docs:
            return "I couldn't find relevant information in your Excel files for this question."
        
        # Prepare context data for LLM
        context_data = []
        for doc in relevant_docs:
            metadata = doc["metadata"]
            row_data = doc["row_data"]
            
            # Format document data
            doc_info = f"Source: {metadata['source']} (Sheet: {metadata['sheet_name']}, Row: {metadata['row_number']})\n"
            
            # Add non-empty fields
            fields = []
            for key, value in row_data.items():
                if pd.notna(value) and str(value).strip():
                    fields.append(f"{key}: {str(value).strip()}")
            
            doc_info += "Data: " + " | ".join(fields)
            context_data.append(doc_info)
        
        # Create the prompt for LLM
        context_text = "\n\n".join(context_data)
        
        prompt_template = """You are an intelligent assistant analyzing Excel data about product design changes and engineering projects. 

Based on the following data from Excel files, please provide a comprehensive and well-reasoned answer to the user's question.

CONTEXT DATA:
{context}

USER QUESTION: {question}

Please provide a response that:
1. Directly answers the user's question
2. Highlights relevant status information (State, Change Status, etc.) when available
3. Identifies key patterns or insights from the data
4. Uses clear, professional language
5. Cites specific sources when referencing data points

ANSWER:"""

        try:
            # Use LLM to generate response
            prompt = prompt_template.format(context=context_text, question=question)
            messages = [
                SystemMessage(content="You are a helpful assistant specialized in analyzing Excel data about product design changes."),
                HumanMessage(content=prompt)
            ]
            
            response = self.llm(messages)
            return response.content
            
        except Exception as e:
            print(f"LLM generation failed: {e}")
            # Fallback to template-based response
            return self.generate_response(question, relevant_docs)_parser

# LLM imports
try:
    from langchain_openai import ChatOpenAI
    from langchain.prompts import PromptTemplate
    from langchain.schema import HumanMessage, SystemMessage
    LLM_AVAILABLE = True
except ImportError as e:
    print(f"LLM imports failed: {e}")
    LLM_AVAILABLE = False

# Load environment variables
load_dotenv()

class SimpleExcelChatbot:
    """Simple Excel chatbot with keyword-based search and LLM-enhanced response generation"""
    
    def __init__(self, use_llm=True):
        self.documents = []
        self.document_index = {}
        self.loaded = False
        self.excel_data = {}
        
        # Initialize LLM if available and requested
        self.use_llm = use_llm and LLM_AVAILABLE
        self.llm = None
        
        if self.use_llm:
            try:
                # Initialize OpenAI LLM
                openai_api_key = os.getenv("OPENAI_API_KEY")
                if openai_api_key:
                    self.llm = ChatOpenAI(
                        temperature=0.3,
                        model_name="gpt-3.5-turbo",
                        openai_api_key=openai_api_key
                    )
                    print("✅ LLM initialized successfully")
                else:
                    print("⚠️ OPENAI_API_KEY not found. LLM features disabled.")
                    self.use_llm = False
            except Exception as e:
                print(f"❌ LLM initialization failed: {e}")
                self.use_llm = False
        self.auto_load_files()
    
    def load_excel_files(self, excel_files: List[str]) -> Dict[str, Any]:
        """Load and process Excel files"""
        results = {
            "success": False,
            "message": "",
            "documents_count": 0,
            "files_processed": []
        }
        
        documents = []
        processed_files = []
        self.excel_data = {}
        
        for file_path in excel_files:
            try:
                if not os.path.exists(file_path):
                    continue
                
                # Read Excel file
                xl_file = pd.ExcelFile(file_path)
                file_data = {}
                file_docs = 0
                
                for sheet_name in xl_file.sheet_names:
                    df = pd.read_excel(file_path, sheet_name=sheet_name)
                    
                    if df.empty:
                        continue
                    
                    file_data[sheet_name] = df
                    
                    # Process each row as a document
                    for idx, row in df.iterrows():
                        doc_content = self._create_document_text(row, df.columns, file_path, sheet_name, idx + 1)
                        
                        if doc_content.strip():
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
                    self.excel_data[file_path] = file_data
                    processed_files.append(f"{os.path.basename(file_path)} ({file_docs} records)")
                
            except Exception as e:
                st.error(f"Error processing {file_path}: {str(e)}")
                continue
        
        if documents:
            self.documents = documents
            self._create_search_index()
            self.loaded = True
            
            results["success"] = True
            results["documents_count"] = len(documents)
            results["files_processed"] = processed_files
            results["message"] = f"Successfully loaded {len(documents)} records from {len(processed_files)} files"
        else:
            results["message"] = "No data could be extracted from the Excel files"
        
        return results
    
    def _create_document_text(self, row: pd.Series, columns: List[str], file_path: str, sheet_name: str, row_num: int) -> str:
        """Convert row to searchable text"""
        text_parts = []
        
        # Add metadata
        text_parts.append(f"File: {os.path.basename(file_path)}")
        text_parts.append(f"Sheet: {sheet_name}")
        text_parts.append(f"Row: {row_num}")
        
        # Add data
        for col in columns:
            if pd.notna(row[col]) and str(row[col]).strip():
                value = str(row[col]).strip()
                if value and value.lower() not in ['nan', 'none', '', 'null']:
                    text_parts.append(f"{col}: {value}")
        
        return " | ".join(text_parts)
    
    def _create_search_index(self):
        """Create keyword index for fast searching"""
        self.document_index = {}
        
        for i, doc in enumerate(self.documents):
            content = doc["content"].lower()
            words = re.findall(r'\b\w+\b', content)
            
            for word in words:
                if len(word) > 2:
                    if word not in self.document_index:
                        self.document_index[word] = []
                    self.document_index[word].append(i)
    
    def search_documents(self, query: str, top_k: int = 5) -> List[Dict]:
        """Search for relevant documents"""
        if not self.loaded:
            return []
        
        query_words = re.findall(r'\b\w+\b', query.lower())
        doc_scores = defaultdict(float)
        
        # Score documents
        for word in query_words:
            if word in self.document_index:
                for doc_idx in self.document_index[word]:
                    doc_scores[doc_idx] += 1
        
        # Sort and return top documents
        sorted_docs = sorted(doc_scores.items(), key=lambda x: x[1], reverse=True)
        
        results = []
        for doc_idx, score in sorted_docs[:top_k]:
            if score > 0:
                results.append(self.documents[doc_idx])
        
        # If no matches, return first few documents
        if not results:
            results = self.documents[:top_k]
        
        return results
    
    def generate_response(self, question: str, relevant_docs: List[Dict]) -> str:
        """Generate response based on retrieved documents"""
        if not relevant_docs:
            return "I couldn't find relevant information in your Excel files for this question."
        
        # Extract query keywords for highlighting relevant information
        query_words = set(re.findall(r'\b\w+\b', question.lower()))
        
        response_parts = ["Based on your Excel data, here's what I found:\n"]
        
        for i, doc in enumerate(relevant_docs, 1):
            metadata = doc["metadata"]
            row_data = doc["row_data"]
            
            # Extract relevant fields
            relevant_fields = []
            general_fields = []
            status_fields = []
            
            for key, value in row_data.items():
                if pd.notna(value) and str(value).strip():
                    value_str = str(value).strip()
                    key_lower = key.lower()
                    
                    # Categorize fields by importance - prioritize status/state fields
                    if (key_lower in ['state', 'status'] or 
                        'status' in key_lower or 
                        key_lower.endswith('state') or
                        key in ['State', 'General Status', 'Share Status', 'Change Status', 'Usage Status']):
                        status_fields.append((key, value_str))
                    elif any(word in key_lower or word in value_str.lower() for word in query_words):
                        relevant_fields.append((key, value_str))
                    else:
                        general_fields.append((key, value_str))
            
            # Build response for this document
            source_info = f"From **{metadata['source']}** (Sheet: {metadata['sheet_name']}, Row: {metadata['row_number']})"
            response_parts.append(f"\n**{i}. {source_info}:**")
            
            # Show status fields first (most important) - show all status fields that exist
            if status_fields:
                for key, value in status_fields:
                    response_parts.append(f"   • **{key}**: {value}")
            
            # Then show relevant fields (limit to avoid clutter)
            for key, value in relevant_fields[:3]:  # Show up to 3 relevant fields
                response_parts.append(f"   • **{key}**: {value}")
            
            # If we don't have enough relevant info, add some general fields
            if len(status_fields) + len(relevant_fields) < 3:
                for key, value in general_fields[:2]:
                    response_parts.append(f"   • **{key}**: {value}")
            if len(status_fields) + len(relevant_fields) < 3:
                for key, value in general_fields[:2]:
                    response_parts.append(f"   • **{key}**: {value}")
        
        return "\n".join(response_parts)
    
    def query(self, question: str) -> Dict[str, Any]:
        """Main query method with enhanced date filtering"""
        if not self.loaded:
            return {
                "answer": "Please load Excel files first using the sidebar.",
                "sources": [],
                "method": "error"
            }
        
        # Check for date-related queries
        if self._is_date_query(question):
            return self._handle_date_query(question)
        
        # Search for relevant documents
        relevant_docs = self.search_documents(question, top_k=5)
        
        # Generate response
        answer = self.generate_response(question, relevant_docs)
        
        return {
            "answer": answer,
            "sources": [doc["metadata"] for doc in relevant_docs],
            "method": "keyword_search"
        }
    
    def get_data_summary(self) -> Dict[str, Any]:
        """Get summary of loaded data"""
        if not self.loaded:
            return {}
        
        summary = {
            "total_records": len(self.documents),
            "files": {},
            "common_fields": set()
        }
        
        for file_path, sheets in self.excel_data.items():
            file_name = os.path.basename(file_path)
            file_info = {
                "sheets": len(sheets),
                "total_rows": sum(len(df) for df in sheets.values()),
                "sheet_details": {}
            }
            
            for sheet_name, df in sheets.items():
                file_info["sheet_details"][sheet_name] = {
                    "rows": len(df),
                    "columns": list(df.columns)
                }
                summary["common_fields"].update(df.columns)
            
            summary["files"][file_name] = file_info
        
        summary["common_fields"] = list(summary["common_fields"])
        return summary
    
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
            return False
    
    def _is_date_query(self, question: str) -> bool:
        """Check if the question is asking about dates/time periods"""
        date_keywords = [
            'recent', 'last', 'past', 'days', 'weeks', 'months', 'years',
            'within', 'since', 'before', 'after', 'latest', 'newest',
            'modified', 'updated', 'changed', 'created'
        ]
        question_lower = question.lower()
        return any(keyword in question_lower for keyword in date_keywords)
    
    def _extract_time_period(self, question: str) -> timedelta:
        """Extract time period from question"""
        question_lower = question.lower()
        
        # Look for specific patterns
        if '30 days' in question_lower or 'last month' in question_lower:
            return timedelta(days=30)
        elif '7 days' in question_lower or 'last week' in question_lower:
            return timedelta(days=7)
        elif '90 days' in question_lower or 'last 3 months' in question_lower:
            return timedelta(days=90)
        elif '365 days' in question_lower or 'last year' in question_lower:
            return timedelta(days=365)
        elif 'recent' in question_lower or 'latest' in question_lower:
            return timedelta(days=30)  # Default to 30 days for "recent"
        
        # Extract numbers with time units
        import re
        number_pattern = r'(\d+)\s*(days?|weeks?|months?|years?)'
        matches = re.findall(number_pattern, question_lower)
        
        if matches:
            number, unit = matches[0]
            number = int(number)
            
            if 'day' in unit:
                return timedelta(days=number)
            elif 'week' in unit:
                return timedelta(weeks=number)
            elif 'month' in unit:
                return timedelta(days=number * 30)
            elif 'year' in unit:
                return timedelta(days=number * 365)
        
        # Default to 30 days
        return timedelta(days=30)
    
    def _parse_date_from_text(self, text: str) -> datetime:
        """Try to parse date from various text formats"""
        try:
            # Common date patterns in the Excel data
            date_patterns = [
                r'(\d{2}-\w{3}-\d{4}\s+\d{2}:\d{2})',  # 30-Aug-2024 06:40
                r'(\d{2}-\w{3}-\d{4})',                  # 30-Aug-2024
                r'(\d{4}-\d{2}-\d{2})',                  # 2024-08-30
                r'(\d{2}/\d{2}/\d{4})',                  # 30/08/2024
                r'(\d{1,2}/\d{1,2}/\d{4})',             # 8/30/2024
            ]
            
            for pattern in date_patterns:
                matches = re.findall(pattern, text)
                if matches:
                    try:
                        return date_parser.parse(matches[0])
                    except:
                        continue
            
            # If no pattern matches, try general parsing
            return date_parser.parse(text)
            
        except:
            return None
    
    def _handle_date_query(self, question: str) -> Dict[str, Any]:
        """Handle date-based queries with proper filtering"""
        time_period = self._extract_time_period(question)
        current_date = datetime.now()
        cutoff_date = current_date - time_period
        
        # Find documents with date information
        date_filtered_docs = []
        
        for doc in self.documents:
            row_data = doc["row_data"]
            doc_date = None
            
            # Look for date fields in the row data
            for key, value in row_data.items():
                if pd.notna(value) and ('modified' in key.lower() or 'date' in key.lower() or 'created' in key.lower()):
                    doc_date = self._parse_date_from_text(str(value))
                    break
            
            # If we found a date and it's within the time period
            if doc_date and doc_date >= cutoff_date:
                date_filtered_docs.append((doc, doc_date))
        
        # Sort by date (newest first)
        date_filtered_docs.sort(key=lambda x: x[1], reverse=True)
        
        if not date_filtered_docs:
            return {
                "answer": f"No changes found in the last {time_period.days} days. The most recent changes in your data appear to be from much earlier dates.",
                "sources": [],
                "method": "date_filter"
            }
        
        # Generate response for date-filtered results
        response_parts = [f"Changes within the last {time_period.days} days:\n"]
        sources = []
        
        for i, (doc, doc_date) in enumerate(date_filtered_docs[:10], 1):  # Limit to top 10
            metadata = doc["metadata"]
            row_data = doc["row_data"]
            
            response_parts.append(f"\n**{i}. From {metadata['source']} (Row {metadata['row_number']}) - {doc_date.strftime('%Y-%m-%d')}:**")
            
            # Show relevant fields including status information
            relevant_fields = []
            status_fields = []
            
            for key, value in row_data.items():
                if pd.notna(value) and str(value).strip():
                    key_lower = key.lower()
                    value_str = str(value).strip()
                    
                    # Prioritize status-related fields
                    if any(status_word in key_lower for status_word in ['status', 'state', 'condition', 'phase']):
                        status_fields.append(f"   • **{key}**: {value_str}")
                    elif any(important_word in key_lower for important_word in ['name', 'title', 'description', 'issue', 'problem']):
                        relevant_fields.append(f"   • **{key}**: {value_str}")
                    elif 'modified' in key_lower or 'date' in key_lower or 'created' in key_lower:
                        relevant_fields.append(f"   • **{key}**: {value_str}")
            
            # Add status fields first, then other relevant fields
            all_fields = status_fields + relevant_fields
            response_parts.extend(all_fields[:5])  # Show up to 5 fields per item
            sources.append(metadata)
        
        return {
            "answer": "\n".join(response_parts),
            "sources": sources,
            "method": "date_filter"
        }

# Initialize chatbot
@st.cache_resource
def get_chatbot():
    return SimpleExcelChatbot()

def main():
    st.set_page_config(
        page_title="Excel RAG Chatbot",
        page_icon="🤖",
        layout="wide"
    )
    
    st.title("🤖 Excel RAG Chatbot")
    st.markdown("**Intelligent Q&A for your Excel data using RAG principles**")
    
    # Initialize chatbot
    chatbot = get_chatbot()
    
    # Show auto-load status
    if chatbot.loaded:
        st.success("🚀 Excel files automatically loaded and ready for questions!")
    else:
        st.info("Looking for Excel files in the current directory...")
    
    # Sidebar configuration
    with st.sidebar:
        st.header("⚙️ Configuration")
        
        # Data loading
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
            st.info("Place your .xlsx or .xls files in the project folder")
        
        # Status
        st.subheader("📊 Status")
        if chatbot.loaded:
            st.success(f"✅ Data auto-loaded")
            st.metric("Records", len(chatbot.documents))
            
            # Data summary
            summary = chatbot.get_data_summary()
            if summary:
                st.write("**Loaded Files:**")
                for file_name, info in summary["files"].items():
                    st.write(f"• {file_name}: {info['total_rows']} rows")
        else:
            st.warning("⚠️ No Excel data loaded")
        
        # Instructions
        st.subheader("💡 How to Use")
        if chatbot.loaded:
            st.write("""
            ✅ **Ready to use!**
            1. Ask questions about your data
            2. View responses with sources
            3. Try the sample questions below
            """)
        else:
            st.write("""
            📝 **Setup needed:**
            1. Place Excel files in project folder
            2. Restart the application
            3. Files will auto-load on startup
            """)
    
    # Main interface
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.subheader("💬 Chat Interface")
        
        # Initialize chat history
        if "messages" not in st.session_state:
            st.session_state.messages = []
        
        # Display chat history
        for message in st.session_state.messages:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])
                
                # Show sources for assistant messages
                if message["role"] == "assistant" and "sources" in message:
                    sources = message["sources"]
                    if sources:
                        with st.expander(f"📚 Sources ({len(sources)} records)"):
                            for i, source in enumerate(sources, 1):
                                st.write(f"{i}. **{source['source']}** - Sheet: {source['sheet_name']} - Row: {source['row_number']}")
        
        # Chat input
        if prompt := st.chat_input("Ask about your Excel data..."):
            # Add user message
            st.session_state.messages.append({"role": "user", "content": prompt})
            
            with st.chat_message("user"):
                st.markdown(prompt)
            
            # Generate response
            with st.chat_message("assistant"):
                with st.spinner("Searching and generating response..."):
                    response = chatbot.query(prompt)
                    
                    st.markdown(response["answer"])
                    
                    # Add to chat history
                    st.session_state.messages.append({
                        "role": "assistant",
                        "content": response["answer"],
                        "sources": response.get("sources", [])
                    })
                    
                    # Show sources
                    sources = response.get("sources", [])
                    if sources:
                        with st.expander(f"📚 Sources ({len(sources)} records)"):
                            for i, source in enumerate(sources, 1):
                                st.write(f"{i}. **{source['source']}** - Sheet: {source['sheet_name']} - Row: {source['row_number']}")
    
    with col2:
        st.subheader("💡 Sample Questions")
        
        sample_questions = [
            "What are the main issues mentioned?",
            "Show me all status types and states",
            "Recent changes in last 30 days with status",
            "What organizations are involved?",
            "List all problems or errors",
            "What design changes are mentioned?",
            "Show me high priority items",
            "Summarize the key information"
        ]
        
        for question in sample_questions:
            if st.button(question, key=f"q_{hash(question)}", use_container_width=True):
                # Add to chat
                st.session_state.messages.append({"role": "user", "content": question})
                st.rerun()
        
        # Clear chat button
        if st.button("🗑️ Clear Chat", use_container_width=True):
            st.session_state.messages = []
            st.rerun()
        
        # Data overview
        if chatbot.loaded:
            st.subheader("📈 Data Overview")
            summary = chatbot.get_data_summary()
            
            if summary:
                st.metric("Total Records", summary["total_records"])
                
                # Show common fields
                if summary["common_fields"]:
                    st.write("**Available Fields:**")
                    for field in summary["common_fields"][:10]:  # Show first 10
                        st.write(f"• {field}")
                    
                    if len(summary["common_fields"]) > 10:
                        st.write(f"... and {len(summary['common_fields']) - 10} more")

if __name__ == "__main__":
    main()
