import streamlit as st
import pandas as pd
import os
from typing import List, Dict, Any
import re
from collections import defaultdict
from datetime import datetime, timedelta
from dotenv import load_dotenv
import dateutil.parser as date_parser
import pytz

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
import os
load_dotenv(os.path.join(os.path.dirname(__file__), '.env'))

class LLMEnhancedExcelChatbot:
    """Excel chatbot with LLM-enhanced response generation for better reasoning"""
    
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
                # Read API key directly from .env file to bypass system env variables
                env_file_path = os.path.join(os.path.dirname(__file__), '.env')
                abs_env_path = os.path.abspath(env_file_path)
                openai_api_key = None
                
                print(f"DEBUG: Looking for .env file at: {abs_env_path}")
                print(f"DEBUG: .env file exists: {os.path.exists(env_file_path)}")
                
                try:
                    with open(env_file_path, 'r') as f:
                        content = f.read()
                        print(f"DEBUG: .env file content length: {len(content)}")
                        for line in content.split('\n'):
                            if line.startswith('OPENAI_API_KEY='):
                                openai_api_key = line.split('=', 1)[1].strip()
                                print(f"DEBUG: Found API key line: {line[:30]}...")
                                print(f"DEBUG: Extracted key starts with: {openai_api_key[:10] if openai_api_key else 'None'}...")
                                break
                except Exception as e:
                    print(f"DEBUG: Error reading .env file: {e}")
                
                print(f"DEBUG: API Key found: {bool(openai_api_key)}")
                print(f"DEBUG: API Key length: {len(openai_api_key) if openai_api_key else 0}")
                print(f"DEBUG: API Key starts with sk-: {openai_api_key.startswith('sk-') if openai_api_key else False}")
                
                if openai_api_key and openai_api_key != "your_openai_api_key_here" and openai_api_key.startswith('sk-'):
                    import httpx
                    # Create HTTP client with SSL verification disabled for corporate networks
                    http_client = httpx.Client(verify=False)
                    
                    self.llm = ChatOpenAI(
                        temperature=0.3,
                        model_name="gpt-3.5-turbo",
                        openai_api_key=openai_api_key,
                        http_client=http_client
                    )
                    print("✅ LLM initialized successfully (SSL verification disabled)")
                else:
                    print("⚠️ OPENAI_API_KEY not found or is placeholder. LLM features disabled.")
                    print("   Please update the OPENAI_API_KEY in .env file with your actual API key.")
                    self.use_llm = False
            except Exception as e:
                print(f"❌ LLM initialization failed: {e}")
                self.use_llm = False
        
        # Auto-load Excel files
        self.auto_load_files()
    
    def auto_load_files(self):
        """Automatically detect and load Excel files in the current directory"""
        current_dir = os.getcwd()
        excel_files = []
        
        # Look for Excel files
        for file in os.listdir(current_dir):
            if file.endswith(('.xlsx', '.xls')) and not file.startswith('~'):
                excel_files.append(os.path.join(current_dir, file))
        
        if excel_files:
            print(f"📁 Auto-loading {len(excel_files)} Excel files...")
            result = self.load_excel_files(excel_files)
            if result["success"]:
                print(f"✅ Loaded {result['documents_count']} records from {len(result['files_processed'])} files")
            else:
                print(f"❌ Error loading files: {result['message']}")
        else:
            print("📁 No Excel files found in current directory")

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
        excel_data = {}
        
        for file_path in excel_files:
            try:
                if not os.path.exists(file_path):
                    continue
                
                # Read Excel file
                xl_file = pd.ExcelFile(file_path)
                file_docs = 0
                excel_data[file_path] = {}
                
                for sheet_name in xl_file.sheet_names:
                    df = pd.read_excel(file_path, sheet_name=sheet_name)
                    
                    # Skip empty sheets
                    if df.empty:
                        continue
                    
                    excel_data[file_path][sheet_name] = df
                    
                    # Process each row as a document
                    for idx, row in df.iterrows():
                        doc_content = self._row_to_text(row, df.columns, file_path, sheet_name, idx + 1)
                        
                        if doc_content.strip():
                            doc = {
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
                    processed_files.append({
                        "file": os.path.basename(file_path),
                        "documents": file_docs
                    })
                    
            except Exception as e:
                results["message"] = f"Error processing {os.path.basename(file_path)}: {str(e)}"
                continue
        
        if documents:
            self.documents = documents
            self.excel_data = excel_data
            self._create_search_index()
            self.loaded = True
            
            results["success"] = True
            results["documents_count"] = len(documents)
            results["files_processed"] = processed_files
            results["message"] = f"Successfully loaded {len(documents)} documents from {len(processed_files)} files"
        else:
            results["message"] = "No valid documents found in the Excel files"
        
        return results

    def _row_to_text(self, row: pd.Series, columns: List[str], file_path: str, sheet_name: str, row_num: int) -> str:
        """Convert a DataFrame row to searchable text"""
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
        """Search for relevant documents with file-specific filtering"""
        if not self.loaded:
            return []
        
        query_lower = query.lower()
        query_words = re.findall(r'\b\w+\b', query_lower)
        
        # Check if query mentions specific files
        file_filter = None
        if 'product design changes' in query_lower:
            file_filter = 'Product Design Changes.xlsx'
        elif 'stiff' in query_lower and 'movement' in query_lower:
            file_filter = 'GXRCQ00105634_Stiff Vetrical Movement.xlsx'
        
        doc_scores = defaultdict(float)
        
        # Score documents
        for word in query_words:
            if word in self.document_index:
                for doc_idx in self.document_index[word]:
                    # Apply file filter if specified
                    if file_filter:
                        doc = self.documents[doc_idx]
                        if doc["metadata"]["source"] != file_filter:
                            continue
                    
                    doc_scores[doc_idx] += 1
        
        # Sort and return top documents
        sorted_docs = sorted(doc_scores.items(), key=lambda x: x[1], reverse=True)
        
        results = []
        for doc_idx, score in sorted_docs[:top_k]:
            if score > 0:
                results.append(self.documents[doc_idx])
        
        # If no matches but we have a file filter, return documents from that file only
        if not results and file_filter:
            filtered_docs = [doc for doc in self.documents if doc["metadata"]["source"] == file_filter]
            results = filtered_docs[:top_k]
        elif not results:
            # If no matches and no filter, return first few documents
            results = self.documents[:top_k]
        
        return results

    def generate_response(self, question: str, relevant_docs: List[Dict]) -> str:
        """Generate basic template-based response"""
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
            document_numbers = []  # New category for D00 numbers
            
            for key, value in row_data.items():
                if pd.notna(value) and str(value).strip():
                    value_str = str(value).strip()
                    key_lower = key.lower()
                    
                    # Prioritize document numbers starting with D00
                    if (key_lower == 'number' and value_str.startswith('D00')) or value_str.startswith('D00'):
                        document_numbers.append((key, value_str))
                    # Categorize fields by importance - prioritize status/state fields
                    elif (key_lower in ['state', 'status'] or 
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
            
            # Show document numbers first (highest priority)
            if document_numbers:
                for key, value in document_numbers:
                    response_parts.append(f"   • **{key}**: {value}")
            
            # Show status fields second (most important) - show all status fields that exist
            if status_fields:
                for key, value in status_fields:
                    response_parts.append(f"   • **{key}**: {value}")
            
            # Then show relevant fields (limit to avoid clutter)
            for key, value in relevant_fields[:3]:  # Show up to 3 relevant fields
                response_parts.append(f"   • **{key}**: {value}")
            
            # If we don't have enough relevant info, add some general fields
            if len(document_numbers) + len(status_fields) + len(relevant_fields) < 3:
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
2. If the user asks for a specific number of results (like "top 5", "first 3"), ONLY show that exact number of items
3. ALWAYS include document numbers starting with "D00" (like D002131168) when they exist in the data
4. Highlights relevant status information (State, Change Status, etc.) when available
5. Identifies key patterns or insights from the data
6. Uses clear, professional language
7. Cites specific sources when referencing data points
8. Provides reasoning for any conclusions drawn

IMPORTANT: 
- Pay special attention to document numbers that start with "D00" as these are critical identifiers
- If user requests a specific quantity (top 5, first 3, etc.), respect that limit exactly

ANSWER:"""

        try:
            # Use LLM to generate response
            prompt = prompt_template.format(context=context_text, question=question)
            messages = [
                SystemMessage(content="You are a helpful assistant specialized in analyzing Excel data about product design changes."),
                HumanMessage(content=prompt)
            ]
            
            response = self.llm.invoke(messages)
            return response.content
            
        except Exception as e:
            print(f"LLM generation failed: {type(e).__name__}: {e}")
            import traceback
            traceback.print_exc()
            # Fallback to template-based response
            return self.generate_response(question, relevant_docs)

    def _is_date_query(self, question: str) -> bool:
        """Check if query is asking for date-based filtering"""
        date_keywords = [
            'recent', 'last', 'past', 'latest', 'newest', 'current',
            'today', 'yesterday', 'week', 'month', 'year', 'days',
            'since', 'before', 'after', 'within'
        ]
        question_lower = question.lower()
        return any(keyword in question_lower for keyword in date_keywords)

    def _extract_time_period(self, question: str) -> tuple:
        """Extract time period from question"""
        question_lower = question.lower()
        now = datetime.now()
        
        # Define patterns and their corresponding time deltas
        patterns = [
            (r'(\d+)\s*days?', lambda x: timedelta(days=int(x))),
            (r'(\d+)\s*weeks?', lambda x: timedelta(weeks=int(x))),
            (r'(\d+)\s*months?', lambda x: timedelta(days=int(x)*30)),
            (r'(\d+)\s*years?', lambda x: timedelta(days=int(x)*365)),
            (r'last\s+(\d+)\s*days?', lambda x: timedelta(days=int(x))),
            (r'past\s+(\d+)\s*days?', lambda x: timedelta(days=int(x))),
            (r'recent\s+(\d+)\s*days?', lambda x: timedelta(days=int(x))),
        ]
        
        # Special cases
        if any(term in question_lower for term in ['last month', 'past month']):
            return now - timedelta(days=30), now
        elif any(term in question_lower for term in ['last week', 'past week']):
            return now - timedelta(days=7), now
        elif any(term in question_lower for term in ['last year', 'past year']):
            return now - timedelta(days=365), now
        elif any(term in question_lower for term in ['last 30 days', 'past 30 days', 'recent 30 days']):
            return now - timedelta(days=30), now
        
        # Try to match patterns
        for pattern, delta_func in patterns:
            match = re.search(pattern, question_lower)
            if match:
                try:
                    number = match.group(1)
                    delta = delta_func(number)
                    return now - delta, now
                except:
                    continue
        
        # Default: last 30 days for "recent" queries
        return now - timedelta(days=30), now

    def _handle_date_query(self, question: str) -> Dict[str, Any]:
        """Handle date-related queries with proper filtering"""
        start_date, end_date = self._extract_time_period(question)
        
        # Make dates timezone-aware for proper comparison
        import pytz
        if start_date.tzinfo is None:
            start_date = start_date.replace(tzinfo=pytz.UTC)
        if end_date.tzinfo is None:
            end_date = end_date.replace(tzinfo=pytz.UTC)
        
        # Check if query mentions specific files
        question_lower = question.lower()
        file_filter = None
        if 'product design changes' in question_lower:
            file_filter = 'Product Design Changes.xlsx'
        elif 'stiff' in question_lower and 'movement' in question_lower:
            file_filter = 'GXRCQ00105634_Stiff Vetrical Movement.xlsx'
        
        # Find date columns in our data
        date_filtered_docs = []
        
        for doc in self.documents:
            # Apply file filter if specified
            if file_filter and doc["metadata"]["source"] != file_filter:
                continue
                
            row_data = doc["row_data"]
            
            # Check various date fields
            for key, value in row_data.items():
                if pd.notna(value) and any(date_word in key.lower() for date_word in ['date', 'modified', 'created', 'updated', 'time']):
                    try:
                        # Try to parse the date
                        if isinstance(value, str):
                            parsed_date = date_parser.parse(value, fuzzy=True)
                        elif hasattr(value, 'date'):
                            parsed_date = value
                        else:
                            continue
                        
                        # Make parsed date timezone-aware if it isn't already
                        if parsed_date.tzinfo is None:
                            parsed_date = parsed_date.replace(tzinfo=pytz.UTC)
                        
                        # Check if date is in range
                        if start_date <= parsed_date <= end_date:
                            date_filtered_docs.append(doc)
                            break
                    except Exception as e:
                        # Debug: print parsing errors
                        print(f"Date parsing error for {key}: {value} - {e}")
                        continue
        
        if date_filtered_docs:
            # Extract quantity request for date queries too
            top_k = self._extract_quantity_request(question)
            # Limit the results to requested quantity
            limited_docs = date_filtered_docs[:top_k]
            # Use LLM-enhanced response for date queries
            answer = self.generate_llm_response(question, limited_docs)
        else:
            answer = f"No records found in the specified time period ({start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')})."
        
        return {
            "answer": answer,
            "sources": [doc["metadata"] for doc in date_filtered_docs[:self._extract_quantity_request(question)]],
            "method": "date_filtered_search",
            "date_range": f"{start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')}"
        }

    def _is_simple_lookup_query(self, question: str) -> bool:
        """Check if this is a simple lookup query for specific information"""
        question_lower = question.lower()
        
        # Look for pattern: identifier + state/status keywords
        has_identifier = bool(re.search(r'\b[A-Z]{2}\d+\b', question))
        has_state_keyword = any(keyword in question_lower for keyword in ['state', 'status'])
        
        # Also check for specific patterns
        lookup_patterns = [
            r'\b[A-Z]{2}\d+\s+state\b',  # QR1040246 state
            r'\b[A-Z]{2}\d+\s+status\b',  # QR1040246 status
            r'\bstate\s+for\s+[A-Z]{2}\d+\b',  # state for QR1040246
            r'\bstatus\s+of\s+[A-Z]{2}\d+\b',  # status of QR1040246
            r'\bwhat\s+is\s+the\s+state\s+of\s+[A-Z]{2}\d+\b',  # what is the state of QR1040246
            r'\b[A-Z]{2}\d+.*\bstate\b',  # QR1040246 ... state (with any words in between)
            r'\bstate.*\b[A-Z]{2}\d+\b',  # state ... QR1040246 (with any words in between)
        ]
        
        pattern_match = any(re.search(pattern, question_lower) for pattern in lookup_patterns)
        
        # Return True if we have both identifier and state keyword, OR if patterns match
        result = (has_identifier and has_state_keyword) or pattern_match
        print(f"DEBUG: Simple lookup check for '{question}': {result}")
        return result

    def _handle_simple_lookup(self, question: str) -> Dict[str, Any]:
        """Handle simple lookup queries with concise answers"""
        print(f"DEBUG: Handling simple lookup for: '{question}'")
        question_lower = question.lower()
        
        # Extract the identifier (like QR1040246)
        identifier_match = re.search(r'\b([A-Z]{2}\d+)\b', question)
        if not identifier_match:
            print("DEBUG: No identifier found")
            return None
        
        identifier = identifier_match.group(1)
        print(f"DEBUG: Looking for identifier: {identifier}")
        
        # Find the document with this identifier
        target_doc = None
        for doc in self.documents:
            row_data = doc["row_data"]
            for key, value in row_data.items():
                if pd.notna(value) and str(value).strip() == identifier:
                    target_doc = doc
                    print(f"DEBUG: Found {identifier} in column '{key}'")
                    break
            if target_doc:
                break
        
        if not target_doc:
            print(f"DEBUG: No document found for {identifier}")
            return {
                "answer": f"No record found for {identifier}.",
                "sources": [],
                "method": "simple_lookup"
            }
        
        # Extract the requested information
        row_data = target_doc["row_data"]
        
        if 'state' in question_lower:
            state_value = row_data.get('State', 'Unknown')
            answer = f"**{identifier} State**: {state_value}"
            print(f"DEBUG: Returning state answer: {answer}")
        elif 'status' in question_lower:
            # Look for any status field
            status_fields = ['General Status', 'Share Status', 'Change Status', 'Usage Status']
            status_info = []
            for field in status_fields:
                if field in row_data and pd.notna(row_data[field]):
                    status_info.append(f"{field}: {row_data[field]}")
            
            if status_info:
                answer = f"**{identifier} Status**:\n" + "\n".join(f"• {info}" for info in status_info)
            else:
                state_value = row_data.get('State', 'No status information available')
                answer = f"**{identifier} State**: {state_value}"
            print(f"DEBUG: Returning status answer: {answer}")
        else:
            # Default to showing state
            state_value = row_data.get('State', 'Unknown')
            answer = f"**{identifier} State**: {state_value}"
            print(f"DEBUG: Returning default state answer: {answer}")
        
        return {
            "answer": answer,
            "sources": [target_doc["metadata"]],
            "method": "simple_lookup"
        }

    def query(self, question: str) -> Dict[str, Any]:
        """Main query method with LLM-enhanced responses"""
        if not self.loaded:
            return {
                "answer": "Please load Excel files first using the sidebar.",
                "sources": [],
                "method": "error"
            }
        
        # Check for simple lookup queries first
        if self._is_simple_lookup_query(question):
            result = self._handle_simple_lookup(question)
            if result:
                return result
        
        # Check for date-related queries
        if self._is_date_query(question):
            return self._handle_date_query(question)
        
        # Extract quantity request from question
        top_k = self._extract_quantity_request(question)
        
        # Search for relevant documents
        relevant_docs = self.search_documents(question, top_k=top_k)
        
        # Generate LLM-enhanced response
        answer = self.generate_llm_response(question, relevant_docs)
        
        return {
            "answer": answer,
            "sources": [doc["metadata"] for doc in relevant_docs],
            "method": "llm_enhanced_search"
        }

    def _extract_quantity_request(self, question: str) -> int:
        """Extract the requested number of results from the question"""
        question_lower = question.lower()
        print(f"DEBUG: Extracting quantity from: '{question}'")
        
        # Look for patterns like "top 5", "first 3", "latest 10", "show me 10", etc.
        quantity_patterns = [
            r'show\s+me\s+(\d+)',
            r'give\s+me\s+(\d+)',
            r'top\s+(\d+)',
            r'first\s+(\d+)',
            r'latest\s+(\d+)',
            r'last\s+(\d+)',
            r'(\d+)\s+records',
            r'(\d+)\s+results',
            r'(\d+)\s+items',
            r'(\d+)\s+entries'
        ]
        
        for pattern in quantity_patterns:
            match = re.search(pattern, question_lower)
            if match:
                try:
                    requested_count = int(match.group(1))
                    # Limit to reasonable range (1 to 50)
                    final_count = min(max(requested_count, 1), 50)
                    print(f"DEBUG: Found quantity pattern '{pattern}' -> {requested_count} -> limited to {final_count}")
                    return final_count
                except:
                    continue
        
        # Default to show all results (up to 50) if no specific quantity requested
        print("DEBUG: No quantity pattern found, defaulting to 50 (show all results)")
        return 50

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

def main():
    st.set_page_config(
        page_title="LLM-Enhanced Excel Chatbot",
        page_icon="🤖",
        layout="wide"
    )

    st.title("🤖 LLM-Enhanced Excel Data Chatbot")
    st.markdown("**Ask questions about your Excel data with AI-powered reasoning**")

    # Initialize chatbot
    if 'chatbot' not in st.session_state:
        st.session_state.chatbot = LLMEnhancedExcelChatbot()

    # Initialize chat history
    if 'messages' not in st.session_state:
        st.session_state.messages = []

    # Sidebar for information
    with st.sidebar:
        st.header("📊 Data Information")
        
        if st.session_state.chatbot.loaded:
            summary = st.session_state.chatbot.get_data_summary()
            
            st.success(f"✅ {summary['total_records']} records loaded")
            
            # LLM Status
            if st.session_state.chatbot.use_llm:
                st.success("🧠 LLM Enhanced Mode")
            else:
                st.warning("⚡ Basic Mode (No API Key)")
            
            # Files info
            st.subheader("📁 Loaded Files:")
            for file_name, file_info in summary['files'].items():
                with st.expander(f"{file_name} ({file_info['total_rows']} rows)"):
                    for sheet_name, sheet_info in file_info['sheet_details'].items():
                        st.write(f"**{sheet_name}**: {sheet_info['rows']} rows")
        else:
            st.error("❌ No Excel files loaded")
            st.info("Place Excel files in the app directory and restart")

        # Help section
        st.subheader("💡 Example Questions:")
        st.write("""
        - What are the recent changes in the last 30 days?
        - Show me items with 'Released' status
        - What products are in 'Engineering Released' state?
        - Tell me about GXRCQ00105634
        - What are the latest modifications?
        """)

    # Main chat interface
    # Display chat messages
    for message in st.session_state.messages:
        with st.chat_message(message["role"]):
            st.markdown(message["content"])

    # Chat input
    if prompt := st.chat_input("Ask a question about your Excel data..."):
        # Add user message to chat history
        st.session_state.messages.append({"role": "user", "content": prompt})
        with st.chat_message("user"):
            st.markdown(prompt)

        # Generate response
        with st.chat_message("assistant"):
            with st.spinner("🧠 Analyzing with AI..."):
                result = st.session_state.chatbot.query(prompt)
                
                response = result["answer"]
                sources = result.get("sources", [])
                method = result.get("method", "unknown")
                
                st.markdown(response)
                
                # Show metadata
                if sources:
                    with st.expander(f"📋 Sources ({len(sources)} documents) - {method}"):
                        for i, source in enumerate(sources, 1):
                            st.write(f"**{i}.** {source['source']} - Sheet: {source['sheet_name']}, Row: {source['row_number']}")

        # Add assistant response to chat history
        st.session_state.messages.append({"role": "assistant", "content": response})

if __name__ == "__main__":
    main()
