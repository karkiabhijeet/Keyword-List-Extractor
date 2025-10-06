"""
Microsoft Purview Keyword List Extractor

This script analyzes a folder of documents (PDF, DOCX, PPTX, XLSX, TXT) and extracts 
common keywords and phrases for building Microsoft Purview keyword lists.

Author: Expert Python Developer
Date: October 2025
"""

import os
import re
import csv
import logging
from pathlib import Path
from collections import Counter, defaultdict
from typing import List, Tuple, Dict, Any
import warnings

# Document processing libraries
import PyPDF2
from docx import Document
from pptx import Presentation
from openpyxl import load_workbook
import pandas as pd

# NLP libraries
import nltk
from nltk.corpus import stopwords
from nltk.tokenize import word_tokenize, sent_tokenize
from nltk.util import ngrams
from nltk.stem import WordNetLemmatizer

# Machine learning libraries
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.feature_extraction.text import CountVectorizer

# Suppress warnings for cleaner output
warnings.filterwarnings('ignore')

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class DocumentKeywordExtractor:
    """
    A comprehensive document analysis tool for extracting keywords and phrases
    from various document formats for Microsoft Purview keyword lists.
    """
    
    def __init__(self, folder_path: str, document_type: str = "General Documents"):
        """
        Initialize the keyword extractor.
        
        Args:
            folder_path (str): Path to the folder containing documents
            document_type (str): Context description for the documents
        """
        self.folder_path = Path(folder_path)
        self.document_type = document_type
        self.supported_extensions = {'.pdf', '.docx', '.pptx', '.xlsx', '.txt', '.html', '.htm'}
        self.lemmatizer = WordNetLemmatizer()
        self.stop_words = set()
        self._download_nltk_resources()
        self._initialize_stopwords()
    
    def _download_nltk_resources(self):
        """Download required NLTK resources."""
        resources_to_check = [
            ('tokenizers/punkt', 'punkt'),
            ('tokenizers/punkt_tab', 'punkt_tab'),
            ('corpora/stopwords', 'stopwords'),
            ('corpora/wordnet', 'wordnet'),
            ('taggers/averaged_perceptron_tagger', 'averaged_perceptron_tagger')
        ]
        
        for resource_path, resource_name in resources_to_check:
            try:
                nltk.data.find(resource_path)
            except LookupError:
                logger.info(f"Downloading NLTK resource: {resource_name}")
                nltk.download(resource_name, quiet=True)
    
    def _initialize_stopwords(self):
        """Initialize stopwords with custom additions for business documents."""
        try:
            self.stop_words = set(stopwords.words('english'))
            # Add common business document stopwords
            business_stopwords = {
                'document', 'page', 'section', 'chapter', 'appendix', 'figure',
                'table', 'see', 'also', 'following', 'above', 'below', 'example',
                'note', 'important', 'warning', 'caution', 'tip', 'summary',
                'conclusion', 'introduction', 'overview', 'background'
            }
            self.stop_words.update(business_stopwords)
        except Exception as e:
            logger.warning(f"Could not load stopwords: {e}. Using basic set.")
            self.stop_words = {'the', 'a', 'an', 'and', 'or', 'but', 'in', 'on', 'at', 'to', 'for', 'of', 'with', 'by'}

    def extract_text(self, file_path: Path) -> str:
        """
        Extract text from various document formats.
        
        Args:
            file_path (Path): Path to the document file
            
        Returns:
            str: Extracted text content
        """
        text = ""
        file_extension = file_path.suffix.lower()
        
        try:
            if file_extension == '.pdf':
                text = self._extract_from_pdf(file_path)
            elif file_extension == '.docx':
                text = self._extract_from_docx(file_path)
            elif file_extension == '.pptx':
                text = self._extract_from_pptx(file_path)
            elif file_extension == '.xlsx':
                text = self._extract_from_xlsx(file_path)
            elif file_extension == '.txt':
                text = self._extract_from_txt(file_path)
            elif file_extension in ['.html', '.htm']:
                text = self._extract_from_html(file_path)
            else:
                logger.warning(f"Unsupported file format: {file_extension}")
                
        except Exception as e:
            logger.error(f"Error extracting text from {file_path}: {e}")
            
        return text

    def _extract_from_pdf(self, file_path: Path) -> str:
        """Extract text from PDF files."""
        text = ""
        try:
            with open(file_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                for page in pdf_reader.pages:
                    text += page.extract_text() + "\n"
        except Exception as e:
            logger.error(f"Error reading PDF {file_path}: {e}")
        return text

    def _extract_from_docx(self, file_path: Path) -> str:
        """Extract text from DOCX files."""
        text = ""
        try:
            doc = Document(file_path)
            for paragraph in doc.paragraphs:
                text += paragraph.text + "\n"
            # Extract text from tables
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        text += cell.text + " "
                text += "\n"
        except Exception as e:
            logger.error(f"Error reading DOCX {file_path}: {e}")
        return text

    def _extract_from_pptx(self, file_path: Path) -> str:
        """Extract text from PPTX files."""
        text = ""
        try:
            prs = Presentation(file_path)
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text += shape.text + "\n"
        except Exception as e:
            logger.error(f"Error reading PPTX {file_path}: {e}")
        return text

    def _extract_from_xlsx(self, file_path: Path) -> str:
        """Extract text from XLSX files."""
        text = ""
        try:
            workbook = load_workbook(file_path, read_only=True)
            for sheet_name in workbook.sheetnames:
                sheet = workbook[sheet_name]
                for row in sheet.iter_rows(values_only=True):
                    for cell in row:
                        if cell is not None:
                            text += str(cell) + " "
                    text += "\n"
        except Exception as e:
            logger.error(f"Error reading XLSX {file_path}: {e}")
        return text

    def _extract_from_txt(self, file_path: Path) -> str:
        """Extract text from TXT files."""
        text = ""
        try:
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as file:
                text = file.read()
        except Exception as e:
            logger.error(f"Error reading TXT {file_path}: {e}")
        return text

    def _extract_from_html(self, file_path: Path) -> str:
        """Extract text from HTML files."""
        text = ""
        try:
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as file:
                html_content = file.read()
            
            # Try BeautifulSoup first for better HTML parsing
            try:
                from bs4 import BeautifulSoup
                soup = BeautifulSoup(html_content, 'html.parser')
                
                # Remove script and style elements
                for script in soup(["script", "style"]):
                    script.decompose()
                
                # Get text content
                text = soup.get_text()
                
                # Clean up extra whitespace
                text = re.sub(r'\s+', ' ', text)
                text = text.strip()
                
            except ImportError:
                # Fallback to regex approach if BeautifulSoup not available
                pass  # re is already imported at module level
                
                # Remove script and style elements
                html_content = re.sub(r'<script[^>]*>.*?</script>', '', html_content, flags=re.DOTALL | re.IGNORECASE)
                html_content = re.sub(r'<style[^>]*>.*?</style>', '', html_content, flags=re.DOTALL | re.IGNORECASE)
                
                # Remove HTML tags but keep the text content
                text = re.sub(r'<[^>]+>', ' ', html_content)
                
                # Clean up extra whitespace
                text = re.sub(r'\s+', ' ', text)
                text = text.strip()
            
        except Exception as e:
            logger.error(f"Error reading HTML {file_path}: {e}")
        return text

    def clean_text(self, text: str) -> List[str]:
        """
        Clean and normalize text for keyword extraction.
        
        Args:
            text (str): Raw text to clean
            
        Returns:
            List[str]: List of cleaned tokens
        """
        if not text:
            return []
        
        # Convert to lowercase
        text = text.lower()
        
        # Remove special characters but keep alphanumeric and spaces
        text = re.sub(r'[^\w\s-]', ' ', text)
        
        # Replace multiple whitespaces with single space
        text = re.sub(r'\s+', ' ', text)
        
        # Tokenize
        tokens = word_tokenize(text)
        
        # Filter tokens
        cleaned_tokens = []
        for token in tokens:
            # Skip if token is stopword
            if token in self.stop_words:
                continue
            # Skip if token is too short (less than 2 characters)
            if len(token) < 2:
                continue
            # Skip if token is purely numeric (unless it looks like an identifier)
            if token.isdigit() and len(token) < 3:
                continue
            
            # Lemmatize the token
            lemmatized = self.lemmatizer.lemmatize(token)
            cleaned_tokens.append(lemmatized)
        
        return cleaned_tokens

    def extract_identifiers(self, text: str) -> List[str]:
        """
        Extract unique identifiers like codes, numbers, or specific patterns.
        
        Args:
            text (str): Text to search for identifiers
            
        Returns:
            List[str]: List of identified codes/patterns
        """
        identifiers = []
        
        # Pattern for codes (alphanumeric with specific formats)
        patterns = [
            r'\b[A-Z]{2,}\d{2,}\b',  # Format: ABC123
            r'\b\d{3,}-\d{2,}\b',    # Format: 123-45
            r'\b[A-Z]\d{3,}\b',      # Format: A123
            r'\b\d{4,}\b',           # 4+ digit numbers
            r'\b[A-Z]{3,}\b'         # 3+ letter codes
        ]
        
        for pattern in patterns:
            matches = re.findall(pattern, text.upper())
            identifiers.extend(matches)
        
        return list(set(identifiers))

    def extract_keywords(self, documents: List[str]) -> Dict[str, Any]:
        """
        Extract and rank keywords and phrases from documents, creating separate
        Main and Supporting lists for Microsoft Purview to minimize false positives.
        
        Args:
            documents (List[str]): List of document texts
            
        Returns:
            Dict[str, Any]: Dictionary containing main and supporting keyword lists
        """
        if not documents:
            return {"main_list": [], "supporting_list": [], "document_titles": [], "form_codes": [], "document_count": 0}
        
        logger.info("Starting dual-list keyword extraction for Purview...")
        
        # Extract document titles and form codes (Main List)
        main_list_items = self._extract_main_list_items(documents)
        
        # Extract supporting keywords and phrases (Supporting List)
        supporting_list_items = self._extract_supporting_list_items(documents)
        
        # Get AI recommendations for both lists
        ai_recommendations = self._get_ai_recommendations(documents, 
                                                         supporting_list_items["phrases"], 
                                                         supporting_list_items["keywords"])
        
        results = {
            "main_list": (main_list_items["titles"] + main_list_items["codes"] + 
                         main_list_items["versions"] + main_list_items["high_freq_phrases"]),
            "supporting_list": (supporting_list_items["keywords"] + supporting_list_items["phrases"] +
                               ai_recommendations['supporting']),
            "document_titles": main_list_items["titles"],
            "form_codes": main_list_items["codes"],
            "versions": main_list_items["versions"],
            "high_freq_phrases": main_list_items["high_freq_phrases"],
            "contextual_keywords": supporting_list_items["keywords"],
            "contextual_phrases": supporting_list_items["phrases"],
            "ai_recommendations_main": ai_recommendations['main'],
            "ai_recommendations_supporting": ai_recommendations['supporting'],
            "document_count": len(documents),
            "total_tokens": sum(len(self.clean_text(doc)) for doc in documents)
        }
        
        logger.info(f"Main list: {len(results['main_list'])} items, Supporting list: {len(results['supporting_list'])} items")
        
        return results

    def _extract_phrases(self, document_tokens: List[List[str]]) -> List[Tuple[str, int]]:
        """Extract common bigrams and trigrams."""
        all_bigrams = []
        all_trigrams = []
        
        for tokens in document_tokens:
            if len(tokens) >= 2:
                bigrams = list(ngrams(tokens, 2))
                all_bigrams.extend([' '.join(gram) for gram in bigrams])
            
            if len(tokens) >= 3:
                trigrams = list(ngrams(tokens, 3))
                all_trigrams.extend([' '.join(gram) for gram in trigrams])
        
        # Count phrase frequencies
        phrase_freq = Counter(all_bigrams + all_trigrams)
        
        # Filter phrases that appear in multiple documents or frequently
        filtered_phrases = []
        for phrase, count in phrase_freq.items():
            if count >= 2:  # Appears at least twice
                filtered_phrases.append((phrase, count))
        
        return sorted(filtered_phrases, key=lambda x: x[1], reverse=True)

    def _extract_tfidf_keywords(self, documents: List[str], max_features: int = 100) -> List[Tuple[str, float]]:
        """Extract keywords using TF-IDF scoring."""
        try:
            # Clean documents for TF-IDF
            cleaned_docs = []
            for doc in documents:
                tokens = self.clean_text(doc)
                cleaned_docs.append(' '.join(tokens))
            
            if not cleaned_docs or all(not doc.strip() for doc in cleaned_docs):
                return []
            
            vectorizer = TfidfVectorizer(
                max_features=max_features,
                ngram_range=(1, 2),
                min_df=1,
                max_df=0.95
            )
            
            tfidf_matrix = vectorizer.fit_transform(cleaned_docs)
            feature_names = vectorizer.get_feature_names_out()
            
            # Calculate mean TF-IDF scores across all documents
            mean_scores = tfidf_matrix.mean(axis=0).A1
            
            # Create keyword-score pairs
            tfidf_keywords = [(feature_names[i], mean_scores[i]) 
                             for i in range(len(feature_names))]
            
            return sorted(tfidf_keywords, key=lambda x: x[1], reverse=True)
            
        except Exception as e:
            logger.error(f"Error in TF-IDF extraction: {e}")
            return []

    def _extract_main_list_items(self, documents: List[str]) -> Dict[str, List[Tuple[str, int]]]:
        """
        Extract Main List items using dynamic thresholds based on document count.
        High-confidence identifiers that appear frequently across documents.
        """
        doc_count = len(documents)
        
        # Dynamic thresholds based on document count
        # For financial documents, use lower thresholds to capture standard line items
        if self.document_type.lower() in ['income statement', 'income statements', 'financial', 'finance']:
            if doc_count > 50:
                main_threshold = max(10, int(doc_count * 0.2))  # 20% of documents for large financial datasets
            elif doc_count > 10:
                main_threshold = max(4, int(doc_count * 0.3))  # 30% of documents or min 4
            else:
                main_threshold = max(2, int(doc_count * 0.4))  # 40% of documents or min 2
        else:
            if doc_count > 10:
                main_threshold = max(4, int(doc_count * 0.5))  # 50% of documents or min 4
            else:
                main_threshold = max(2, int(doc_count * 0.3))  # 30% of documents or min 2
        
        logger.info(f"Main list threshold: {main_threshold} documents (out of {doc_count} total)")
        
        # Extract all potential main list items
        titles = []
        codes = []
        versions = []
        high_freq_phrases = []
        
        # Add document type as a guaranteed main list item
        document_type_variants = self._extract_document_type_variants()
        titles.extend(document_type_variants)
        
        # Extract filename-based identifiers (if we have file paths)
        filename_identifiers = self._extract_filename_identifiers()
        titles.extend(filename_identifiers)
        
        for doc in documents:
            # Extract document titles
            doc_titles = self._extract_document_titles(doc)
            titles.extend(doc_titles)
            
            # Extract form codes
            doc_codes = self._extract_form_codes(doc)
            codes.extend(doc_codes)
            
            # Extract version information
            doc_versions = self._extract_version_info(doc)
            versions.extend(doc_versions)
        
        # Extract high-frequency phrases (>2 words) across all documents
        high_freq_phrases = self._extract_high_frequency_phrases(documents, main_threshold)
        
        # Count frequencies and apply thresholds
        title_counts = Counter(titles)
        code_counts = Counter(codes)
        version_counts = Counter(versions)
        
        # Filter based on dynamic thresholds
        # Be more lenient with document type related terms
        doc_type_terms = set(word.lower() for word in self.document_type.split() if len(word) > 3)
        
        filtered_titles = []
        for title, count in title_counts.items():
            title_lower = title.lower()
            # Always include if it contains document type terms
            if any(term in title_lower for term in doc_type_terms):
                filtered_titles.append((title, count))
            elif count >= main_threshold:
                filtered_titles.append((title, count))
        
        filtered_codes = [(code, count) for code, count in code_counts.items() 
                         if count >= max(1, main_threshold // 2)]  # Lower threshold for codes
        filtered_versions = [(version, count) for version, count in version_counts.items() 
                           if count >= main_threshold]
        
        return {
            "titles": sorted(filtered_titles, key=lambda x: x[1], reverse=True)[:10],
            "codes": sorted(filtered_codes, key=lambda x: x[1], reverse=True)[:10],
            "versions": sorted(filtered_versions, key=lambda x: x[1], reverse=True)[:10],
            "high_freq_phrases": high_freq_phrases[:15]
        }

    def _extract_supporting_list_items(self, documents: List[str]) -> Dict[str, List[Tuple[str, int]]]:
        """
        Extract Supporting List items: contextual keywords and phrases that appear
        in multiple documents but don't meet main list thresholds.
        """
        doc_count = len(documents)
        supporting_threshold = max(2, int(doc_count * 0.2))  # 20% of documents or min 2
        
        logger.info(f"Supporting list threshold: {supporting_threshold} documents")
        
        all_tokens = []
        document_tokens = []
        
        # Clean and tokenize all documents
        for doc in documents:
            tokens = self.clean_text(doc)
            document_tokens.append(tokens)
            all_tokens.extend(tokens)
        
        # Extract phrases with supporting threshold (2+ words, 2+ documents)
        supporting_phrases = self._extract_supporting_phrases(document_tokens, supporting_threshold)
        
        # Extract contextual keywords
        contextual_keywords = self._extract_contextual_keywords(document_tokens, supporting_threshold)
        
        return {
            "keywords": contextual_keywords[:15],
            "phrases": supporting_phrases[:15]
        }

    def _extract_document_titles(self, text: str) -> List[str]:
        """Extract potential document titles from text."""
        titles = []
        lines = text.split('\n')
        
        # Extract from first 15 lines (increased from 10)
        for line in lines[:15]:
            line = line.strip()
            if len(line) > 5 and len(line) < 150:  # More flexible length range
                # Enhanced title-like patterns
                title_keywords = [
                    'form', 'statement', 'report', 'document', 'notice', 'certificate',
                    'reward', 'rewards', 'loyalty', 'points', 'benefit', 'benefits',
                    'summary', 'overview', 'details', 'account', 'program', 'scheme'
                ]
                
                line_lower = line.lower()
                
                # Look for title-like patterns
                if any(keyword in line_lower for keyword in title_keywords):
                    if not line_lower.startswith(('the ', 'this ', 'please ', 'note:', 'dear ', 'thank')):
                        titles.append(line)
                        
                # Look for all-caps titles (more flexible)
                if line.isupper() and len(line.split()) >= 2 and len(line.split()) <= 8:
                    titles.append(line)
                
                # Look for title case patterns (First Letter Of Each Word)
                words = line.split()
                if (len(words) >= 2 and len(words) <= 6 and 
                    all(word[0].isupper() if word[0].isalpha() else True for word in words) and
                    any(keyword in line_lower for keyword in title_keywords)):
                    titles.append(line)
        
        # Also search for document type terms in the text
        doc_type_words = self.document_type.lower().split()
        for doc_word in doc_type_words:
            if len(doc_word) > 3:
                # Find phrases containing document type words
                for line in lines[:20]:
                    line = line.strip()
                    if (doc_word in line.lower() and 
                        len(line) > 5 and len(line) < 100 and
                        not line.lower().startswith(('the ', 'this ', 'please '))):
                        titles.append(line)
        
        return list(set(titles))  # Remove duplicates

    def _extract_form_codes(self, text: str) -> List[str]:
        """Extract form codes and document identifiers."""
        codes = []
        
        # Enhanced patterns for form codes
        patterns = [
            r'\b[A-Z]{2,6}-[A-Z]{2,6}-[A-Z]{2,6}-\d{2,6}\.\d{2}\.\d{2}\b',  # AGLM-HSE-FRM-012.02.03
            r'\b[A-Z]{2,6}-[A-Z]{2,6}-[A-Z]{2,6}-\d{3,6}\b',                # AGLM-HSE-FRM-012
            r'\b[A-Z]{2,4}-\d{3,6}-\d{2,4}\b',                              # HSE-012-03
            r'\b[A-Z]{2,4}\d{3,6}[A-Z]?\b',                                 # HSE012A
            r'\bForm\s+[A-Z0-9-]{3,15}\b',                                  # Form HSE-123
            r'\b[A-Z]{2,4}/\d{2,4}/\d{2,4}\b',                             # HSE/12/03
        ]
        
        for pattern in patterns:
            matches = re.findall(pattern, text, re.IGNORECASE)
            codes.extend([match.upper() for match in matches])
        
        return list(set(codes))

    def _extract_version_info(self, text: str) -> List[str]:
        """Extract version information from documents."""
        versions = []
        
        patterns = [
            r'\bversion\s+(\d+\.?\d*)\b',
            r'\bv\.?\s*(\d+\.?\d*)\b',
            r'\brev\.?\s*(\d+\.?\d*)\b',
            r'\brevision\s+(\d+\.?\d*)\b'
        ]
        
        for pattern in patterns:
            matches = re.findall(pattern, text, re.IGNORECASE)
            versions.extend([f"Version {match}" for match in matches])
        
        return versions

    def _is_likely_title(self, text: str) -> bool:
        """Check if text is likely a document title."""
        title_indicators = [
            'form', 'statement', 'report', 'document', 'notice', 'policy',
            'procedure', 'checklist', 'assessment', 'certificate', 'permit'
        ]
        
        return any(indicator in text.lower() for indicator in title_indicators)

    def _extract_cross_document_phrases(self, document_tokens: List[List[str]]) -> List[Tuple[str, int]]:
        """Extract phrases that appear across multiple documents."""
        phrase_doc_count = defaultdict(set)
        phrase_total_count = Counter()
        
        for doc_idx, tokens in enumerate(document_tokens):
            if len(tokens) >= 2:
                # Extract bigrams and trigrams
                bigrams = list(ngrams(tokens, 2))
                trigrams = list(ngrams(tokens, 3))
                
                doc_phrases = [' '.join(gram) for gram in bigrams + trigrams]
                
                for phrase in doc_phrases:
                    phrase_doc_count[phrase].add(doc_idx)
                    phrase_total_count[phrase] += 1
        
        # Filter phrases that appear in at least 2 documents
        min_docs = max(2, len(document_tokens) // 3)  # At least 2 docs or 1/3 of total docs
        cross_doc_phrases = []
        
        for phrase, total_count in phrase_total_count.items():
            if len(phrase_doc_count[phrase]) >= min_docs and total_count >= 3:
                # Filter out very common but non-specific phrases
                if not self._is_generic_phrase(phrase):
                    cross_doc_phrases.append((phrase, total_count))
        
        return sorted(cross_doc_phrases, key=lambda x: (len(phrase_doc_count[x[0]]), x[1]), reverse=True)

    def _extract_majority_keywords(self, document_tokens: List[List[str]]) -> List[Tuple[str, int]]:
        """Extract keywords that appear in majority of documents."""
        keyword_doc_count = defaultdict(set)
        keyword_total_count = Counter()
        
        for doc_idx, tokens in enumerate(document_tokens):
            for token in set(tokens):  # Use set to count each word once per document
                keyword_doc_count[token].add(doc_idx)
                keyword_total_count[token] += tokens.count(token)
        
        # Filter keywords that appear in majority of documents
        min_docs = max(2, len(document_tokens) // 2)  # At least half the documents
        majority_keywords = []
        
        for keyword, total_count in keyword_total_count.items():
            if len(keyword_doc_count[keyword]) >= min_docs and len(keyword) > 3:
                # Skip very generic words
                if not self._is_generic_keyword(keyword):
                    majority_keywords.append((keyword, total_count))
        
        return sorted(majority_keywords, key=lambda x: (len(keyword_doc_count[x[0]]), x[1]), reverse=True)

    def _is_generic_phrase(self, phrase: str) -> bool:
        """Check if phrase is too generic for keyword list."""
        generic_phrases = {
            'in the', 'of the', 'and the', 'to the', 'for the', 'on the', 'at the',
            'this is', 'that is', 'there is', 'it is', 'will be', 'has been',
            'have been', 'can be', 'may be', 'should be', 'would be'
        }
        return phrase.lower() in generic_phrases or len(phrase.split()) > 4

    def _extract_high_frequency_phrases(self, documents: List[str], threshold: int) -> List[Tuple[str, int]]:
        """
        Extract phrases (>2 words) that appear in high frequency across documents.
        These qualify for the main list due to consistent presence.
        """
        phrase_doc_count = defaultdict(set)
        phrase_total_count = Counter()
        
        # For financial documents, also extract direct line-by-line phrases
        if any(term in self.document_type.lower() for term in ['income statement', 'financial', 'finance', 'balance sheet', 'cash flow']):
            self._extract_financial_line_items(documents, phrase_doc_count, phrase_total_count)
        
        # For reward documents, extract reward-specific patterns
        if any(term in self.document_type.lower() for term in ['reward', 'loyalty', 'point']):
            self._extract_reward_patterns(documents, phrase_doc_count, phrase_total_count)
        
        for doc_idx, doc in enumerate(documents):
            # Extract sentences and clean them
            sentences = sent_tokenize(doc)
            for sentence in sentences:
                if len(sentence.strip()) < 15:  # Reduced threshold for financial docs
                    continue
                    
                # Extract meaningful phrases from sentences
                tokens = self.clean_text(sentence)
                if len(tokens) >= 2:  # Reduced from 3 to 2 for financial terms
                    # Generate phrases of 2-6 words (reduced from 3-6)
                    for n in range(2, min(7, len(tokens) + 1)):
                        phrases = list(ngrams(tokens, n))
                        for phrase_tuple in phrases:
                            phrase = ' '.join(phrase_tuple)
                            if self._is_business_relevant_phrase(phrase):
                                phrase_doc_count[phrase].add(doc_idx)
                                phrase_total_count[phrase] += 1
        
        # Filter phrases that meet threshold
        high_freq_phrases = []
        for phrase, total_count in phrase_total_count.items():
            doc_count = len(phrase_doc_count[phrase])
            # Reduced threshold requirement for financial documents
            min_threshold = threshold // 2 if self.document_type.lower() in ['income statement', 'income statements'] else threshold
            if doc_count >= min_threshold and total_count >= min_threshold:
                high_freq_phrases.append((phrase, total_count))
        
        return sorted(high_freq_phrases, key=lambda x: (len(phrase_doc_count[x[0]]), x[1]), reverse=True)

    def _extract_supporting_phrases(self, document_tokens: List[List[str]], threshold: int) -> List[Tuple[str, int]]:
        """
        Extract supporting phrases (2+ words) that appear in multiple documents.
        """
        phrase_doc_count = defaultdict(set)
        phrase_total_count = Counter()
        
        for doc_idx, tokens in enumerate(document_tokens):
            if len(tokens) >= 2:
                # Generate 2-4 word phrases
                for n in range(2, min(5, len(tokens) + 1)):
                    phrases = list(ngrams(tokens, n))
                    for phrase_tuple in phrases:
                        phrase = ' '.join(phrase_tuple)
                        if self._is_contextually_relevant(phrase):
                            phrase_doc_count[phrase].add(doc_idx)
                            phrase_total_count[phrase] += 1
        
        # Filter phrases that appear in at least threshold documents
        supporting_phrases = []
        for phrase, total_count in phrase_total_count.items():
            doc_count = len(phrase_doc_count[phrase])
            if doc_count >= threshold and total_count >= threshold:
                supporting_phrases.append((phrase, total_count))
        
        return sorted(supporting_phrases, key=lambda x: (len(phrase_doc_count[x[0]]), x[1]), reverse=True)

    def _extract_contextual_keywords(self, document_tokens: List[List[str]], threshold: int) -> List[Tuple[str, int]]:
        """
        Extract single words that provide context but are not main identifiers.
        Only include very unique/specific terms.
        """
        keyword_doc_count = defaultdict(set)
        keyword_total_count = Counter()
        
        for doc_idx, tokens in enumerate(document_tokens):
            unique_tokens = set(tokens)
            for token in unique_tokens:
                if len(token) > 4 and self._is_unique_business_term(token):
                    keyword_doc_count[token].add(doc_idx)
                    keyword_total_count[token] += tokens.count(token)
        
        # Filter for unique terms that appear across multiple documents
        contextual_keywords = []
        for keyword, total_count in keyword_total_count.items():
            doc_count = len(keyword_doc_count[keyword])
            if doc_count >= threshold:
                contextual_keywords.append((keyword, total_count))
        
        return sorted(contextual_keywords, key=lambda x: (len(keyword_doc_count[x[0]]), x[1]), reverse=True)

    def _get_ai_recommendations(self, documents: List[str], existing_phrases: List[Tuple[str, int]], 
                              existing_keywords: List[Tuple[str, int]]) -> Dict[str, List[Tuple[str, str]]]:
        """
        AI-driven recommendations for additional terms based on document analysis.
        Returns both main list and supporting list recommendations.
        """
        main_recommendations = []
        supporting_recommendations = []
        
        # Analyze document patterns
        combined_text = ' '.join(documents).lower()
        existing_terms_lower = [term.lower() for term, _ in existing_phrases + existing_keywords]
        
        # Document type specific recommendations
        doc_type_recommendations = self._get_document_type_recommendations(combined_text, existing_terms_lower)
        main_recommendations.extend(doc_type_recommendations['main'])
        supporting_recommendations.extend(doc_type_recommendations['supporting'])
        
        # Industry-specific recommendations based on content
        industry_patterns = {
            'financial': {
                'main': ['annual report', 'quarterly statement', 'financial summary', 'audit report'],
                'supporting': ['fiscal year', 'reporting period', 'financial data', 'accounting standards']
            },
            'safety': {
                'main': ['safety protocol', 'incident report', 'hazard assessment', 'safety procedure'],
                'supporting': ['risk management', 'safety compliance', 'hazard identification', 'safety training']
            },
            'reward': {
                'main': ['loyalty program', 'rewards program', 'membership benefits', 'points program'],
                'supporting': ['customer loyalty', 'reward redemption', 'loyalty benefits', 'member privileges']
            },
            'compliance': {
                'main': ['regulatory compliance', 'audit trail', 'compliance report', 'policy document'],
                'supporting': ['regulatory requirements', 'compliance monitoring', 'policy adherence', 'audit findings']
            },
            'training': {
                'main': ['training certificate', 'competency assessment', 'training record', 'certification document'],
                'supporting': ['skill development', 'training program', 'professional development', 'learning outcomes']
            }
        }
        
        # Analyze content for industry patterns
        for category, patterns in industry_patterns.items():
            if self._detect_category_in_content(category, combined_text):
                for pattern in patterns['main']:
                    if pattern.lower() not in existing_terms_lower:
                        main_recommendations.append((pattern.title(), f"AI Main: {category} document pattern"))
                
                for pattern in patterns['supporting']:
                    if pattern.lower() not in existing_terms_lower:
                        supporting_recommendations.append((pattern.title(), f"AI Supporting: {category} context"))
        
        # Frequency-based recommendations
        freq_recommendations = self._get_frequency_based_recommendations(combined_text, existing_terms_lower)
        supporting_recommendations.extend(freq_recommendations)
        
        return {
            'main': main_recommendations[:8],
            'supporting': supporting_recommendations[:12]
        }
    
    def _get_document_type_recommendations(self, combined_text: str, existing_terms: List[str]) -> Dict[str, List[Tuple[str, str]]]:
        """Get recommendations based on document type."""
        main_recs = []
        supporting_recs = []
        
        doc_type_lower = self.document_type.lower()
        
        # Document type specific patterns
        if any(word in doc_type_lower for word in ['statement', 'report']):
            statement_terms = [
                f"{self.document_type} Summary",
                f"{self.document_type} Details", 
                f"{self.document_type} Overview"
            ]
            for term in statement_terms:
                if term.lower() not in existing_terms:
                    main_recs.append((term, "AI Main: Document type variation"))
        
        if 'reward' in doc_type_lower or 'loyalty' in doc_type_lower:
            reward_main = ['Member Statement', 'Account Summary', 'Benefits Statement']
            reward_supporting = ['loyalty tier', 'reward tier', 'membership level', 'account status']
            
            for term in reward_main:
                if term.lower() not in existing_terms:
                    main_recs.append((term, "AI Main: Reward document type"))
            
            for term in reward_supporting:
                if term.lower() not in existing_terms:
                    supporting_recs.append((term, "AI Supporting: Reward context"))
        
        return {'main': main_recs, 'supporting': supporting_recs}
    
    def _detect_category_in_content(self, category: str, text: str) -> bool:
        """Detect if a category is relevant based on content analysis."""
        category_keywords = {
            'financial': ['revenue', 'profit', 'income', 'expense', 'financial', 'accounting', 'fiscal'],
            'safety': ['safety', 'hazard', 'risk', 'incident', 'accident', 'injury', 'dangerous'],
            'reward': ['reward', 'points', 'loyalty', 'member', 'benefits', 'redeem', 'earn'],
            'compliance': ['compliance', 'regulatory', 'audit', 'policy', 'standard', 'requirement'],
            'training': ['training', 'education', 'course', 'certificate', 'skill', 'competency']
        }
        
        keywords = category_keywords.get(category, [])
        return sum(1 for keyword in keywords if keyword in text) >= 2
    
    def _get_frequency_based_recommendations(self, text: str, existing_terms: List[str]) -> List[Tuple[str, str]]:
        """Get recommendations based on frequently occurring but not captured terms."""
        recommendations = []
        
        # Common business phrases that might be missed
        common_phrases = [
            'customer service', 'contact information', 'terms and conditions',
            'privacy policy', 'account information', 'service agreement',
            'business hours', 'support contact', 'customer support'
        ]
        
        for phrase in common_phrases:
            if phrase in text and phrase not in existing_terms:
                recommendations.append((phrase.title(), "AI Supporting: Common business term"))
        
        return recommendations

    def _is_business_relevant_phrase(self, phrase: str) -> bool:
        """
        Check if phrase is business-relevant and suitable for main list.
        """
        # Skip very generic phrases
        generic_starters = ['this is', 'that is', 'it is', 'there is', 'we are', 'you are', 'in the', 'of the', 'and the', 'for the']
        if any(phrase.lower().startswith(starter) for starter in generic_starters):
            return False
        
        # Include business-specific terms
        business_indicators = [
            'form', 'report', 'statement', 'document', 'procedure', 'policy', 'protocol',
            'assessment', 'evaluation', 'analysis', 'review', 'audit', 'inspection',
            'training', 'certification', 'compliance', 'standard', 'requirement'
        ]
        
        # Include financial statement line items
        financial_indicators = [
            'revenue', 'income', 'cost', 'expense', 'profit', 'loss', 'total', 'gross',
            'net', 'operating', 'operation', 'sales', 'purchase', 'inventory', 'stock',
            'depreciation', 'amortisation', 'interest', 'tax', 'dividend', 'earnings',
            'assets', 'liabilities', 'equity', 'capital', 'cash', 'receivables',
            'payables', 'provisions', 'reserves', 'comprehensive', 'extraordinary',
            'materials', 'goods', 'work-in-progress', 'finished', 'raw', 'trading'
        ]
        
        # Include reward/loyalty program terms
        reward_indicators = [
            'reward', 'rewards', 'loyalty', 'points', 'benefit', 'benefits', 'bonus',
            'cashback', 'redemption', 'redeem', 'earned', 'balance', 'program',
            'scheme', 'tier', 'level', 'status', 'member', 'membership', 'account'
        ]
        
        phrase_lower = phrase.lower()
        
        # Check for business, financial, or reward indicators
        has_business_term = any(indicator in phrase_lower for indicator in business_indicators)
        has_financial_term = any(indicator in phrase_lower for indicator in financial_indicators)
        has_reward_term = any(indicator in phrase_lower for indicator in reward_indicators)
        
        # Check if phrase contains document type terms (always relevant)
        doc_type_terms = self.document_type.lower().split()
        if any(term in phrase_lower for term in doc_type_terms if len(term) > 3):
            return True
        
        # For financial documents, be more inclusive
        if self.document_type.lower() in ['income statement', 'income statements', 'financial', 'finance']:
            # Include standard financial phrases even if they don't have explicit indicators
            standard_financial_phrases = [
                'revenue from operation', 'other income', 'total income', 'cost of material',
                'purchase of stock', 'stock in trade', 'employee benefit', 'finance cost',
                'depreciation and amortisation', 'profit before tax', 'tax expense',
                'profit after tax', 'earnings per share', 'other comprehensive income'
            ]
            
            if any(std_phrase in phrase_lower for std_phrase in standard_financial_phrases):
                return True
        
        # For reward/loyalty documents
        if 'reward' in self.document_type.lower() or 'loyalty' in self.document_type.lower():
            reward_phrases = [
                'reward point', 'loyalty point', 'reward program', 'loyalty program',
                'reward balance', 'point balance', 'reward statement', 'loyalty statement',
                'earned point', 'redeemed point', 'point earned', 'point redeemed'
            ]
            
            if any(reward_phrase in phrase_lower for reward_phrase in reward_phrases):
                return True
        
        return has_business_term or has_financial_term or has_reward_term

    def _is_contextually_relevant(self, phrase: str) -> bool:
        """
        Check if phrase provides good context for supporting list.
        """
        # Skip overly generic phrases
        if self._is_generic_phrase(phrase):
            return False
        
        # Include contextual business terms
        contextual_terms = [
            'work', 'task', 'activity', 'process', 'operation', 'condition', 'situation',
            'incident', 'event', 'occurrence', 'issue', 'problem', 'concern',
            'safety', 'health', 'environment', 'quality', 'risk', 'hazard'
        ]
        
        return any(term in phrase.lower() for term in contextual_terms)

    def _is_unique_business_term(self, keyword: str) -> bool:
        """
        Check if single keyword is unique enough for contextual use.
        """
        # Skip very generic words
        if self._is_generic_keyword(keyword):
            return False
        
        # Include specific business/technical terms
        unique_indicators = [
            'supervisor', 'manager', 'coordinator', 'inspector', 'auditor',
            'procedure', 'protocol', 'standard', 'guideline', 'requirement',
            'incident', 'accident', 'hazard', 'violation', 'compliance',
            'equipment', 'machinery', 'facility', 'premises', 'location'
        ]
        
        return keyword.lower() in unique_indicators or len(keyword) > 8

    def _extract_document_type_variants(self) -> List[str]:
        """
        Extract variants of the document type to ensure they appear in main list.
        """
        variants = []
        doc_type = self.document_type.lower()
        
        # Add the exact document type
        variants.append(self.document_type)
        
        # Create variants
        if 'statement' in doc_type:
            # For types like "Rewards Statements", "Income Statements"
            base_term = doc_type.replace('statements', '').replace('statement', '').strip()
            if base_term:
                variants.extend([
                    f"{base_term} statement",
                    f"{base_term} statements",
                    base_term
                ])
        
        if 'report' in doc_type:
            # For types like "Financial Reports"
            base_term = doc_type.replace('reports', '').replace('report', '').strip()
            if base_term:
                variants.extend([
                    f"{base_term} report",
                    f"{base_term} reports",
                    base_term
                ])
        
        if 'form' in doc_type:
            # For types like "HSE Forms"
            base_term = doc_type.replace('forms', '').replace('form', '').strip()
            if base_term:
                variants.extend([
                    f"{base_term} form",
                    f"{base_term} forms",
                    base_term
                ])
        
        # Remove duplicates and return
        return list(set(variants))

    def _extract_filename_identifiers(self) -> List[str]:
        """
        Extract document type identifiers from common filename patterns.
        """
        filename_identifiers = []
        
        # Common filename patterns that indicate document types
        doc_type_lower = self.document_type.lower()
        
        # Extract key terms from document type
        key_terms = []
        for word in doc_type_lower.split():
            if len(word) > 3 and word not in ['the', 'and', 'for', 'with']:
                key_terms.append(word)
        
        # Create filename-based identifiers
        for term in key_terms:
            filename_identifiers.extend([
                term,
                f"{term} document",
                f"{term} file"
            ])
        
        return filename_identifiers

    def _extract_financial_line_items(self, documents: List[str], phrase_doc_count: defaultdict, phrase_total_count: Counter):
        """
        Extract standard financial statement line items directly from documents.
        """
        # Standard financial line item patterns
        financial_patterns = [
            r'revenue\s+from\s+operation[s]?',
            r'other\s+income',
            r'total\s+income',
            r'cost\s+of\s+material[s]?',
            r'purchase\s+of\s+stock[-\s]in[-\s]trade',
            r'employee\s+benefit[s]?',
            r'finance\s+cost[s]?',
            r'depreciation\s+and\s+amortisation',
            r'profit\s+before\s+tax',
            r'tax\s+expense[s]?',
            r'profit\s+after\s+tax',
            r'earnings\s+per\s+share',
            r'other\s+comprehensive\s+income',
            r'inventory\s+finished\s+good[s]?',
            r'work[-\s]in[-\s]progress',
            r'gross\s+profit',
            r'net\s+profit',
            r'operating\s+profit',
            r'interest\s+income',
            r'interest\s+expense[s]?'
        ]
        
        for doc_idx, doc in enumerate(documents):
            doc_lower = doc.lower()
            for pattern in financial_patterns:
                matches = re.findall(pattern, doc_lower)
                for match in matches:
                    # Clean up the match
                    clean_match = re.sub(r'[-\s]+', ' ', match).strip()
                    if len(clean_match.split()) >= 2:  # At least 2 words
                        phrase_doc_count[clean_match].add(doc_idx)
                        phrase_total_count[clean_match] += 1

    def _extract_reward_patterns(self, documents: List[str], phrase_doc_count: defaultdict, phrase_total_count: Counter):
        """
        Extract reward/loyalty program specific patterns from documents.
        """
        reward_patterns = [
            r'reward\s+statement[s]?',
            r'loyalty\s+statement[s]?',
            r'reward\s+point[s]?',
            r'loyalty\s+point[s]?',
            r'point[s]?\s+balance',
            r'reward\s+balance',
            r'point[s]?\s+earned',
            r'point[s]?\s+redeemed',
            r'earned\s+point[s]?',
            r'redeemed\s+point[s]?',
            r'reward\s+program[s]?',
            r'loyalty\s+program[s]?',
            r'membership\s+reward[s]?',
            r'reward\s+summary',
            r'point[s]?\s+summary'
        ]
        
        for doc_idx, doc in enumerate(documents):
            doc_lower = doc.lower()
            for pattern in reward_patterns:
                matches = re.findall(pattern, doc_lower)
                for match in matches:
                    # Clean up the match
                    clean_match = re.sub(r'[-\s]+', ' ', match).strip()
                    if len(clean_match.split()) >= 2:  # At least 2 words
                        phrase_doc_count[clean_match].add(doc_idx)
                        phrase_total_count[clean_match] += 1

    def _is_generic_keyword(self, keyword: str) -> bool:
        """Check if keyword is too generic for keyword list."""
        generic_keywords = {
            'document', 'page', 'section', 'time', 'date', 'name', 'number',
            'information', 'details', 'description', 'comments', 'notes',
            'will', 'would', 'could', 'should', 'must', 'may', 'can',
            'have', 'has', 'had', 'been', 'being', 'are', 'was', 'were'
        }
        return keyword.lower() in generic_keywords

    def _combine_keyword_results(self, freq_keywords: List[Tuple[str, int]], 
                                tfidf_keywords: List[Tuple[str, float]]) -> List[Tuple[str, float]]:
        """Combine frequency and TF-IDF results for final ranking."""
        
        # Normalize frequency scores
        max_freq = max([count for _, count in freq_keywords]) if freq_keywords else 1
        freq_normalized = {word: count/max_freq for word, count in freq_keywords}
        
        # Normalize TF-IDF scores
        max_tfidf = max([score for _, score in tfidf_keywords]) if tfidf_keywords else 1
        tfidf_normalized = {word: score/max_tfidf for word, score in tfidf_keywords}
        
        # Combine scores (weighted average)
        combined_scores = {}
        all_words = set(freq_normalized.keys()) | set(tfidf_normalized.keys())
        
        for word in all_words:
            freq_score = freq_normalized.get(word, 0)
            tfidf_score = tfidf_normalized.get(word, 0)
            # Weight: 60% frequency, 40% TF-IDF
            combined_score = 0.6 * freq_score + 0.4 * tfidf_score
            combined_scores[word] = combined_score
        
        return sorted(combined_scores.items(), key=lambda x: x[1], reverse=True)

    def save_results_to_excel(self, results: Dict[str, Any], output_path: str = None):
        """
        Save extraction results to a single Excel file with 3 tabs: Main List, Supporting List, and Analysis Report.
        
        Args:
            results (Dict[str, Any]): Results from extract_keywords
            output_path (str): Output file path (optional)
        """
        if output_path is None:
            excel_path = f"{self.document_type.replace(' ', '_')}_purview_keywords.xlsx"
        else:
            excel_path = output_path.replace('.csv', '.xlsx') if output_path.endswith('.csv') else f"{output_path}.xlsx"
        
        try:
            # Create Excel writer object
            with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
                # Save Main List tab
                self._save_main_list_excel(results, writer)
                
                # Save Supporting List tab
                self._save_supporting_list_excel(results, writer)
                
                # Save Analysis Report tab
                self._save_analysis_report_excel(results, writer)
            
            logger.info(f"Results saved to Excel file: {excel_path}")
            logger.info(f"  - Tab 1: Main List (High-confidence identifiers)")
            logger.info(f"  - Tab 2: Supporting List (Contextual terms)")
            logger.info(f"  - Tab 3: Analysis Report (Summary and recommendations)")
            
        except Exception as e:
            logger.error(f"Error saving Excel file: {e}")
            # Fallback to CSV if Excel fails
            logger.info("Falling back to CSV format...")
            self._save_csv_fallback(results, output_path)

    def _save_main_list_excel(self, results: Dict[str, Any], writer):
        """Save Main List tab in Excel for high-confidence Purview keywords."""
        try:
            # Prepare data for Main List
            main_data = []
            
            # Add header information
            main_data.append(['Microsoft Purview - MAIN KEYWORD LIST', '', '', ''])
            main_data.append(['Purpose: High-confidence unique identifiers', '', '', ''])
            main_data.append(['Usage: Primary detection with minimal false positives', '', '', ''])
            main_data.append(['Document Type:', self.document_type, '', ''])
            main_data.append(['Analysis Date:', pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S'), '', ''])
            main_data.append(['', '', '', ''])  # Empty row
            
            # Add column headers
            main_data.append(['Term', 'Frequency', 'Type', 'Confidence'])
            
            # Add main list items
            for title, freq in results.get('document_titles', []):
                main_data.append([title, freq, 'Document Title', 'High'])
            
            for code, freq in results.get('form_codes', []):
                main_data.append([code, freq, 'Form Code', 'High'])
            
            for version, freq in results.get('versions', []):
                main_data.append([version, freq, 'Version Info', 'High'])
            
            for phrase, freq in results.get('high_freq_phrases', []):
                main_data.append([phrase, freq, 'High-Frequency Phrase', 'High'])
            
            # AI Recommendations for Main List
            main_data.append(['', '', '', ''])  # Empty row
            main_data.append(['AI RECOMMENDATIONS - MAIN LIST', '', '', ''])
            main_data.append(['Term', 'Rationale', 'Type', 'Confidence'])
            for term, rationale in results.get('ai_recommendations_main', []):
                main_data.append([term, rationale, 'AI Recommendation', 'High'])
            
            # Add usage instructions
            main_data.append(['', '', '', ''])  # Empty row
            main_data.append(['USAGE INSTRUCTIONS', '', '', ''])
            main_data.append(['1. Import these terms as exact match keywords in Purview', '', '', ''])
            main_data.append(['2. Set confidence level to HIGH for all terms', '', '', ''])
            main_data.append(['3. Use as primary indicators for document classification', '', '', ''])
            main_data.append(['4. Combine with Supporting List for comprehensive detection', '', '', ''])
            
            # Create DataFrame and save to Excel tab
            df_main = pd.DataFrame(main_data, columns=['Term', 'Frequency', 'Type', 'Confidence'])
            df_main.to_excel(writer, sheet_name='Main List', index=False, header=False)
            
        except Exception as e:
            logger.error(f"Error saving main list Excel tab: {e}")

    def _save_supporting_list_excel(self, results: Dict[str, Any], writer):
        """Save Supporting List tab in Excel for contextual Purview keywords."""
        try:
            # Prepare data for Supporting List
            supporting_data = []
            
            # Add header information
            supporting_data.append(['Microsoft Purview - SUPPORTING KEYWORD LIST', '', '', ''])
            supporting_data.append(['Purpose: Contextual keywords and phrases', '', '', ''])
            supporting_data.append(['Usage: Secondary detection to support main list matches', '', '', ''])
            supporting_data.append(['Document Type:', self.document_type, '', ''])
            supporting_data.append(['Analysis Date:', pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S'), '', ''])
            supporting_data.append(['', '', '', ''])  # Empty row
            
            # Add contextual keywords section
            supporting_data.append(['CONTEXTUAL KEYWORDS', '', '', ''])
            supporting_data.append(['Keyword', 'Frequency', 'Type', 'Confidence'])
            for keyword, freq in results.get('contextual_keywords', []):
                supporting_data.append([keyword, freq, 'Contextual Keyword', 'Medium'])
            
            supporting_data.append(['', '', '', ''])  # Empty row
            
            # Add contextual phrases section
            supporting_data.append(['CONTEXTUAL PHRASES', '', '', ''])
            supporting_data.append(['Phrase', 'Frequency', 'Type', 'Confidence'])
            for phrase, freq in results.get('contextual_phrases', []):
                supporting_data.append([phrase, freq, 'Contextual Phrase', 'Medium'])
            
            supporting_data.append(['', '', '', ''])  # Empty row
            
            # Add AI recommendations section
            supporting_data.append(['AI RECOMMENDATIONS - SUPPORTING LIST', '', '', ''])
            supporting_data.append(['Term', 'Rationale', 'Type', 'Confidence'])
            for term, rationale in results.get('ai_recommendations_supporting', []):
                supporting_data.append([term, rationale, 'AI Recommendation', 'Medium'])
            
            # Add usage instructions
            supporting_data.append(['', '', '', ''])  # Empty row
            supporting_data.append(['USAGE INSTRUCTIONS', '', '', ''])
            supporting_data.append(['1. Use these terms as supporting evidence with main list', '', '', ''])
            supporting_data.append(['2. Set confidence level to MEDIUM for all terms', '', '', ''])
            supporting_data.append(['3. Configure as AND logic with main list terms', '', '', ''])
            supporting_data.append(['4. Helps reduce false positives when used together', '', '', ''])
            
            # Create DataFrame and save to Excel tab
            df_supporting = pd.DataFrame(supporting_data, columns=['Term', 'Frequency', 'Type', 'Confidence'])
            df_supporting.to_excel(writer, sheet_name='Supporting List', index=False, header=False)
            
        except Exception as e:
            logger.error(f"Error saving supporting list Excel tab: {e}")

    def _save_analysis_report_excel(self, results: Dict[str, Any], writer):
        """Save comprehensive analysis report tab in Excel."""
        try:
            # Prepare data for Analysis Report
            analysis_data = []
            
            # Add header information
            analysis_data.append(['Microsoft Purview - ANALYSIS REPORT', '', ''])
            analysis_data.append(['Document Type:', self.document_type, ''])
            analysis_data.append(['Source Folder:', str(self.folder_path), ''])
            analysis_data.append(['Documents Analyzed:', results['document_count'], ''])
            analysis_data.append(['Total Tokens:', results['total_tokens'], ''])
            analysis_data.append(['Analysis Date:', pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S'), ''])
            analysis_data.append(['', '', ''])  # Empty row
            
            # Add extraction summary
            analysis_data.append(['EXTRACTION SUMMARY', '', ''])
            analysis_data.append(['Category', 'Count', 'Description'])
            analysis_data.append(['Main List Items', len(results['main_list']), 'High-confidence unique identifiers'])
            analysis_data.append(['Supporting List Items', len(results['supporting_list']), 'Contextual keywords and phrases'])
            analysis_data.append(['Document Titles', len(results.get('document_titles', [])), 'Unique document titles found'])
            analysis_data.append(['Form Codes', len(results.get('form_codes', [])), 'Form codes and identifiers'])
            analysis_data.append(['Version Info', len(results.get('versions', [])), 'Version information'])
            analysis_data.append(['High-Frequency Phrases', len(results.get('high_freq_phrases', [])), 'Cross-document consistent phrases'])
            analysis_data.append(['AI Recommendations (Main)', len(results.get('ai_recommendations_main', [])), 'AI-suggested main list terms'])
            analysis_data.append(['AI Recommendations (Supporting)', len(results.get('ai_recommendations_supporting', [])), 'AI-suggested supporting terms'])
            
            analysis_data.append(['', '', ''])  # Empty row
            
            # Add Purview configuration recommendations
            analysis_data.append(['PURVIEW CONFIGURATION RECOMMENDATIONS', '', ''])
            analysis_data.append(['Recommendation', 'Value', 'Notes'])
            analysis_data.append(['Primary Detection Method', 'Main List Terms', 'Use for initial document identification'])
            analysis_data.append(['Secondary Detection Method', 'Supporting List + Main List', 'Use AND logic for higher precision'])
            analysis_data.append(['Confidence Threshold', 'High for Main, Medium for Supporting', 'Minimize false positives'])
            analysis_data.append(['Classification Logic', 'Main List OR (Main List AND Supporting List)', 'Flexible but precise detection'])
            doc_count = results.get('document_count', 0)
            analysis_data.append(['Recommended Threshold', f'Main: {doc_count // 2} docs, Supporting: {doc_count // 5} docs', 'Dynamic thresholds based on document count'])
            
            # Create DataFrame and save to Excel tab
            df_analysis = pd.DataFrame(analysis_data, columns=['Category', 'Value', 'Notes'])
            df_analysis.to_excel(writer, sheet_name='Analysis Report', index=False, header=False)
            
        except Exception as e:
            logger.error(f"Error saving analysis report Excel tab: {e}")

    def _save_csv_fallback(self, results: Dict[str, Any], output_path: str = None):
        """Fallback method to save CSV files if Excel generation fails."""
        if output_path is None:
            base_name = f"{self.document_type.replace(' ', '_')}_purview"
        else:
            base_name = output_path.replace('.csv', '').replace('.xlsx', '')
        
        # Save a simple combined CSV file
        csv_path = f"{base_name}_combined.csv"
        try:
            with open(csv_path, 'w', newline='', encoding='utf-8') as csvfile:
                writer = csv.writer(csvfile)
                
                # Write header
                writer.writerow(['Microsoft Purview Keyword Extraction Results'])
                writer.writerow(['Document Type:', self.document_type])
                writer.writerow(['Documents Analyzed:', results['document_count']])
                writer.writerow([])
                
                # Write main list
                writer.writerow(['MAIN LIST KEYWORDS'])
                writer.writerow(['Term', 'Frequency', 'Type'])
                for title, freq in results.get('document_titles', []):
                    writer.writerow([title, freq, 'Document Title'])
                for code, freq in results.get('form_codes', []):
                    writer.writerow([code, freq, 'Form Code'])
                for phrase, freq in results.get('high_freq_phrases', []):
                    writer.writerow([phrase, freq, 'High-Frequency Phrase'])
                
                writer.writerow([])
                
                # Write supporting list
                writer.writerow(['SUPPORTING LIST KEYWORDS'])
                writer.writerow(['Term', 'Frequency', 'Type'])
                for keyword, freq in results.get('contextual_keywords', []):
                    writer.writerow([keyword, freq, 'Contextual Keyword'])
                for phrase, freq in results.get('contextual_phrases', []):
                    writer.writerow([phrase, freq, 'Contextual Phrase'])
                
            logger.info(f"Fallback CSV file saved: {csv_path}")
            
        except Exception as e:
            logger.error(f"Error saving fallback CSV: {e}")

    def main(self, output_path: str = None) -> Dict[str, Any]:
        """
        Main orchestration function to run the complete keyword extraction process.
        
        Args:
            output_path (str): Optional output file path
            
        Returns:
            Dict[str, Any]: Extraction results
        """
        logger.info(f"Starting keyword extraction for: {self.document_type}")
        logger.info(f"Analyzing folder: {self.folder_path}")
        
        # Check if folder exists
        if not self.folder_path.exists():
            raise FileNotFoundError(f"Folder not found: {self.folder_path}")
        
        # Find all supported documents
        document_files = []
        for ext in self.supported_extensions:
            document_files.extend(self.folder_path.glob(f"*{ext}"))
        
        if not document_files:
            logger.warning("No supported documents found in the folder.")
            return {"keywords": [], "phrases": [], "identifiers": [], "document_count": 0, "total_tokens": 0}
        
        logger.info(f"Found {len(document_files)} documents to analyze")
        
        # Extract text from all documents
        documents = []
        for file_path in document_files:
            logger.info(f"Processing: {file_path.name}")
            text = self.extract_text(file_path)
            if text.strip():  # Only add non-empty documents
                documents.append(text)
        
        if not documents:
            logger.warning("No text could be extracted from the documents.")
            return {"keywords": [], "phrases": [], "identifiers": [], "document_count": 0, "total_tokens": 0}
        
        # Extract keywords and phrases
        results = self.extract_keywords(documents)
        
        # Save results to Excel
        self.save_results_to_excel(results, output_path)
        
        # Display summary
        print(f"\n=== MICROSOFT PURVIEW KEYWORD EXTRACTION SUMMARY ===")
        print(f"Document Type: {self.document_type}")
        print(f"Documents Processed: {results['document_count']}")
        print(f"Total Tokens: {results['total_tokens']}")
        
        print(f"\n🎯 MAIN LIST (High-Confidence Identifiers): {len(results['main_list'])} items")
        print("   Purpose: Primary detection with minimal false positives")
        
        if results.get('document_titles'):
            print(f"\n   📋 Document Titles:")
            for i, (title, freq) in enumerate(results['document_titles'][:5], 1):
                print(f"   {i:2}. {title:<50} (Found in {freq} docs)")
        
        if results.get('form_codes'):
            print(f"\n   🏷️  Form Codes:")
            for i, (code, freq) in enumerate(results['form_codes'][:5], 1):
                print(f"   {i:2}. {code:<20} (Found in {freq} docs)")
        
        if results.get('high_freq_phrases'):
            print(f"\n   📝 High-Frequency Phrases:")
            for i, (phrase, freq) in enumerate(results['high_freq_phrases'][:5], 1):
                print(f"   {i:2}. {phrase:<40} (Frequency: {freq})")
        
        print(f"\n🔍 SUPPORTING LIST (Contextual Terms): {len(results['supporting_list'])} items")
        print("   Purpose: Secondary detection to support main list matches")
        
        if results.get('contextual_keywords'):
            print(f"\n   🔤 Contextual Keywords:")
            for i, (keyword, freq) in enumerate(results['contextual_keywords'][:5], 1):
                print(f"   {i:2}. {keyword:<20} (Frequency: {freq})")
        
        if results.get('contextual_phrases'):
            print(f"\n   💬 Contextual Phrases:")
            for i, (phrase, freq) in enumerate(results['contextual_phrases'][:5], 1):
                print(f"   {i:2}. {phrase:<35} (Frequency: {freq})")
        
        if results.get('ai_recommendations'):
            print(f"\n   🤖 AI Recommendations:")
            for i, (term, rationale) in enumerate(results['ai_recommendations'][:3], 1):
                print(f"   {i:2}. {term:<25} ({rationale})")
        
        print(f"\n✅ Ready for Microsoft Purview Configuration!")
        print(f"   � Excel File Generated with 3 Tabs:")
        print(f"       Tab 1: Main List - HIGH confidence exact matches")
        print(f"       Tab 2: Supporting List - MEDIUM confidence with AND logic")
        print(f"       Tab 3: Analysis Report - Summary and recommendations")
        
        return results


def main():
    """
    Command-line interface for the keyword extractor.
    """
    import argparse
    
    parser = argparse.ArgumentParser(description='Extract keywords from documents for Microsoft Purview')
    parser.add_argument('folder_path', help='Path to folder containing documents')
    parser.add_argument('--document-type', '-t', default='General Documents', 
                       help='Description of document type/context')
    parser.add_argument('--output', '-o', help='Output Excel file path (will create .xlsx file with 3 tabs)')
    
    args = parser.parse_args()
    
    try:
        extractor = DocumentKeywordExtractor(args.folder_path, args.document_type)
        results = extractor.main(args.output)
        
        print(f"\n✅ Analysis complete! Check the Excel file with 3 tabs for full results.")
        
    except Exception as e:
        logger.error(f"Error during extraction: {e}")
        print(f"❌ Error: {e}")


if __name__ == "__main__":
    main()