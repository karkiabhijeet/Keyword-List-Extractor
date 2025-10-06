# 🔍 Microsoft Purview Keyword List Extractor

A powerful Python tool that analyzes documents and extracts intelligent keyword lists specifically designed for Microsoft Purview data governance, compliance, and data loss prevention (DLP) policies.

## 🚀 Quick Start

### Installation

1. **Clone or download this repository**
   ```bash
   git clone <your-repository-url>
   cd keyword-list-extractor
   ```

2. **Install required dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Download NLTK data (one-time setup)**
   ```python
   python -c "import nltk; nltk.download('punkt'); nltk.download('stopwords'); nltk.download('wordnet')"
   ```

### Basic Usage

**Command Line Interface:**
```bash
python keyword_extractor.py "path/to/your/documents" --document-type "Your Document Type" --output "OutputFileName"
```

**Example:**
```bash
python keyword_extractor.py "C:\Documents\Financial Reports" --document-type "Financial Statements" --output "Financial_Keywords"
```

**Python Script:**
```python
from keyword_extractor import DocumentKeywordExtractor

# Initialize the extractor
extractor = DocumentKeywordExtractor(
    folder_path="path/to/documents",
    document_type="Document Type Description"
)

# Run analysis and get results
results = extractor.extract_keywords()
```

## 📋 Command Line Options

| Parameter | Required | Description | Example |
|-----------|----------|-------------|---------|
| `folder_path` | ✅ | Path to folder containing documents | `"C:\Documents\Reports"` |
| `--document-type` | ✅ | Description of document type | `"Financial Statements"` |
| `--output` | ❌ | Output filename (without extension) | `"Financial_Keywords"` |

## 📊 Output Format

The tool generates a single Excel file with **3 comprehensive tabs**:

### 📋 Tab 1: Main List (High-Confidence Identifiers)
- **Purpose**: Primary document identifiers with minimal false positives
- **Usage**: Direct keyword matching in Microsoft Purview
- **Content**: Document titles, form codes, unique identifiers, high-frequency business terms
- **Confidence**: HIGH - Ready for exact match rules

### 🔍 Tab 2: Supporting List (Contextual Terms) 
- **Purpose**: Secondary terms that provide context and support main list detection
- **Usage**: Combined with main list using AND logic for enhanced accuracy
- **Content**: Industry terminology, contextual keywords, related phrases
- **Confidence**: MEDIUM - Use with main list for comprehensive coverage

### 📈 Tab 3: Analysis Report
- **Purpose**: Complete analysis summary and recommendations
- **Content**: Document statistics, frequency analysis, AI recommendations, implementation guidance

## 🎯 Supported Document Formats

| Format | Extension | Notes |
|--------|-----------|-------|
| PDF | `.pdf` | Text extraction using PyPDF2 |
| Word | `.docx` | Full text and metadata extraction |
| PowerPoint | `.pptx` | Slide content and notes |
| Excel | `.xlsx` | Cell content and sheet names |
| Text | `.txt` | Direct text processing |
| HTML | `.html`, `.htm` | Web content with tag removal |

## 💡 Usage Examples

### Example 1: Financial Documents
```bash
python keyword_extractor.py "C:\Finance\Income_Statements" --document-type "Income Statements" --output "Finance_Purview_Keywords"
```

**Expected Output:**
- **Main List**: "Income Statement", "Revenue Recognition", "Net Income", "Total Assets"
- **Supporting List**: "financial performance", "accounting period", "fiscal year"

### Example 2: HR Documents
```bash
python keyword_extractor.py "C:\HR\Employee_Records" --document-type "Employee Records" --output "HR_Compliance_Keywords"
```

**Expected Output:**
- **Main List**: "Employee ID", "Personnel Record", "Performance Review"  
- **Supporting List**: "human resources", "employee data", "confidential information"

### Example 3: Safety Documents
```bash
python keyword_extractor.py "C:\Safety\HSE_Forms" --document-type "Health Safety Environment Forms" --output "HSE_Keywords"
```

**Expected Output:**
- **Main List**: "Incident Report", "Safety Assessment", "Hazard Identification"
- **Supporting List**: "safety protocol", "risk management", "workplace safety"

## 🧠 How It Works

### 1. **Document Processing Pipeline**

```mermaid
graph LR
    A[Documents] --> B[Text Extraction]
    B --> C[Text Cleaning]
    C --> D[Tokenization]
    D --> E[Keyword Analysis]
    E --> F[AI Recommendations]
    F --> G[Excel Output]
```

### 2. **Text Extraction & Cleaning**
- **Multi-format support**: Handles PDF, DOCX, PPTX, XLSX, TXT, HTML
- **Text normalization**: Removes special characters, standardizes spacing
- **Language processing**: Tokenization, lemmatization, stopword removal
- **Business focus**: Filters out generic terms, prioritizes business language

### 3. **Intelligent Keyword Extraction**

#### **A. Statistical Analysis (TF-IDF)**
- **Term Frequency**: How often terms appear in documents
- **Inverse Document Frequency**: Prioritizes unique, distinctive terms
- **Relevance Scoring**: Combines frequency with business relevance

#### **B. N-gram Analysis**
- **Unigrams**: Single words (`"invoice"`, `"contract"`)
- **Bigrams**: Two-word phrases (`"purchase order"`, `"tax return"`)
- **Trigrams**: Three-word phrases (`"quarterly financial report"`)

#### **C. Dynamic Thresholding**
```python
# Automatic threshold calculation based on document count
main_threshold = max(5, int(document_count * 0.5))    # 50% of documents
supporting_threshold = max(3, int(document_count * 0.2))  # 20% of documents
```

### 4. **AI-Powered Recommendations System**

#### **Industry Pattern Recognition**
The system includes built-in knowledge bases for different industries:

```python
industry_patterns = {
    'financial': {
        'main': ['annual report', 'quarterly statement', 'financial summary'],
        'supporting': ['fiscal year', 'reporting period', 'financial data']
    },
    'safety': {
        'main': ['safety protocol', 'incident report', 'hazard assessment'],
        'supporting': ['risk management', 'safety compliance', 'safety training']
    },
    'reward': {
        'main': ['loyalty program', 'rewards program', 'membership benefits'],
        'supporting': ['customer loyalty', 'reward redemption', 'member privileges']
    }
}
```

#### **Document Type Analysis**
- **Automatic categorization**: Analyzes content to determine document category
- **Contextual suggestions**: Provides industry-specific recommendations
- **Missing term detection**: Identifies commonly expected terms not found in documents

#### **Business Relevance Filtering**
```python
# Prioritizes business-specific terms
business_indicators = [
    'form', 'report', 'statement', 'document', 'procedure', 'policy',
    'assessment', 'evaluation', 'analysis', 'review', 'audit'
]

# Includes financial terminology
financial_indicators = [
    'revenue', 'income', 'expense', 'profit', 'assets', 'liabilities',
    'equity', 'cash', 'inventory', 'depreciation'
]
```

### 5. **Dual-List Architecture**

#### **Main List Criteria (High Confidence)**
- ✅ Document titles and form names
- ✅ Unique identifiers and codes  
- ✅ High-frequency business terms (appears in 50%+ of documents)
- ✅ Industry-specific primary terminology
- ✅ Regulatory and compliance codes

#### **Supporting List Criteria (Medium Confidence)**
- ✅ Contextual business terminology
- ✅ Industry-related phrases (appears in 20%+ of documents)
- ✅ Common business processes and concepts
- ✅ Secondary identifiers and references
- ✅ Related terminology that supports main list detection

## 🎯 Microsoft Purview Integration

### Recommended Implementation Strategy

#### **1. Sensitive Information Types (SIT)**
```xml
<!-- Use Main List terms for exact matching -->
<Entity id="main-list-terms" patternsProximity="300" recommendedConfidence="85">
    <Pattern confidenceLevel="85">
        <IdMatch idRef="MainListKeywords"/>
    </Pattern>
</Entity>
```

#### **2. DLP Policies** 
```
Policy Configuration:
- Primary Keywords: Main List (Exact Match)
- Secondary Keywords: Supporting List (Contextual Match)  
- Logic: (Main List Term) AND (Supporting List Term)
- Confidence: High for Main List, Medium for Supporting List
```

#### **3. Retention Labels**
- **High Priority**: Documents containing Main List terms
- **Standard Priority**: Documents with Supporting List terms only
- **Automated Classification**: Based on keyword combination patterns

### Implementation Steps

1. **Import Keywords**
   - Upload Main List as primary identifiers
   - Configure Supporting List as contextual enhancers

2. **Create Custom SIT**
   - Define patterns using extracted keywords
   - Set confidence levels based on list type

3. **Configure DLP Policies**
   - Combine Main + Supporting lists for comprehensive coverage
   - Adjust sensitivity based on keyword combinations

4. **Test and Refine**
   - Monitor detection accuracy
   - Adjust thresholds based on false positive rates

## 🔧 Technical Requirements

### System Requirements
- **Python**: 3.8 or higher
- **Memory**: 4GB RAM minimum (8GB recommended for large document sets)
- **Storage**: 100MB for installation + space for document analysis

### Dependencies
```
PyPDF2==3.0.1           # PDF text extraction
python-docx==1.1.2       # Word document processing  
python-pptx==0.6.23      # PowerPoint processing
openpyxl==3.1.2          # Excel file handling
nltk==3.8.1              # Natural language processing
scikit-learn==1.3.2      # TF-IDF analysis and ML algorithms
pandas==2.1.4            # Data manipulation and analysis
beautifulsoup4==4.12.2   # HTML parsing
lxml==4.9.3              # XML/HTML processing engine
```

## 📊 Performance Benchmarks

| Document Count | Processing Time | Memory Usage | Output Quality |
|----------------|-----------------|--------------|----------------|
| 1-50 docs | < 1 minute | 100-200MB | Excellent |
| 51-200 docs | 1-3 minutes | 200-400MB | Excellent |
| 201-500 docs | 3-8 minutes | 400-800MB | Very Good |
| 500+ docs | 8+ minutes | 800MB+ | Good |

## 🚨 Troubleshooting

### Common Issues

#### **"No module named 'nltk'"**
```bash
pip install nltk
python -c "import nltk; nltk.download('punkt'); nltk.download('stopwords'); nltk.download('wordnet')"
```

#### **"Permission denied" errors**
- Ensure you have read permissions for document folder
- Check that output directory is writable
- Run PowerShell/Command Prompt as Administrator if needed

#### **"No documents found"**
- Verify folder path is correct and contains supported file formats
- Check that files are not password-protected or corrupted

#### **Poor keyword quality**
- Ensure document type description is accurate and specific
- Try with more documents (minimum 10-20 recommended)
- Review that documents contain business-relevant content

### Performance Optimization

#### **For Large Document Sets (500+ files):**
```bash
# Process in batches
python keyword_extractor.py "batch_1" --document-type "Type" --output "batch_1_keywords"
python keyword_extractor.py "batch_2" --document-type "Type" --output "batch_2_keywords"
```

#### **Memory Management:**
- Close other applications when processing large document sets
- Use 64-bit Python for better memory handling
- Consider splitting very large folders into smaller batches

## 📝 Best Practices

### Document Preparation
1. **Organize by Type**: Group similar documents in dedicated folders
2. **Clean File Names**: Use descriptive, consistent naming conventions  
3. **Remove Duplicates**: Eliminate duplicate documents to improve accuracy
4. **Quality Check**: Ensure documents contain meaningful business content

### Keyword Extraction Tips
1. **Specific Document Types**: Use precise document type descriptions
   - ✅ Good: `"Quarterly Financial Statements"`
   - ❌ Avoid: `"Business Documents"`

2. **Sufficient Sample Size**: Minimum 10-20 documents for reliable patterns
3. **Consistent Content**: Documents should be of similar type and purpose
4. **Regular Updates**: Re-run analysis when document collections change significantly

### Purview Implementation
1. **Start Small**: Begin with high-confidence Main List terms
2. **Test Thoroughly**: Validate detection accuracy before full deployment
3. **Monitor Performance**: Track false positives and adjust thresholds
4. **Iterative Improvement**: Refine keyword lists based on real-world performance

## 🤝 Contributing

We welcome contributions! Please feel free to:
- Report bugs and issues
- Suggest new features  
- Submit pull requests
- Improve documentation

## 📄 License

This project is licensed under the MIT License - see the LICENSE file for details.

## 🆘 Support

For questions, issues, or support:
1. Check the troubleshooting section above
2. Review existing GitHub issues
3. Create a new issue with detailed description and error messages
4. Include sample documents (anonymized) when possible

---

**🎯 Ready to enhance your Microsoft Purview data governance with intelligent keyword extraction!**