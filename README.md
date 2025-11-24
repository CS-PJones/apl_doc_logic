# APL Certificate Language Compliance Checker

An automated insurance compliance tool that compares state-approved Reference Language (RL) documents against customer-facing Certificate documents to identify deviations, omissions, and compliance violations.

## Overview

This tool uses AI-powered analysis (OpenAI GPT-4) combined with fuzzy string matching to:
- Extract and parse clauses from both RL (DOCX/PDF) and Certificate (PDF) documents
- Align corresponding sections and clauses between documents
- Detect meaningful deviations in coverage terms, obligations, timeframes, and exclusions
- Generate detailed compliance reports with severity ratings and suggested fixes

### Key Features

- **Multi-format support**: Handles DOCX, DOC, RTF, and PDF formats for RL documents
- **Intelligent clause matching**: Uses semantic anchors and benefit keys to accurately align clauses
- **Context-aware analysis**: Considers paragraph and neighboring clause context for accurate comparison
- **Range-aware numeric validation**: Validates numeric values against state-specific ranges (e.g., timeframes)
- **Automated document classification**: Distinguishes between certificates and criteria guides
- **CSV output**: Generates timestamped compliance reports with severity categorization

## Prerequisites

### Required Software

#### macOS
- **Python 3.8 or higher** (check with `python3 --version`)
- **Git** (pre-installed on macOS 10.9+)
- *Optional but recommended*: LibreOffice for enhanced DOC/RTF conversion

#### Windows
- **Python 3.8 or higher** - Download from [python.org](https://www.python.org/downloads/)
  - During installation, check "Add Python to PATH"
- **Git** - Download from [git-scm.com](https://git-scm.com/download/win)
- *Optional but recommended*: LibreOffice for enhanced DOC/RTF conversion

### OpenAI API Key

You'll need an OpenAI API key with access to GPT-4. Get one at [platform.openai.com](https://platform.openai.com/api-keys)

## Installation

### macOS

1. **Clone the repository**
   ```bash
   cd ~/Documents
   git clone https://github.com/Cameron-Sky/uw_document_logic.git
   cd uw_document_logic
   ```

2. **Create and activate a virtual environment**
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```

3. **Install dependencies**
   ```bash
   pip install --upgrade pip
   pip install -r requirements.txt
   ```

4. **Configure your API key**
   ```bash
   cp .env.example .env
   ```
   Then edit `.env` and replace `your-openai-api-key-here` with your actual OpenAI API key.

### Windows

1. **Clone the repository**
   Open Command Prompt or PowerShell:
   ```cmd
   cd %USERPROFILE%\Documents
   git clone https://github.com/Cameron-Sky/uw_document_logic.git
   cd uw_document_logic
   ```

2. **Create and activate a virtual environment**
   ```cmd
   python -m venv .venv
   .venv\Scripts\activate
   ```

3. **Install dependencies**
   ```cmd
   python -m pip install --upgrade pip
   pip install -r requirements.txt
   ```

4. **Configure your API key**
   ```cmd
   copy .env.example .env
   ```
   Then edit `.env` in Notepad and replace `your-openai-api-key-here` with your actual OpenAI API key.

## Setting Up for GitHub (For Repository Maintainers)

If you're the repository owner and want to push this to GitHub for the first time:

### Initial Setup

1. **Verify sensitive files are ignored**
   ```bash
   git status
   ```
   Ensure `.env` appears under "Untracked files" (NOT "Changes to be committed")

2. **Add the remote repository**
   ```bash
   git remote add origin https://github.com/Cameron-Sky/uw_document_logic.git
   ```

3. **Stage and commit the core files**
   ```bash
   git add README.md .gitignore .env.example requirements.txt compliance_checker.py psuedo_cert_maker.py
   git commit -m "Initial commit: Add compliance checker with documentation"
   ```

4. **Push to GitHub**
   ```bash
   git branch -M main
   git push -u origin main
   ```

### Important Pre-Push Checklist

- [ ] `.env` is NOT in the staging area (`git status` shows it as untracked)
- [ ] `.env.example` IS being committed (safe template without real keys)
- [ ] No PDF, DOCX, or other confidential documents are being committed
- [ ] `.gitignore` is properly configured and committed
- [ ] You've regenerated your API key if `.env` was ever committed by mistake

## Usage

### Quick Start (Auto-detect mode)

The simplest way to run the checker is to place your documents in the project root and run the script:

1. **Add your documents** to the project folder:
   - One RL document (DOCX, DOC, RTF, or PDF) with "RL" or "CUT" in the filename
   - One Certificate PDF with "CERT" or "CERTIFICATE" in the filename

2. **Run the checker**:

   **macOS:**
   ```bash
   source .venv/bin/activate  # If not already activated
   python compliance_checker.py
   ```

   **Windows:**
   ```cmd
   .venv\Scripts\activate  # If not already activated
   python compliance_checker.py
   ```

3. **View results**:
   - The script will generate a CSV report in the `out/` folder
   - The file will be named `violations_YYYYMMDD_HHMMSS.csv`
   - The report will automatically open when complete

### Advanced Usage

You can customize the behavior using environment variables in your `.env` file:

```bash
# Required
OPEN_AI_API=your-api-key-here

# Optional - defaults shown
LLM_MODEL=gpt-4o                    # AI model to use
MIN_FUZZ=40                          # Minimum similarity score (0-100)
MIN_CLAUSE_LEN=40                    # Minimum clause length to process
```

## Understanding the Output

The compliance report (CSV) includes the following columns:

| Column | Description |
|--------|-------------|
| **section** | Document section where the clause appears |
| **rl_page** | Page number in the RL document |
| **page** | Page number in the Certificate document |
| **similarity** | Fuzzy match score (0-100) |
| **status** | `COMPLIANT`, `DEVIATION`, or `MISSING_IN_CERT` |
| **category** | Type of issue: `omission`, `addition`, `altered_wording`, `wrong_numeric` |
| **severity** | `material` (affects coverage) or `editorial` (minor wording) |
| **why** | Explanation of the deviation |
| **what_it_says** | Actual text in Certificate |
| **should_say** | Expected text from RL |
| **suggested_fix** | Recommended correction |

### Status Types

- **COMPLIANT**: Certificate language matches RL requirements
- **DEVIATION**: Material difference detected that may affect coverage
- **MISSING_IN_CERT**: Required RL clause not found in Certificate

### Severity Levels

- **material**: Changes that affect rights, obligations, coverage scope, timeframes, exclusions, or amounts
- **editorial**: Minor wording changes that don't alter meaning (articles, punctuation, auxiliary verbs)

## Project Structure

```
uw_document_logic/
├── compliance_checker.py      # Main compliance checking application
├── psuedo_cert_maker.py       # Utility: Creates test certificates from RL
├── requirements.txt            # Python dependencies
├── .env                        # Configuration (API key) - DO NOT COMMIT
├── .env.example               # Template for .env file (safe to commit)
├── .gitignore                 # Git ignore rules
├── out/                        # Generated compliance reports
├── _converted/                 # Auto-generated DOCX conversions
└── README.md                   # This file
```

### Additional Utilities

**psuedo_cert_maker.py**: Creates synthetic test certificates from RL documents by resolving variability ranges.

```bash
# Generate a test certificate
python psuedo_cert_maker.py GAO21APLCUT_RL.pdf

# Generate and append schedule pages from existing cert
python psuedo_cert_maker.py GAO21APLCUT_RL.pdf --append-schedule existing_cert.pdf
```

This is useful for testing the compliance checker with known variations.

## Technical Details

### Document Processing Pipeline

1. **Document Classification**: Automatically identifies document type (certificate vs criteria guide)
2. **Text Extraction**: Uses PyMuPDF for PDFs and python-docx for DOCX files
3. **Clause Segmentation**: Intelligently splits documents into semantic clauses
4. **Section Alignment**: Matches corresponding sections using fuzzy matching
5. **Clause Alignment**: Pairs RL clauses with Certificate clauses using:
   - Semantic anchor words (medical/insurance terms)
   - Benefit type keywords
   - Token-based similarity scoring
6. **AI Analysis**: GPT-4 evaluates each pair for compliance, considering:
   - Paragraph context
   - Neighboring clauses (±2 clause window)
   - Placeholder/variable handling
   - Numeric ranges
7. **Report Generation**: Outputs structured CSV with findings and recommendations

### Supported Document Types

**RL (Reference Language):**
- DOCX (preferred)
- DOC (auto-converted via LibreOffice/textutil)
- RTF (auto-converted)
- PDF (with text extraction)

**Certificate:**
- PDF with extractable text

### Dependencies

Key Python packages:
- **openai**: GPT-4 API integration
- **PyMuPDF (fitz)**: PDF text extraction
- **python-docx**: DOCX parsing
- **rapidfuzz**: Fast fuzzy string matching
- **python-dotenv**: Environment variable management

See `requirements.txt` for complete list.

## Troubleshooting

### "Missing API key" Error
Ensure your `.env` file exists and contains:
```
OPEN_AI_API=your-actual-api-key
```

### "Could not find both files" Error
Verify:
- Your RL file has "RL", "CUT", or is a DOCX/PDF in the project root
- Your Certificate file has "CERT" or is a PDF in the project root

### "Could not convert RL" Error
For DOC/RTF files:
- **macOS**: Install LibreOffice or use textutil (pre-installed)
- **Windows**: Install LibreOffice from [libreoffice.org](https://www.libreoffice.org/)

### "ImportError" or Missing Module
Ensure virtual environment is activated and dependencies are installed:
```bash
# macOS/Linux
source .venv/bin/activate
pip install -r requirements.txt

# Windows
.venv\Scripts\activate
pip install -r requirements.txt
```

## Security Notes

**CRITICAL - BEFORE PUSHING TO GITHUB:**

1. **API Key Security**
   - **Never commit your `.env` file** to version control
   - The `.env` file is included in `.gitignore` by default
   - If you accidentally committed your `.env` file, immediately:
     - Regenerate your API key at [platform.openai.com](https://platform.openai.com/api-keys)
     - Remove the file from git history: `git rm --cached .env`
     - Commit the change: `git commit -m "Remove .env from tracking"`

2. **Before First Push**
   ```bash
   # Verify .env is not being tracked
   git status

   # You should see .env under "Untracked files" (red)
   # If it shows under "Changes to be committed" (green), run:
   git rm --cached .env
   ```

3. **Cost Awareness**
   - API usage incurs costs based on OpenAI's pricing for GPT-4
   - Monitor your usage at [platform.openai.com/usage](https://platform.openai.com/usage)
   - Set usage limits to prevent unexpected charges

4. **Document Confidentiality**
   - The `.gitignore` excludes all PDF, DOCX, DOC, and RTF files by default
   - This prevents accidentally committing confidential insurance documents
   - Only commit example/sample files if explicitly needed for documentation

## Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/improvement`)
3. Commit your changes (`git commit -am 'Add new feature'`)
4. Push to the branch (`git push origin feature/improvement`)
5. Open a Pull Request

## License

[Add your license information here]

## Support

For issues or questions:
1. Check the Troubleshooting section above
2. Open an issue on GitHub
3. Contact the maintainers

## Acknowledgments

Built using:
- OpenAI GPT-4 for semantic analysis
- PyMuPDF for PDF processing
- RapidFuzz for efficient string matching
