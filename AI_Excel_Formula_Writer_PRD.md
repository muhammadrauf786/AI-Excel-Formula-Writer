# Product Requirements Document (PRD)

**Project Title:** Day 089 - AI Excel Formula Writer
**Category:** Python & Pandas - AI Data Engineering
**Target Audience:** Accountants, Financial Analysts.

## 1. Executive Summary & Objective
Sometimes data shouldn't stay in Python; it needs to be handed off to an accountant in Excel. The "AI Excel Formula Writer" takes a Pandas dataframe, writes it to an `.xlsx` file, and uses an LLM to generate and inject complex Excel formulas (like `VLOOKUP`, `INDEX(MATCH)`, or nested `IF` statements) directly into the cells of the exported file.

## 2. Core Features & Capabilities
- **Pandas to Excel:** Uses `openpyxl` engine to write the raw data into an Excel sheet.
- **Formula Generation:** LLM writes native Excel formulas based on user prompts (e.g., "Add a column that calculates a 10% bonus if Sales > 1000").
- **Cell Injection:** The script programmatically injects the generated formula string (e.g., `=IF(B2>1000, B2*0.1, 0)`) down the entire column.

## 3. Technical Specifications & Architecture
- **Language:** Python 3.9+
- **Paradigm:** Excel Automation.
- **Argument Parsing:** `click`.
- **Dependencies:** `python-dotenv`, `openai`, `pandas`, `openpyxl`.

### 3.1 Required Directory Structure
```text
Day_089_AI_Excel_Formula_Writer/
├── Day_089_AI_Excel_Formula_Writer_PRD.md
├── README.md
├── requirements.txt
├── .gitignore
├── LICENSE
├── src/
│   ├── __init__.py
│   ├── formula_ai.py
│   └── excel_injector.py
└── tests/
    ├── __init__.py
    └── test_excel.py
```

## 4. Organic Git & Anti-Bot Strategy
- **README Style:** "Finance/Excel Tooling" style.
- **Commit Strategy (Backdating Script):**
  - **Commit 1:** Message: `Start Excel Formula Writer`.
  - **Commit 2:** Message: `Add openpyxl integration for .xlsx manipulation`.
  - **Commit 3:** Message: `Implement AI formula generation and column injection`.

## 5. Security & Edge Cases
- **Formula Syntax Errors:** If the AI generates an invalid formula, Excel will show `#NAME?` or corrupt the file. The script should use a basic regex to validate that the formula starts with `=` and has matching parentheses.
