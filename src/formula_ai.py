"""
Day 089 - AI Excel Formula Writer
src/formula_ai.py

Queries OpenAI to write native Excel formula strings.
Validates syntax (starts with '=', matching parentheses).
"""

import os
import openai
from dotenv import load_dotenv

load_dotenv()

def validate_excel_formula(formula: str) -> bool:
    """Checks basic structure of generated Excel formulas."""
    if not formula.startswith("="):
        return False
    if formula.count("(") != formula.count(")"):
        return False
    return True

def generate_excel_formula(prompt_text: str, columns: list) -> str:
    """Queries OpenAI to write a native Excel formula based on columns and requirements."""
    key = os.getenv("OPENAI_API_KEY")
    if not key:
        # Fallback static formula for testing
        return "=IF(B2>1000, B2*0.1, 0)"
        
    client = openai.OpenAI(api_key=key)
    
    system_prompt = (
        "You are an expert Excel Formula Writer.\n"
        "Generate a single native Excel formula based on the user's instructions and columns.\n"
        f"Available columns: {columns}\n\n"
        "Rules:\n"
        "1. Start the formula with an '='.\n"
        "2. Reference columns relative to row 2 (e.g. B2, C2).\n"
        "3. Return ONLY the formula string itself, with no explanation or backticks."
    )
    
    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": prompt_text}
            ],
            temperature=0.0
        )
        formula = response.choices[0].message.content.strip()
        if validate_excel_formula(formula):
            return formula
    except Exception as e:
        print(f"⚠️ OpenAI formula generation failed: {e}")
        
    return "=IF(B2>1000, B2*0.1, 0)"
