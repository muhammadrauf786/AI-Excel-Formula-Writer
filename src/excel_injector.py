"""
Day 089 - AI Excel Formula Writer
src/excel_injector.py

Writes dataframes to Excel via openpyxl and injects formulas adjusting row index numbers.
CLI entry point.
"""

import sys
import re
import click
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook

from .formula_ai import generate_excel_formula, validate_excel_formula

def adjust_formula_row(formula: str, row_num: int) -> str:
    """Replaces reference numbers in formula strings with the current row index."""
    # Find any cell reference (e.g., A2, B2, AA2, A15) and replace row digits with row_num
    # We look for letters followed by digits: (e.g. B2 -> B3)
    def repl(match):
        col = match.group(1)
        return f"{col}{row_num}"
        
    return re.sub(r"([A-Za-z]+)\d+", repl, formula)

def inject_excel_formula(df: pd.DataFrame, output_xlsx: Path, prompt_text: str, target_col: str):
    """Saves dataframe, opens workbook, and injects formulas dynamically."""
    # Ensure target column exists in DataFrame (empty slots)
    df = df.copy()
    df[target_col] = ""
    
    # Save to Excel
    df.to_excel(output_xlsx, index=False)
    
    columns = df.columns.tolist()
    
    print("🧠 Querying AI to write native Excel formula...")
    formula_template = generate_excel_formula(prompt_text, columns)
    print(f"⚙️ Formula template (Row 2 base): {formula_template}")
    
    if not validate_excel_formula(formula_template):
        print("❌ Error: Generated formula is invalid or corrupt.")
        sys.exit(1)
        
    # Open workbook
    wb = load_workbook(output_xlsx)
    ws = wb.active
    
    # Identify target column index (1-based for openpyxl)
    target_idx = columns.index(target_col) + 1
    
    # Row 1 is header, data starts at Row 2
    for r in range(2, len(df) + 2):
        adjusted_formula = adjust_formula_row(formula_template, r)
        ws.cell(row=r, column=target_idx, value=adjusted_formula)
        
    wb.save(output_xlsx)
    print(f"🎉 Successfully injected formulas down column '{target_col}'!")

@click.command()
@click.argument("file", type=click.Path(exists=True))
@click.option("--prompt", "-p", required=True, help="Formula logic description.")
@click.option("--col", "-c", required=True, help="Column name to inject formula into.")
@click.option("--output", "-o", type=click.Path(), default="formula_injected.xlsx", help="Output Excel path.")
def main(file, prompt, col, output):
    """AI Excel Formula Writer - Injects AI-generated formulas into exported sheets."""
    df = pd.read_csv(file) if Path(file).suffix.lower() == ".csv" else pd.read_json(file)
    
    click.echo(f"⚙️ Running formula injection pipeline on: {output}...")
    inject_excel_formula(df, Path(output), prompt, col)
    
    click.secho(f"\n🎉 File successfully saved to: {output}", fg="green", bold=True)

if __name__ == "__main__":
    main()
