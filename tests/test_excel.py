import sys
from pathlib import Path
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from formula_ai import validate_excel_formula
from excel_injector import adjust_formula_row

def test_formula_validators():
    assert validate_excel_formula("=SUM(A2:B2)") is True
    assert validate_excel_formula("SUM(A2:B2)") is False # missing =
    assert validate_excel_formula("=SUM(A2:B2") is False # mismatched parens

def test_formula_row_adjuster():
    formula = "=IF(B2>1000, B2*0.1, 0)"
    
    # Adjust for row 5
    adjusted = adjust_formula_row(formula, 5)
    assert adjusted == "=IF(B5>1000, B5*0.1, 0)"
