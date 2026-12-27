# AI Excel Formula Writer: Plain English To Excel Formula

A command line sketch that loads a CSV or JSON file, asks a model for one native Excel formula from a plain English prompt, and injects that formula down a target column of an exported workbook.

Write-up with honest limits: https://muhammadrauf.com/ai-excel-formula-writer-excel-formula-generator/

## Honest scope

- The pipeline is real: Click command with required prompt and target column, CSV and JSON loading through pandas, temperature zero formula generation anchored to row two, template printed before injection, openpyxl workbook writing, absolute row references survive adjustment.
- Missing key, model request failure and invalid model reply all silently substitute the same hardcoded bonus formula, ten percent of column B over a thousand, whatever the prompt asked for. No label in the terminal success message or the file. Read every formula before handing a workbook to finance.
- Row adjustment is one regex over letters followed by digits. Verified directly: relative ranges collapse (a sum over B2 to B100 becomes B5 to B5 on row five), text labels rewrite (Q1 becomes Q5), sheet names rewrite (Sheet1 becomes Sheet5), function names rewrite (LOG10 becomes LOG5), scientific notation rewrites (1E3 becomes 1E5), header and previous row references become own row references.
- Validation is an equals sign plus a parenthesis count. Verified directly: reversed parentheses, invented function names and unclosed quotes pass. No function allowlist, argument, column bounds, Excel version, separator locale or circular reference check. The target column is offered to the model, so self reference is possible. Hyperlink, web service and external workbook formulas pass the gate.
- Only column names are sent to the model. No letter map, types, sample values, currency, rounding, version or locale, so column letters and category spellings are guessed. Column names and prompt go to a third party provider with no terminal notice or local option. Model name hardcoded, no timeout, retry or cost ceiling.
- The workbook is saved before the model is queried, so an invalid template leaves a half finished file on disk. An existing target column is overwritten with blanks, the output path is overwritten silently, empty data reports success, and there is no preview, approval, reopen or sample evaluation. No formatting, frozen header, filters or number formats. Injected formulas have no cached values, so data only readers see blanks until Excel recalculates.
- The test file imports the injector as a top level module, but the injector uses a relative import, so the import fails before any assertion runs, verified directly. The entry point only works launched as a package module. Pytest is listed as a runtime dependency with no upper bounds.

## Installation

```bash
git clone https://github.com/muhammadrauf786/AI-Excel-Formula-Writer.git
cd AI-Excel-Formula-Writer
pip install -r requirements.txt
# Create a .env file with OPENAI_API_KEY, then:
python -m src.excel_injector sales.csv --prompt "10% bonus if Sales over 1000" --col Bonus
```

## Usage

Use it on a copy of a small, non sensitive file. Read the printed template, then open the workbook and read the injected formulas on several rows before trusting any total, especially after a missing key, a warning line, or a lookup prompt. Do not hand the file to finance until the silent fallback and regex adjustment are fixed.

## Testing

Syntax checks passed on all three Python files on 28 December 2026. The validator and row adjuster logic were executed directly against fifteen formula cases, plus a small openpyxl cached value check. The existing pytest suite was not run because pytest is not installed in this check and its import path fails on the relative import. No Excel, terminal session or model was run. This README is based on a static trace plus those direct checks.

## Build order

1. Remove the silent fallback, fail loudly instead.
2. Parse formulas properly, translate references by token.
3. Function allowlist, ban external and web formulas.
4. Send a letter map with types and masked samples.
5. Excel version and separator locale options.
6. Preview and approve the template before writing.
7. Protect existing columns and output files.
8. Evaluate sample rows and compare with the prompt.
9. Formatting, frozen header, number formats.
10. Fix the test import, add injection integration tests.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md). Treat generated formulas as untrusted code until the validator is real.

## License

MIT, see [LICENSE](LICENSE).
