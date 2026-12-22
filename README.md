# minimal-abundant-search

A Python search engine for discovering **odd minimal abundant numbers** using recursive backtracking, branch-and-bound pruning (`theoretical_max` and `max_possible`), heuristic prime ordering (`weakness`), exact rational arithmetic (`fractions.Fraction`), and formatted Excel export via `pandas` and `openpyxl`.

## Overview

A positive integer *n* is **abundant** if its abundancy ratio satisfies:

`σ(n) / n > 2`

This project searches over combinations of distinct odd prime bases and finds minimal abundant exponent vectors (where decreasing any exponent greater than 1 causes the number to lose its abundancy). All ratios are verified using exact rational arithmetic to avoid floating-point rounding errors.

## Features

- **Prime Set Generation with Pruning (`generate_prime_sets`):** Eliminates prime combinations early when their upper-bound ratio (`theoretical_max`) cannot exceed 2.
- **Recursive Backtracking (`search`):** Uses branch-and-bound pruning (`max_possible`) and heuristic ordering (`weakness`) to focus on the most promising prime bases first.
- **Exact Arithmetic:** Uses Python's built-in `Fraction` class for exact abundancy ratios and exact distances from 2.
- **Formatted Excel Export:** Saves deduplicated results into a styled Excel workbook (`FINAL CHECK.xlsx`) featuring Unicode superscript prime factorizations, auto-filters, frozen header panes, alternating row colors, and helper columns for sorting.

## Configuration

All key search parameters are defined as constants at the top of the script and can be easily modified before running:

| Constant | Default Value | Description |
| :--- | :---: | :--- |
| `NUM_BASES` | `5` | Number of distinct odd prime bases considered in each combination. |
| `MAX_PRIME` | `1000` | Upper limit for the odd prime bases included in the search (primes up to `1000`). |
| `MAX_EXPONENT` | `10` | Maximum exponent allowed for each prime base during the search. |
| `OUTPUT_FILENAME` | `"Minimal_Abundant.xlsx"` | Name of the generated Excel output file. |
| `SHEET_NAME` | `"Results"` | Name of the worksheet inside the Excel file. |

## Requirements

- Python 3.8+
- `pandas`
- `openpyxl`

Install the dependencies using:

```bash
pip install -r requirements.txt
```

## Usage

1. Adjust `NUM_BASES`, `MAX_PRIME`, `MAX_EXPONENT` and `OUTPUT_FILENAME`at the top of the Python file if desired.
2. Run the script:

```bash
python main.py
```

3. Open the generated `inimal_Abundant.xlsx` file to explore the results.

## Output Columns

The generated Excel sheet (`Results`) includes:
- **Abundant number**: The computed integer value (stored as text to preserve full precision).
- **Prime Bases**: Tuple of prime bases with positive exponents.
- **Exponent Vectors**: Corresponding exponent tuple.
- **Prime Factorization**: Human-readable factorization using Unicode superscripts.
- **Abundancy Ratio**: Decimal approximation of σ(*n*)/*n*.
- **Exact abundancy ratio**: Exact fraction representation of σ(*n*)/*n*.
- **Exact distance from 2**: Exact value of σ(*n*)/*n* − 2.
- **Sort helper columns**: Columns formatted for sorting by numeric value, prime bases, exponents, and distance from 2.


```bash
pip install -r requirements.txt
