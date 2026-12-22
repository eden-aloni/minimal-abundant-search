import time
from fractions import Fraction
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

# ==========================================
# Configuration (Adjust parameters here)
# ==========================================
NUM_BASES = 5          # Number of distinct odd prime bases in each set
MAX_PRIME = 1000        # Upper limit for odd prime bases (inclusive)
MAX_EXPONENT = 10       # Maximum exponent allowed for each prime base
OUTPUT_FILENAME = "Minimal_Abundant.xlsx"
SHEET_NAME = "Results"


def generate_odd_primes(limit):
    """Return a list of all odd prime numbers up to `limit` (inclusive)."""
    if limit < 3:
        return []
    sieve = [True] * (limit + 1)
    sieve[0] = sieve[1] = False
    for num in range(2, int(limit**0.5) + 1):
        if sieve[num]:
            for multiple in range(num * num, limit + 1, num):
                sieve[multiple] = False
    return [p for p in range(3, limit + 1) if sieve[p]]


# ==========================================
# Abundancy Ratio Calculations
# ==========================================
def sigma_ratio(p, a):
    """Compute exact σ(p^a) / p^a as a Fraction."""
    return Fraction(p**(a + 1) - 1, (p**a) * (p - 1))


def total_ratio(primes_list, exps):
    """Compute the exact total abundancy ratio σ(n) / n for given primes and exponents."""
    r = Fraction(1, 1)
    for p, a in zip(primes_list, exps):
        r *= sigma_ratio(p, a)
    return r


def is_abundant(primes_list, exps):
    """Check whether the number represented by (primes_list, exps) is abundant (> 2)."""
    return total_ratio(primes_list, exps) > Fraction(2, 1)


def is_minimal(primes_list, exps):
    """Check whether an abundant number is minimal (reducing any exponent > 1 loses abundancy)."""
    if not is_abundant(primes_list, exps):
        return False

    for i in range(len(exps)):
        if exps[i] > 1:
            new_exps = exps.copy()
            new_exps[i] -= 1
            if is_abundant(primes_list, new_exps):
                return False
    return True


# ==========================================
# Pruning Bounds & Heuristic Ordering
# ==========================================
def theoretical_max(prime_list):
    """Compute the theoretical upper bound of the abundancy ratio as all exponents -> infinity."""
    r = 1.0
    for p in prime_list:
        r *= p / (p - 1)
    return r


def max_possible(current_ratio, remaining_primes):
    """Compute the upper bound ratio achievable using the remaining primes."""
    r = current_ratio
    for p in remaining_primes:
        r *= p / (p - 1)
    return r


def weakness(p, current_ratio):
    """Heuristic score measuring the maximum potential gain from prime `p`."""
    return current_ratio * (p / (p - 1)) - current_ratio


def pad_exponents(exps, length):
    """Pad an exponent list with trailing zeros to match the base set length."""
    return tuple(list(exps) + [0] * (length - len(exps)))


# ==========================================
# Recursive Backtracking Search
# ==========================================
def search(primes_list, exps, current_ratio, max_exp=MAX_EXPONENT, results=None):
    """Recursively search for minimal abundant exponent vectors for a fixed set of primes."""
    if results is None:
        results = []

    if current_ratio > 2:
        if is_minimal(primes_list, exps):
            results.append(pad_exponents(exps, len(primes_list)))
        return results

    if len(exps) == len(primes_list):
        return results

    remaining = primes_list[len(exps):]
    remaining_sorted = sorted(
        remaining,
        key=lambda p: weakness(p, current_ratio),
        reverse=True
    )

    p = remaining_sorted[0]

    for a in range(1, max_exp + 1):
        new_exps = exps + [a]
        new_ratio = current_ratio * sigma_ratio(p, a)

        future = max_possible(new_ratio, primes_list[len(new_exps):])
        if future <= 2:
            continue

        search(primes_list, new_exps, new_ratio, max_exp, results)

    return results


# ==========================================
# Prime Base Set Generation with Pruning
# ==========================================
def generate_prime_sets(primes, r, start_index=0, current=None, results=None):
    """Generate all combinations of `r` primes whose theoretical maximum ratio exceeds 2."""
    if current is None:
        current = []
    if results is None:
        results = []

    if len(current) == r:
        if theoretical_max(current) > 2:
            results.append(tuple(current))
        return results

    remaining_slots = r - len(current)

    for i in range(start_index, len(primes)):
        p = primes[i]
        new_current = current + [p]
        needed = remaining_slots - 1

        if i + needed >= len(primes):
            break

        # Take the smallest possible remaining primes to evaluate the upper bound
        future_smallest = primes[i + 1: i + 1 + needed]
        test_list = new_current + future_smallest

        # Pruning: any larger prime will only decrease the maximum possible ratio
        if theoretical_max(test_list) <= 2:
            break

        generate_prime_sets(primes, r, i + 1, new_current, results)

    return results


# ==========================================
# Formatting Helpers
# ==========================================
SUPERSCRIPT = str.maketrans("0123456789-", "⁰¹²³⁴⁵⁶⁷⁸⁹⁻")


def compute_number(primes, exps):
    """Compute the integer value from its prime bases and exponents."""
    n = 1
    for p, a in zip(primes, exps):
        n *= p ** a
    return n


def factorization_string(primes, exps):
    """Format the prime factorization using Unicode superscripts (skipping exponent 0)."""
    terms = []
    for p, a in zip(primes, exps):
        if a == 0:
            continue
        terms.append(f"{p}{str(a).translate(SUPERSCRIPT)}")
    return " × ".join(terms)


def create_sort_key(values, width=4):
    """Create a zero-padded string key to enable proper lexicographical sorting in Excel."""
    return "'" + "".join(f"{v:0{width}d}" for v in values)


# ==========================================
# Main Execution & Excel Export
# ==========================================
def run():
    start_time = time.time()
    primes = generate_odd_primes(MAX_PRIME)
    sort_width = max(4, len(str(MAX_PRIME)))

    rows = []
    seen = set()

    prime_sets = generate_prime_sets(primes, r=NUM_BASES)

    for prime_tuple in prime_sets:
        results = search(list(prime_tuple), [], 1.0, max_exp=MAX_EXPONENT)

        for exps in results:
            # Remove primes with exponent 0
            filtered = [(p, a) for p, a in zip(prime_tuple, exps) if a > 0]
            filtered_primes = [p for p, a in filtered]
            filtered_exps = [a for p, a in filtered]

            ratio_exact = total_ratio(filtered_primes, filtered_exps)
            number = compute_number(filtered_primes, filtered_exps)

            if number in seen:
                continue
            seen.add(number)

            rows.append({
                "Abundant number": str(number),
                "Prime Bases": f"({', '.join(map(str, filtered_primes))})",
                "Exponent Vectors": f"({', '.join(map(str, filtered_exps))})",
                "Prime Factorization": factorization_string(filtered_primes, filtered_exps),
                "Abundancy Ratio": float(ratio_exact),
                "Exact abundancy ratio": str(ratio_exact),
                "Exact distance from 2": str(ratio_exact - 2),
                # Helper columns for Excel sorting
                "Sort by number": number,
                "Sort by primes": create_sort_key(filtered_primes, width=sort_width),
                "Sort by exponents": create_sort_key(filtered_exps, width=sort_width),
                "Sort by distance from 2": float(ratio_exact - 2),
            })

    # Export to formatted Excel workbook
    df = pd.DataFrame(rows)

    with pd.ExcelWriter(OUTPUT_FILENAME, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=SHEET_NAME)
        ws = writer.sheets[SHEET_NAME]

        # Center-align all cells
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(horizontal="center")

        # Style header row
        header_fill = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
        header_font = Font(color="FFFFFF", bold=True)

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"

        column_widths = {
            "A": 22,  # Abundant number
            "B": 14,  # Prime Bases
            "C": 14,  # Exponent Vectors
            "D": 22,  # Prime Factorization
            "E": 20,  # Abundancy Ratio
            "F": 25,  # Exact abundancy ratio
            "G": 25,  # Exact distance from 2
            "H": 18,  # Sort by number
            "I": 18,  # Sort by primes
            "J": 21,  # Sort by exponents
            "K": 30,  # Sort by distance from 2
        }
        for col_letter, width in column_widths.items():
            ws.column_dimensions[col_letter].width = width

        # Alternating row shading
        zebra_fill = PatternFill(fill_type="solid", start_color="F2F2F2", end_color="F2F2F2")
        for row_idx in range(2, ws.max_row + 1):
            if row_idx % 2 == 0:
                for cell in ws[row_idx]:
                    cell.fill = zebra_fill

    end_time = time.time()
    print(f"Excel file created: {OUTPUT_FILENAME}")
    print(f"Runtime: {end_time - start_time:.2f} seconds")


if __name__ == "__main__":
    run()
