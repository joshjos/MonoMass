import re
import pandas as pd

MAXSHIFT = 50
C13_SHIFT = 1.0033548378

# =========================================================
# MONOISOTOPIC MASSES
# =========================================================

MONO_MASSES = {
    "H": 1.00782503223,
    "C": 12.00000000000,
    "N": 14.00307400443,
    "O": 15.99491461957,
    "P": 30.97376199842,
    "S": 31.97207117440,
    "F": 18.99840316273,
    "CL": 34.968852682,
    "BR": 78.918337600,
    "I": 126.904471900,
    "NA": 22.989769282,
    "MG": 23.985041697,
    "K": 38.963706486,
    "CA": 39.962590863,
}

# =========================================================
# AVERAGE ATOMIC MASSES
# =========================================================

AVERAGE_MASSES = {
    "H": 1.00794,
    "C": 12.0107,
    "N": 14.0067,
    "O": 15.9994,
    "P": 30.973761998,
    "S": 32.065,
    "F": 18.998403163,
    "CL": 35.453,
    "BR": 79.904,
    "I": 126.90447,
    "NA": 22.98976928,
    "MG": 24.305,
    "K": 39.0983,
    "CA": 40.078,
}

# =========================================================
# ISOTOPE ABUNDANCES
# =========================================================

ISOTOPES = {
    "H": {0: 0.999885, 1: 0.000115},
    "C": {0: 0.9893, 1: 0.0107},
    "N": {0: 0.99632, 1: 0.00368},
    "O": {0: 0.99757, 1: 0.00038, 2: 0.00205},
    "P": {0: 1.0},
    "F": {0: 1.0},
    "I": {0: 1.0},
    "S": {0: 0.9499, 1: 0.0075, 2: 0.0425, 4: 0.0001},
    "CL": {0: 0.7578, 2: 0.2422},
    "BR": {0: 0.5069, 2: 0.4931},
    "NA": {0: 1.0},
    "MG": {0: 0.7899, 1: 0.1000, 2: 0.1101},
    "K": {0: 0.932581, 1: 0.000117, 2: 0.067302},
    "CA": {
        0: 0.96941,
        2: 0.00647,
        3: 0.00135,
        4: 0.02086,
        6: 0.00004,
        8: 0.00187,
    },
}

# =========================================================
# FORMULA PARSER
# =========================================================

FORMULA_PATTERN = re.compile(r"([A-Z][a-z]?)(\d*)")


def parse_formula(formula):
    """
    Converts:
    C84H119ClFN17O20S2

    into:
    {'C':84,'H':119,'CL':1,'F':1,'N':17,'O':20,'S':2}
    """

    composition = {}

    matches = FORMULA_PATTERN.findall(formula)

    if not matches:
        raise ValueError(f"Invalid formula: {formula}")

    for element, count in matches:

        element = element.upper()
        count = int(count) if count else 1

        if element not in MONO_MASSES:
            raise ValueError(f"Unknown element: {element}")

        composition[element] = composition.get(element, 0) + count

    return composition


# =========================================================
# MONOISOTOPIC MASS
# =========================================================

def mono_mass(formula):

    composition = parse_formula(formula)

    return sum(
        MONO_MASSES[element] * count
        for element, count in composition.items()
    )


# =========================================================
# MOLECULAR WEIGHT
# =========================================================

def molecular_weight(formula):

    composition = parse_formula(formula)

    return sum(
        AVERAGE_MASSES[element] * count
        for element, count in composition.items()
    )


# =========================================================
# RELATIVE ABUNDANCE
# =========================================================

def formula_relative_abundance(formula, peak_shift):

    composition = parse_formula(formula)

    distribution = [0.0] * (MAXSHIFT + 1)
    distribution[0] = 1.0

    for element, count in composition.items():

        isotope_pattern = ISOTOPES[element]

        for _ in range(count):

            new_distribution = [0.0] * (MAXSHIFT + 1)

            for current_shift in range(MAXSHIFT + 1):

                if distribution[current_shift] == 0:
                    continue

                for iso_shift, abundance in isotope_pattern.items():

                    new_shift = current_shift + iso_shift

                    if new_shift <= MAXSHIFT:

                        new_distribution[new_shift] += (
                            distribution[current_shift]
                            * abundance
                        )

            distribution = new_distribution

    max_peak = max(distribution)

    if max_peak == 0:
        return 0.0

    return (
        distribution[peak_shift] /
        max_peak *
        100.0
    )


# =========================================================
# MOST ABUNDANT MASS
# =========================================================

def most_abundant_mass(formula):

    mono = mono_mass(formula)

    best_shift = 0
    best_abundance = -1.0

    for shift in range(MAXSHIFT + 1):

        abundance = formula_relative_abundance(
            formula,
            shift
        )

        if abundance > best_abundance:

            best_abundance = abundance
            best_shift = shift

    return mono + (best_shift * C13_SHIFT)


# =========================================================
# MASS CALCULATOR
# =========================================================

def MassCalculator(formula, mode="MOST"):

    mode = str(mode).upper().strip()

    if mode in ("MONO", "MONOISOTOPIC"):
        return mono_mass(formula)

    elif mode in (
        "MOLO",
        "MW",
        "MOLWEIGHT",
        "MOLECULARWEIGHT"
    ):
        return molecular_weight(formula)

    elif mode in (
        "MOST",
        "ABUNDANT",
        "BASEPEAK"
    ):
        return most_abundant_mass(formula)

    else:
        raise ValueError(f"Unknown mode: {mode}")


# =========================================================
# CSV PROCESSOR
# =========================================================

def process_csv(
        input_csv,
        output_csv,
        formula_column="Formula"):

    df = pd.read_csv(input_csv)

    if formula_column not in df.columns:
        raise ValueError(
            f"Column '{formula_column}' not found in CSV"
        )

    mono_values = []
    molo_values = []
    most_values = []

    for formula in df[formula_column]:

        try:

            formula = str(formula).strip()

            mono_values.append(
                MassCalculator(formula, "MONO")
            )

            molo_values.append(
                MassCalculator(formula, "MOLO")
            )

            most_values.append(
                MassCalculator(formula, "MOST")
            )

        except Exception as e:

            print(f"Failed: {formula} : {e}")

            mono_values.append(None)
            molo_values.append(None)
            most_values.append(None)

    df["MonoMass"] = mono_values
    df["MolecularWeight"] = molo_values
    df["MostAbundantMass"] = most_values

    df.to_csv(output_csv, index=False)

    print(f"\nProcessed {len(df)} formulas")
    print(f"Saved to: {output_csv}")


# =========================================================
# MAIN
# =========================================================

if __name__ == "__main__":

    INPUT_CSV = "formulas.csv"
    OUTPUT_CSV = "results.csv"

    process_csv(
        INPUT_CSV,
        OUTPUT_CSV,
        formula_column="Formula"
    )
