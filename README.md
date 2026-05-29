# TCID50 Calculator

Endpoint virus-titre calculation by the **Reed–Muench** and **Spearman–Kärber**
methods — as a self-contained **Excel template** (set parameters, paste a row of
infected-well counts, read the titre) plus a **Python reference / batch tool**.

Built to replace a fragile lab spreadsheet for ZIKV TCID50 QC, but it works for
any 50%-endpoint titration scored as "infected wells per dilution".

## Contents

| File | What it is |
|------|------------|
| `TCID50_calculator.xlsx` | The template you actually use — editable parameters, paste one plate per row, Reed–Muench + Spearman–Kärber results computed by live cell formulas. |
| `tcid50.py` | Python reference implementation + a batch processor for data workbooks, with a built-in self-test. |
| `build_template.py` | Generates `TCID50_calculator.xlsx` (the cell formulas mirror `tcid50.py`). |
| `verify_template.py` | Recalculates the workbook with the [`formulas`](https://pypi.org/project/formulas/) engine and checks every result cell against the Python reference. |

## Quick start — Excel

1. Open `TCID50_calculator.xlsx`.
2. Edit the four **yellow** parameter cells: initial dilution (`1:x`, e.g. 10),
   dilution factor (fold per step, e.g. 10), volume per well (µl), wells per
   dilution (e.g. 8).
3. For each plate, type a name in column **A** and paste the **number of infected
   wells at each dilution** into the blue cells (left = initial dilution, then more
   dilute). Leave trailing cells blank for dilutions you did not test; a tested
   dilution with zero infected wells must be entered as `0`.
4. Read the results to the right: Reed–Muench (log endpoint, log₁₀ TCID50/ml,
   TCID50/ml) and Spearman–Kärber (same + ±SE and 95 % CI), plus `note` and
   `input check` columns. See the **Readme** sheet inside the workbook for the
   method and reporting conventions.

## Quick start — Python

```bash
pip install -r requirements.txt

python3 tcid50.py --selftest                 # reproduce a known worked example
python3 tcid50.py DATA.xlsx                   # batch-process a workbook -> table + CSV
python3 tcid50.py DATA.xlsx --wells 8 --volume 200 --init-dil 10 --factor 10
```

The batch reader expects a sample label in column B and infected-well counts from
column C onward (one plate per row); adjust to your layout as needed.

## Methods

**Reed–Muench (1938), cumulative.** Infected wells are summed from the most-dilute
end upward and uninfected wells from the least-dilute end downward; the cumulative
ratio gives a % at each dilution. The proportionate distance
`h = (%above − 50) / (%above − %below)` interpolates the endpoint:

```
log10(endpoint dilution) = log10(dilution above 50%) − h · log10(factor)
TCID50/ml                = 10^(−log10 endpoint) · 1000/volume
```

**Spearman–Kärber.** `m = e_first − log10(factor)·(Σ pᵢ − ½)` with the Kärber
variance `Var(m) = log10(factor)² · Σ pᵢ(1−pᵢ)/(n−1)`, giving a standard error and
95 % confidence interval. It agrees with Reed–Muench to ~0.1 log when the series
fully brackets 0–100 %.

Plates whose dilution series does not bracket the 50 % endpoint are flagged
(`titre > last dilution`, `tail>0 (SK underestimates)`, `CI undefined`) rather than
returning a misleading number, and an `input check` column catches counts that
exceed the well total, negatives, non-integers, and interior blanks.

## Verification

- `tcid50.py --selftest` reproduces a published worked example exactly
  (Reed–Muench `h = 0.318`, `log TCID50 = −4.318`, `1.04×10⁵` TCID50/ml).
- `verify_template.py` recalculates the generated workbook with an independent
  formula engine and confirms it matches the Python reference on every result cell,
  across real data plus edge cases (all-positive, below-50 %, single dilution,
  non-monotone counts, interior blanks).

## License

MIT — see [LICENSE](LICENSE).
