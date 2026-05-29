#!/usr/bin/env python3
"""
TCID50 endpoint-titre calculator (Reed-Muench + Spearman-Karber).

Reference implementation that mirrors the lab's "MJ protocol" Excel sheet and
the companion TCID50_calculator.xlsx template, used both as a batch processor
for the M1/G1-style data workbooks and as the numeric oracle that validates the
template's cell formulas.

Each input row is one plate: the cell values are the number of infected wells
(out of `wells`) at each serial dilution, starting at the initial dilution and
going down in `factor`-fold steps.

Usage
-----
  python3 tcid50.py                      # run the built-in self-test
  python3 tcid50.py DATA.xlsx            # process a data workbook -> table + CSV
  python3 tcid50.py DATA.xlsx --wells 8 --volume 200 --init-dil 10 --factor 10
  python3 tcid50.py DATA.xlsx --csv out.csv
  python3 tcid50.py --selftest

Defaults: wells=8, volume=200 ul, init-dil=10 (1:10), factor=10 (10-fold steps).
"""
from __future__ import annotations

import argparse
import csv
import math
import os
import sys
from dataclasses import dataclass, field


# --------------------------------------------------------------------------- #
#  Core endpoint maths                                                        #
# --------------------------------------------------------------------------- #
@dataclass
class Result:
    """Per-plate titre result. Log titres are log10(TCID50 per ml)."""
    n_dilutions: int
    # Reed-Muench (cumulative, classic)
    rm_log_endpoint: float | None = None      # log10 of the 50% endpoint dilution (e.g. -7.41)
    rm_log_titre_ml: float | None = None      # log10(TCID50 / ml)
    rm_titre_ml: float | None = None          # TCID50 / ml
    rm_note: str = ""
    # Spearman-Karber
    sk_log_endpoint: float | None = None
    sk_log_titre_ml: float | None = None
    sk_titre_ml: float | None = None
    sk_se_log: float | None = None            # standard error of the log10 estimate
    sk_ci_low: float | None = None            # 95% CI on log10(TCID50/ml)
    sk_ci_high: float | None = None
    sk_note: str = ""
    # echo of the cumulative working (for transparency / debugging)
    cum_infected: list = field(default_factory=list)
    cum_uninfected: list = field(default_factory=list)
    ratio: list = field(default_factory=list)


def _log10(x: float) -> float:
    return math.log10(x)


def _interior_gap(counts) -> bool:
    """True if a tested dilution is followed by an untested (None) one that is itself
    followed by more tested dilutions — a malformed, non-contiguous series."""
    present = [k for k, c in enumerate(counts) if c is not None]
    return bool(present) and present[-1] - present[0] + 1 != len(present)


def reed_muench(counts, wells, init_dil=10.0, factor=10.0, volume_ul=200.0) -> Result:
    """Classic cumulative Reed & Muench (1938) endpoint with proportionate distance.

    `counts[k]` is the number of infected wells at dilution k (k=0 is the
    initial dilution). Trailing/interior dilutions that were not tested should
    be passed as None and are excluded; a tested dilution with 0 infected wells
    must be passed as 0.
    """
    logF = _log10(factor)
    per_ml = _log10(1000.0 / volume_ul)

    # keep only tested dilutions (contiguous from the start in real data)
    tested = [(k, c) for k, c in enumerate(counts) if c is not None]
    K = len(tested)
    res = Result(n_dilutions=K)
    if K == 0:
        res.rm_note = "no data"
        return res
    if _interior_gap(counts):
        res.rm_note = "interior blank — not computed"
        return res

    exps = [-_log10(init_dil) - k * logF for k, _ in tested]
    inf = [c for _, c in tested]
    uninf = [wells - c for c in inf]

    # cumulative infected: summed from the most dilute end upward
    cum_inf = [0] * K
    s = 0
    for i in range(K - 1, -1, -1):
        s += inf[i]
        cum_inf[i] = s
    # cumulative uninfected: summed from the least dilute end downward
    cum_uninf = [0] * K
    s = 0
    for i in range(K):
        s += uninf[i]
        cum_uninf[i] = s
    ratio = [
        (cum_inf[i] / (cum_inf[i] + cum_uninf[i]) if (cum_inf[i] + cum_uninf[i]) > 0 else None)
        for i in range(K)
    ]
    res.cum_infected, res.cum_uninfected, res.ratio = cum_inf, cum_uninf, ratio

    # 'a' = most dilute index whose cumulative ratio is still >= 50% (monotone)
    a = -1
    for i in range(K):
        if ratio[i] is not None and ratio[i] >= 0.5:
            a = i
    if a == -1:
        res.rm_note = "titre below first dilution (no well >=50%)"
        return res
    if a == K - 1:
        res.rm_note = "titre beyond last dilution (extend the series)"
        return res

    ra, rb = ratio[a], ratio[a + 1]
    pd = (ra - 0.5) / (ra - rb)
    res.rm_log_endpoint = exps[a] - pd * logF
    res.rm_log_titre_ml = -res.rm_log_endpoint + per_ml
    res.rm_titre_ml = 10.0 ** res.rm_log_titre_ml
    return res


def spearman_karber(counts, wells, init_dil=10.0, factor=10.0, volume_ul=200.0) -> Result:
    """Spearman-Karber endpoint with the Karber variance estimate.

    Assumes the series brackets 50% (≈100% positive at the top, 0% at the
    bottom); deviations are reported as notes since they bias the estimate.
    """
    logF = _log10(factor)
    per_ml = _log10(1000.0 / volume_ul)

    tested = [(k, c) for k, c in enumerate(counts) if c is not None]
    K = len(tested)
    res = Result(n_dilutions=K)
    if K == 0:
        res.sk_note = "no data"
        return res
    if _interior_gap(counts):
        res.sk_note = "interior blank — not computed"
        return res

    e_first = -_log10(init_dil)
    f = [c / wells for _, c in tested]
    bad_counts = any(c < 0 or c > wells for _, c in tested)
    sum_f = sum(f)
    res.sk_log_endpoint = e_first - logF * (sum_f - 0.5)
    res.sk_log_titre_ml = -res.sk_log_endpoint + per_ml
    res.sk_titre_ml = 10.0 ** res.sk_log_titre_ml

    if wells > 1:
        # Karber variance; clamp at 0 so out-of-range counts can't crash sqrt
        var = max(0.0, logF ** 2 * sum(fi * (1 - fi) for fi in f) / (wells - 1))
        res.sk_se_log = math.sqrt(var)
        # a CI is only meaningful when at least one dilution is partially infected;
        # if every well is 0% or 100% the binomial variance is 0 and the CI is undefined
        if res.sk_se_log > 0:
            res.sk_ci_low = res.sk_log_titre_ml - 1.96 * res.sk_se_log
            res.sk_ci_high = res.sk_log_titre_ml + 1.96 * res.sk_se_log

    notes = []
    if bad_counts:
        notes.append("count outside 0..wells")
    if f[0] < 1.0:
        notes.append("top <100% (SK biased)")
    if f[-1] > 0.0:
        notes.append("tail >0 (SK underestimates)")
    if wells > 1 and res.sk_se_log == 0 and not bad_counts:
        notes.append("CI undefined (no partial wells)")
    res.sk_note = "; ".join(notes)
    return res


def analyse(counts, wells=8, init_dil=10.0, factor=10.0, volume_ul=200.0) -> Result:
    """Combine Reed-Muench and Spearman-Karber into one Result."""
    rm = reed_muench(counts, wells, init_dil, factor, volume_ul)
    sk = spearman_karber(counts, wells, init_dil, factor, volume_ul)
    rm.sk_log_endpoint = sk.sk_log_endpoint
    rm.sk_log_titre_ml = sk.sk_log_titre_ml
    rm.sk_titre_ml = sk.sk_titre_ml
    rm.sk_se_log = sk.sk_se_log
    rm.sk_ci_low = sk.sk_ci_low
    rm.sk_ci_high = sk.sk_ci_high
    rm.sk_note = sk.sk_note
    return rm


# --------------------------------------------------------------------------- #
#  Reading the lab data workbooks (M1/G1 block layout)                        #
# --------------------------------------------------------------------------- #
@dataclass
class Plate:
    sheet: str
    group: str
    replicate: int
    counts: list  # infected-well counts, None for untested trailing dilutions


def _coerce_int(v):
    if v is None or v == "":
        return None
    try:
        return int(round(float(v)))
    except (TypeError, ValueError):
        return None


def _rows_from_xlsx(path, label_col=2, data_start_col=3):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        for r in range(1, ws.max_row + 1):
            label = ws.cell(r, label_col).value
            vals = [ws.cell(r, c).value for c in range(data_start_col, ws.max_column + 1)]
            yield ws.title, (str(label).strip() if isinstance(label, str) and label.strip() else None), vals


def _rows_from_xls(path, label_col=2, data_start_col=3):
    import xlrd
    wb = xlrd.open_workbook(path)
    for sh in wb.sheets():
        for r in range(sh.nrows):
            label = sh.cell_value(r, label_col - 1) if sh.ncols >= label_col else ""
            vals = [sh.cell_value(r, c) for c in range(data_start_col - 1, sh.ncols)]
            yield sh.name, (str(label).strip() if isinstance(label, str) and label.strip() else None), vals


def read_plates(path, label_col=2, data_start_col=3):
    """Yield Plate objects from an M1/G1-style workbook.

    A non-empty column-B string starts a new sample group; every row carrying
    numeric data is one plate, numbered within its group.
    """
    ext = os.path.splitext(path)[1].lower()
    rows = _rows_from_xls(path, label_col, data_start_col) if ext == ".xls" \
        else _rows_from_xlsx(path, label_col, data_start_col)

    plates = []
    cur_group, rep = None, 0
    for sheet, label, vals in rows:
        if label is not None:
            cur_group, rep = label, 0
        ints = [_coerce_int(v) for v in vals]
        if not any(i is not None for i in ints):
            continue  # not a data row
        last = max(i for i, v in enumerate(ints) if v is not None)
        counts = [ints[i] if ints[i] is not None else 0 for i in range(last + 1)]
        rep += 1
        plates.append(Plate(sheet, cur_group or "(unnamed)", rep, counts))
    return plates


# --------------------------------------------------------------------------- #
#  Output                                                                      #
# --------------------------------------------------------------------------- #
def _fmt(x, nd=2):
    return "" if x is None else f"{x:.{nd}f}"


def _profile(counts, wells):
    return " ".join(f"{c}/{wells}" for c in counts)


def print_table(plates, wells, init_dil, factor, volume_ul):
    hdr = ["Sheet", "Sample", "Rep", "RM logTitre/ml", "RM TCID50/ml",
           "SK logTitre/ml", "SK 95% CI", "Notes"]
    rows = []
    for p in plates:
        r = analyse(p.counts, wells, init_dil, factor, volume_ul)
        ci = f"{_fmt(r.sk_ci_low)}-{_fmt(r.sk_ci_high)}" if r.sk_ci_low is not None else ""
        note = "; ".join(n for n in (r.rm_note, r.sk_note) if n)
        rows.append([
            p.sheet, p.group, str(p.replicate),
            _fmt(r.rm_log_titre_ml, 2),
            (f"{r.rm_titre_ml:.3g}" if r.rm_titre_ml is not None else ""),
            _fmt(r.sk_log_titre_ml, 2),
            ci, note,
        ])
    widths = [max(len(hdr[i]), *(len(row[i]) for row in rows)) if rows else len(hdr[i])
              for i in range(len(hdr))]
    line = "  ".join(h.ljust(widths[i]) for i, h in enumerate(hdr))
    print(line)
    print("  ".join("-" * widths[i] for i in range(len(hdr))))
    for row in rows:
        print("  ".join(row[i].ljust(widths[i]) for i in range(len(hdr))))
    print(f"\n{len(plates)} plates | wells={wells}, initial dilution=1:{init_dil:g}, "
          f"factor={factor:g}-fold, volume={volume_ul:g} ul "
          f"(TCID50/ml = titre x {1000.0/volume_ul:g}).")


def write_csv(plates, wells, init_dil, factor, volume_ul, path):
    with open(path, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow([
            "sheet", "sample", "replicate", "n_dilutions", "infection_profile",
            "RM_log_endpoint", "RM_log10_TCID50_per_ml", "RM_TCID50_per_ml", "RM_note",
            "SK_log_endpoint", "SK_log10_TCID50_per_ml", "SK_TCID50_per_ml",
            "SK_SE_log", "SK_CI95_low", "SK_CI95_high", "SK_note",
        ])
        for p in plates:
            r = analyse(p.counts, wells, init_dil, factor, volume_ul)
            w.writerow([
                p.sheet, p.group, p.replicate, r.n_dilutions, _profile(p.counts, wells),
                _fmt(r.rm_log_endpoint, 4), _fmt(r.rm_log_titre_ml, 4),
                (f"{r.rm_titre_ml:.6g}" if r.rm_titre_ml is not None else ""), r.rm_note,
                _fmt(r.sk_log_endpoint, 4), _fmt(r.sk_log_titre_ml, 4),
                (f"{r.sk_titre_ml:.6g}" if r.sk_titre_ml is not None else ""),
                _fmt(r.sk_se_log, 4), _fmt(r.sk_ci_low, 4), _fmt(r.sk_ci_high, 4), r.sk_note,
            ])


# --------------------------------------------------------------------------- #
#  Self-test: reproduce the MJ-protocol worked example                        #
# --------------------------------------------------------------------------- #
def selftest():
    """The protocol example: 10 replicates, counts 10,10,10,6,2,0 at 10^-1..-6,
    200 ul. The sheet reports h=0.3182, logTCID50=-4.318, dilution 4.806e-5,
    titre/200ul 20806, /ml 104028; the 'internet' (raw-%) h=0.25 -> -4.25."""
    counts = [10, 10, 10, 6, 2, 0]
    rm = reed_muench(counts, wells=10, init_dil=10, factor=10, volume_ul=200)
    sk = spearman_karber(counts, wells=10, init_dil=10, factor=10, volume_ul=200)
    checks = [
        ("RM log endpoint", rm.rm_log_endpoint, -4.3181818, 1e-4),
        ("RM TCID50 dilution", 10 ** rm.rm_log_endpoint, 4.806381e-5, 1e-9),
        ("RM titre /200ul", 10 ** (-rm.rm_log_endpoint), 20805.675, 1.0),
        ("RM titre /ml", rm.rm_titre_ml, 104028.377, 5.0),
        ("SK log endpoint", sk.sk_log_endpoint, -4.30, 1e-9),
    ]
    print("Self-test against the MJ-protocol worked example")
    print(f"  input: counts={counts}, wells=10, 200 ul\n")
    ok = True
    for name, got, exp, tol in checks:
        good = abs(got - exp) <= tol
        ok &= good
        print(f"  [{'PASS' if good else 'FAIL'}] {name:22s} got={got:.6g}  expected~={exp:.6g}")
    print(f"\n  cumulative ratio: {[round(x,4) if x is not None else None for x in rm.ratio]}")
    print(f"  Reed-Muench h (proportionate distance) reproduces 0.3182; "
          f"Spearman-Karber agrees within 0.02 log.")
    print("\nSELF-TEST", "PASSED" if ok else "FAILED")
    return 0 if ok else 1


# --------------------------------------------------------------------------- #
def main(argv=None):
    ap = argparse.ArgumentParser(description="TCID50 via Reed-Muench + Spearman-Karber.")
    ap.add_argument("workbook", nargs="?", help="Excel data file (.xlsx/.xls) in M1/G1 layout")
    ap.add_argument("--wells", type=int, default=8, help="wells per dilution (default 8)")
    ap.add_argument("--volume", type=float, default=200.0, help="inoculation volume per well in ul (default 200)")
    ap.add_argument("--init-dil", type=float, default=10.0, help="initial dilution fold, e.g. 10 for 1:10 (default 10)")
    ap.add_argument("--factor", type=float, default=10.0, help="serial dilution factor (default 10)")
    ap.add_argument("--csv", help="CSV output path (default: alongside the workbook)")
    ap.add_argument("--selftest", action="store_true", help="run the protocol self-test and exit")
    args = ap.parse_args(argv)

    if args.selftest or not args.workbook:
        return selftest()

    plates = read_plates(args.workbook)
    if not plates:
        print("No plate rows found.", file=sys.stderr)
        return 1
    print_table(plates, args.wells, args.init_dil, args.factor, args.volume)
    csv_path = args.csv or os.path.splitext(args.workbook)[0] + "_TCID50.csv"
    write_csv(plates, args.wells, args.init_dil, args.factor, args.volume, csv_path)
    print(f"\nWrote {csv_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
