#!/usr/bin/env python3
"""End-to-end check: recalc the template's cell formulas with the `formulas`
engine and compare to the tcid50.py reference, over the real plates + edge cases."""
import math
import os
import sys
import warnings

warnings.filterwarnings("ignore")

import build_template as bt
import tcid50 as ref

REALFILE = ("/Users/rgross/Library/Containers/com.apple.mail/Data/Library/"
            "Mail Downloads/FD929A0C-8C4A-40D8-9185-885F99D15DBA/ZIKV TCID50 Rü.xlsx")

# edge cases (label, counts) — wells=8
EDGE = [
    ("edge_clean", [8, 8, 8, 7, 4, 1, 0]),
    ("edge_all_pos", [8, 8, 8, 8, 8, 8, 8, 8]),     # beyond last dilution
    ("edge_below50_first", [3, 1, 0]),               # below first dilution
    ("edge_one_dil", [4]),                           # single dilution
    ("edge_sharp", [8, 8, 8, 8, 0, 0]),              # sharp drop at endpoint
    ("edge_nonmono", [8, 7, 8, 5, 2, 0]),            # non-monotone raw counts
]


def get_plates():
    plates = [(f"{p.group}.{p.replicate}", p.counts) for p in ref.read_plates(REALFILE)]
    return plates + EDGE


def unwrap(v):
    if hasattr(v, "value"):
        v = v.value
    try:
        import numpy as np
        if isinstance(v, np.ndarray):
            v = v.ravel()[0]
    except Exception:
        pass
    if isinstance(v, (bytes,)):
        v = v.decode()
    return v


def main():
    import formulas
    plates = get_plates()
    n = len(plates)
    vpath = "/Users/rgross/Desktop/TCID50/_verify.xlsx"
    bt.build(vpath, fill_plates=plates, data_last=bt.R_DATA1 + n - 1)
    print(f"built verification copy with {n} plates -> recalculating with `formulas` ...")

    xl = formulas.ExcelModel().loads(vpath).finish()
    sol = xl.calculate()

    fname = os.path.basename(vpath)
    sheet = bt.SHEET.upper()

    def cell(addr):
        key = f"'[{fname}]{sheet}'!{addr}"
        return unwrap(sol[key])

    def numify(v):
        try:
            f = float(v)
            return None if math.isnan(f) else f
        except (TypeError, ValueError):
            return None  # blank / text ""

    cols = {  # template column -> (reference attr, label)
        "O": ("rm_log_endpoint", "RM log endpoint"),
        "P": ("rm_log_titre_ml", "RM log10/ml"),
        "Q": ("rm_titre_ml", "RM TCID50/ml"),
        "R": ("sk_log_endpoint", "SK log endpoint"),
        "S": ("sk_log_titre_ml", "SK log10/ml"),
        "T": ("sk_titre_ml", "SK TCID50/ml"),
        "U": ("sk_se_log", "SK SE"),
        "V": ("sk_ci_low", "SK CI low"),
        "W": ("sk_ci_high", "SK CI high"),
    }

    fails, checks = [], 0
    for i, (label, counts) in enumerate(plates):
        r = bt.R_DATA1 + i
        res = ref.analyse(counts, wells=8, init_dil=10, factor=10, volume_ul=200)
        for colL, (attr, name) in cols.items():
            xl_val = numify(cell(f"{colL}{r}"))
            py_val = getattr(res, attr)
            checks += 1
            if py_val is None:
                if xl_val is not None:
                    fails.append((label, name, xl_val, py_val))
            else:
                tol = max(1e-6, 1e-7 * abs(py_val))
                if xl_val is None or abs(xl_val - py_val) > tol:
                    fails.append((label, name, xl_val, py_val))

    print(f"compared {checks} result cells across {n} plates")
    if fails:
        print(f"\n*** {len(fails)} MISMATCHES ***")
        for label, name, xl_val, py_val in fails[:40]:
            print(f"  {label:18s} {name:16s} excel={xl_val!r:>14}  python={py_val!r}")
        return 1
    print("\nALL TEMPLATE FORMULAS MATCH THE REFERENCE  ✓")
    return 0


if __name__ == "__main__":
    sys.exit(main())
