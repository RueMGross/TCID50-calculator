#!/usr/bin/env python3
"""
Generate TCID50_calculator.xlsx — a self-contained Excel template that computes
TCID50 endpoint titres (Reed-Muench + Spearman-Karber) from pasted rows of
infected-well counts, with editable parameters.

The cell formulas mirror tcid50.py exactly; build_verification_copy() fills the
template with data so the formulas can be recalculated and checked against the
Python reference.
"""
from __future__ import annotations

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

SHEET = "TCID50"

# ----- column layout (1-based) --------------------------------------------- #
C_SAMPLE = 1                         # A
C_DIL1, C_DILN = 2, 13               # B..M : 12 dilution columns
NDIL = C_DILN - C_DIL1 + 1
# results
C_NTEST = 14                         # N
C_RM_END = 15                        # O  Reed-Muench log10 endpoint
C_RM_LOGML = 16                      # P  Reed-Muench log10(TCID50/ml)
C_RM_ML = 17                         # Q  Reed-Muench TCID50/ml
C_SK_END = 18                        # R  Spearman-Karber log10 endpoint
C_SK_LOGML = 19                      # S  Spearman-Karber log10(TCID50/ml)
C_SK_ML = 20                         # T  Spearman-Karber TCID50/ml
C_SK_SE = 21                         # U  SK standard error (log10)
C_SK_LO = 22                         # V  SK 95% CI low
C_SK_HI = 23                         # W  SK 95% CI high
C_RM_NOTE = 24                       # X
C_SK_NOTE = 25                       # Y
C_CHECK = 26                         # Z  input-validity check (catches pasted bad data)
# helpers (hidden / grouped)
C_A = 27                             # AA  aboveCount
C_CUMINF1 = 28                       # AB..AM
C_CUMUNINF1 = 40                     # AN..AY
C_RATIO1 = 52                        # AZ..BK
C_HELP_LAST = C_RATIO1 + NDIL - 1

# ----- rows ----------------------------------------------------------------- #
R_KIDX = 10                          # hidden k-index row
R_EXP = 11                           # log10 dilution exponents
R_HDR = 12                           # header row (dilution labels + result titles)
R_DATA1 = 13
R_DATAN = 112                        # 100 data rows

# parameter cells
P_INITDIL, P_FACTOR, P_VOL, P_WELLS = "B4", "B5", "B6", "B7"

# ----- styles --------------------------------------------------------------- #
F_TITLE = Font(bold=True, size=14, color="1F3864")
F_SUB = Font(italic=True, size=10, color="555555")
F_HDR = Font(bold=True, color="FFFFFF", size=10)
F_PHDR = Font(bold=True, color="1F3864")
F_BOLD = Font(bold=True)
F_SMALL = Font(size=9, color="888888")
FILL_PARAM = PatternFill("solid", fgColor="FFF2CC")     # yellow inputs
FILL_PASTE = PatternFill("solid", fgColor="DEEBF7")      # blue paste area
FILL_HDR = PatternFill("solid", fgColor="2E5496")        # dark blue header
FILL_RM = PatternFill("solid", fgColor="E2EFDA")         # green RM results
FILL_SK = PatternFill("solid", fgColor="FCE4D6")         # orange SK results
FILL_BANNER = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def col(n):
    return get_column_letter(n)


def build(path, fill_plates=None, data_last=R_DATAN):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET

    # defined names ---------------------------------------------------------- #
    for name, ref in [("InitDil", P_INITDIL), ("Factor", P_FACTOR),
                      ("Vol", P_VOL), ("Wells", P_WELLS)]:
        wb.defined_names.add(DefinedName(name, attr_text=f"{SHEET}!${ref[0]}${ref[1:]}"))

    # title & parameters ----------------------------------------------------- #
    ws["A1"] = "TCID50 calculator  —  Reed-Muench & Spearman-Karber"
    ws["A1"].font = F_TITLE
    ws["A2"] = ("Paste one plate per row: the number of infected wells at each dilution, "
                "starting at the initial dilution and going down in factor-fold steps. "
                "Results appear automatically to the right.")
    ws["A2"].font = F_SUB

    ws["A3"] = "PARAMETERS  (edit the yellow cells)"
    ws["A3"].font = F_PHDR
    params = [("Initial dilution  (1:x)", 10, "0"),
              ("Dilution factor  (fold per step)", 10, "0"),
              ("Volume per well  (µl)", 200, "0"),
              ("Wells per dilution", 8, "0")]
    for i, (label, val, fmt) in enumerate(params):
        r = 4 + i
        ws.cell(r, 1, label).font = F_BOLD
        c = ws.cell(r, 2, val)
        c.fill, c.border, c.number_format = FILL_PARAM, BORDER, fmt
        c.alignment = CENTER
    ws["C4"] = "→ TCID50/ml = titre × 1000/volume"
    ws["C4"].font = F_SMALL
    ws["C6"] = '=CONCATENATE("(here ×",TEXT(1000/Vol,"0.###"),")")'
    ws["C6"].font = F_SMALL

    # banners --------------------------------------------------------------- #
    ws.merge_cells(start_row=9, start_column=C_DIL1, end_row=9, end_column=C_DILN)
    b = ws.cell(9, C_DIL1, "↓  paste infected-well counts (0…Wells)  ↓")
    b.font = F_PHDR; b.alignment = CENTER; b.fill = FILL_BANNER
    ws.merge_cells(start_row=9, start_column=C_NTEST, end_row=9, end_column=C_SK_NOTE)
    b = ws.cell(9, C_NTEST, "results — computed automatically")
    b.font = F_PHDR; b.alignment = CENTER; b.fill = FILL_BANNER

    # k-index (hidden) ------------------------------------------------------- #
    for k in range(NDIL):
        ws.cell(R_KIDX, C_DIL1 + k, k + 1)
        ws.cell(R_KIDX, C_CUMINF1 + k, k + 1)
        ws.cell(R_KIDX, C_CUMUNINF1 + k, k + 1)
        ws.cell(R_KIDX, C_RATIO1 + k, k + 1)
    ws.row_dimensions[R_KIDX].hidden = True

    # exponent row ----------------------------------------------------------- #
    ws.cell(R_EXP, 1, "log10 dilution →").font = F_SMALL
    for k in range(NDIL):
        L = col(C_DIL1 + k)
        c = ws.cell(R_EXP, C_DIL1 + k, f"=-LOG10(InitDil)-({L}{R_KIDX}-1)*LOG10(Factor)")
        c.number_format = "0.0"; c.font = F_SMALL; c.alignment = CENTER

    # header row ------------------------------------------------------------- #
    ws.cell(R_HDR, C_SAMPLE, "Sample / Plate")
    for k in range(NDIL):
        L = col(C_DIL1 + k)
        ws.cell(R_HDR, C_DIL1 + k, f'="1:"&TEXT(InitDil*Factor^({L}{R_KIDX}-1),"0")')
    res_titles = {
        C_NTEST: "n tested",
        C_RM_END: "RM log endpoint", C_RM_LOGML: "RM log10(TCID50/ml)", C_RM_ML: "RM TCID50/ml",
        C_SK_END: "SK log endpoint", C_SK_LOGML: "SK log10(TCID50/ml)", C_SK_ML: "SK TCID50/ml",
        C_SK_SE: "SK ±SE (log10)", C_SK_LO: "SK 95% CI low", C_SK_HI: "SK 95% CI high",
        C_RM_NOTE: "Reed-Muench note", C_SK_NOTE: "Spearman-Karber note",
        C_CHECK: "input check",
    }
    for c, t in res_titles.items():
        ws.cell(R_HDR, c, t)
    for c in range(1, C_CHECK + 1):
        cell = ws.cell(R_HDR, c)
        cell.font, cell.fill, cell.alignment, cell.border = F_HDR, FILL_HDR, CENTER, BORDER
    # helper headers
    ws.cell(R_HDR, C_A, "a")
    for k in range(NDIL):
        ws.cell(R_HDR, C_CUMINF1 + k, f"cumInf{k+1}")
        ws.cell(R_HDR, C_CUMUNINF1 + k, f"cumUninf{k+1}")
        ws.cell(R_HDR, C_RATIO1 + k, f"ratio{k+1}")

    # data rows -------------------------------------------------------------- #
    def C(n):  # column letter
        return col(n)

    dil_rng = f"$B{{r}}:$M{{r}}"
    for r in range(R_DATA1, data_last + 1):
        D = f"$B{r}:$M{r}"                      # data range this row
        CI = f"$AB{r}:$AM{r}"                   # cumInf block
        CU = f"$AN{r}:$AY{r}"                   # cumUninf block
        RAT = f"$AZ{r}:$BK{r}"                  # ratio block
        KIDX = f"$B${R_KIDX}:$M${R_KIDX}"
        EXP = f"$B${R_EXP}:$M${R_EXP}"
        a = f"$AA{r}"
        # malformed (interior blank): rightmost tested position exceeds the count tested
        gap = f"SUMPRODUCT(MAX(ISNUMBER({D})*{KIDX}))>N{r}"

        # sample + paste cells styling
        sc = ws.cell(r, C_SAMPLE); sc.border = BORDER
        for k in range(NDIL):
            c = ws.cell(r, C_DIL1 + k); c.fill, c.border, c.alignment = FILL_PASTE, BORDER, CENTER

        # helper: cumInf / cumUninf / ratio
        for k in range(NDIL):
            kc_inf, kc_un, kc_rat = col(C_CUMINF1 + k), col(C_CUMUNINF1 + k), col(C_RATIO1 + k)
            ws.cell(r, C_CUMINF1 + k,
                    f"=SUMPRODUCT(({KIDX}>={kc_inf}${R_KIDX})*({D}))")
            ws.cell(r, C_CUMUNINF1 + k,
                    f"=SUMPRODUCT(({KIDX}<={kc_un}${R_KIDX})*ISNUMBER({D})*(Wells-{D}))")
            ws.cell(r, C_RATIO1 + k,
                    f"=IF(OR(NOT(ISNUMBER(INDEX({D},{kc_rat}${R_KIDX}))),"
                    f"(INDEX({CI},{kc_rat}${R_KIDX})+INDEX({CU},{kc_rat}${R_KIDX}))=0),\"\","
                    f"INDEX({CI},{kc_rat}${R_KIDX})/(INDEX({CI},{kc_rat}${R_KIDX})+INDEX({CU},{kc_rat}${R_KIDX})))")

        # a = count of cumulative ratios >= 50% (monotone -> index of last >=50%)
        ws.cell(r, C_A, f"=SUMPRODUCT(ISNUMBER({RAT})*(({RAT})>=0.5))")

        nt = f"N{r}"
        ws.cell(r, C_NTEST, f"=COUNT({D})")

        # Reed-Muench
        ws.cell(r, C_RM_END,
                f"=IFERROR(IF(OR({nt}=0,{gap}),\"\",IF({a}=0,\"\",IF({a}>={nt},\"\","
                f"INDEX({EXP},{a})-((INDEX({RAT},{a})-0.5)/"
                f"(INDEX({RAT},{a})-INDEX({RAT},{a}+1)))*LOG10(Factor)))),\"\")")
        oe = f"O{r}"
        ws.cell(r, C_RM_LOGML, f"=IF(ISNUMBER({oe}),-{oe}+LOG10(1000/Vol),\"\")")
        ws.cell(r, C_RM_ML, f"=IF(ISNUMBER({oe}),10^(-{oe})*1000/Vol,\"\")")

        # Spearman-Karber
        ws.cell(r, C_SK_END,
                f"=IF(OR({nt}=0,{gap}),\"\",-LOG10(InitDil)-LOG10(Factor)*(SUM({D})/Wells-0.5))")
        re = f"R{r}"
        ws.cell(r, C_SK_LOGML, f"=IF(ISNUMBER({re}),-{re}+LOG10(1000/Vol),\"\")")
        ws.cell(r, C_SK_ML, f"=IF(ISNUMBER({re}),10^(-{re})*1000/Vol,\"\")")
        ws.cell(r, C_SK_SE,
                f"=IF(OR({nt}=0,Wells<=1),\"\",SQRT(MAX(0,LOG10(Factor)^2*"
                f"SUMPRODUCT(ISNUMBER({D})*({D}/Wells)*(1-{D}/Wells))/(Wells-1))))")
        se = f"S{r}"; su = f"U{r}"
        # CI only when SE>0 (a degenerate 0-width CI on an all-0%/100% series is misleading)
        ws.cell(r, C_SK_LO, f"=IF(AND(ISNUMBER({se}),ISNUMBER({su}),{su}>0),{se}-1.96*{su},\"\")")
        ws.cell(r, C_SK_HI, f"=IF(AND(ISNUMBER({se}),ISNUMBER({su}),{su}>0),{se}+1.96*{su},\"\")")

        # notes
        ws.cell(r, C_RM_NOTE,
                f"=IF({nt}=0,\"\",IF({a}=0,\"titre < first dilution\","
                f"IF({a}>={nt},\"titre > last dilution (extend series)\",\"\")))")
        ws.cell(r, C_SK_NOTE,
                f"=IF({nt}=0,\"\",TRIM(IF(AND(ISNUMBER(B{r}),B{r}<Wells),\"top<100%; \",\"\")"
                f"&IF(INDEX({D},{nt})>0,\"tail>0 (SK underestimates); \",\"\")"
                f"&IF(U{r}=0,\"CI undefined\",\"\")))")

        # input-validity backstop (pasting bypasses cell data-validation in Excel)
        ws.cell(r, C_CHECK,
                f"=IF({nt}=0,\"\",TRIM("
                f"IF(SUMPRODUCT((ISNUMBER({D}))*({D}>Wells))>0,\"count>Wells; \",\"\")"
                f"&IF(SUMPRODUCT((ISNUMBER({D}))*({D}<0))>0,\"negative; \",\"\")"
                f"&IF(SUMPRODUCT((ISNUMBER({D}))*({D}<>INT({D})))>0,\"non-integer; \",\"\")"
                f"&IF(SUMPRODUCT(MAX(ISNUMBER({D})*{KIDX}))>{nt},\"interior blank; \",\"\")))")

        # formats / fills for result cells
        for c in (C_RM_END, C_RM_LOGML, C_SK_END, C_SK_LOGML, C_SK_SE, C_SK_LO, C_SK_HI):
            ws.cell(r, c).number_format = "0.00"
        for c in (C_RM_ML, C_SK_ML):
            ws.cell(r, c).number_format = "0.00E+00"
        ws.cell(r, C_NTEST).number_format = "0"
        for c in (C_NTEST, C_RM_END, C_RM_LOGML, C_RM_ML):
            ws.cell(r, c).fill = FILL_RM
        for c in (C_SK_END, C_SK_LOGML, C_SK_ML, C_SK_SE, C_SK_LO, C_SK_HI):
            ws.cell(r, c).fill = FILL_SK
        for c in range(C_NTEST, C_CHECK + 1):
            ws.cell(r, c).border = BORDER
            ws.cell(r, c).alignment = CENTER
        for k in range(NDIL):
            ws.cell(r, C_CUMINF1 + k).number_format = "0"
            ws.cell(r, C_CUMUNINF1 + k).number_format = "0"
            ws.cell(r, C_RATIO1 + k).number_format = "0.000"

    # optional data fill (example or verification) --------------------------- #
    if fill_plates:
        for i, (label, counts) in enumerate(fill_plates):
            r = R_DATA1 + i
            if r > data_last:
                break
            ws.cell(r, C_SAMPLE, label)
            for k, v in enumerate(counts):
                if k < NDIL and v is not None:
                    ws.cell(r, C_DIL1 + k, v)

    # widths, grouping, freeze ---------------------------------------------- #
    ws.column_dimensions["A"].width = 18
    for k in range(NDIL):
        ws.column_dimensions[col(C_DIL1 + k)].width = 6
    for c in range(C_NTEST, C_SK_NOTE + 1):
        ws.column_dimensions[col(c)].width = 12
    ws.column_dimensions[col(C_RM_NOTE)].width = 22
    ws.column_dimensions[col(C_SK_NOTE)].width = 26
    ws.column_dimensions[col(C_CHECK)].width = 16

    # data validation on the paste area: whole number 0..Wells (typed entry; note
    # that Excel skips validation on paste, which the "input check" column backstops)
    dv = DataValidation(type="whole", operator="between", formula1="0", formula2="$B$7",
                        allow_blank=True, showInputMessage=True, showErrorMessage=True)
    dv.errorTitle = "Invalid count"
    dv.error = ("Enter the NUMBER of infected wells (0 to wells), not % positive. "
                "Leave blank only for dilutions you did not test.")
    dv.promptTitle = "Infected wells"
    dv.prompt = "Count of infected wells at this dilution (0..wells)."
    ws.add_data_validation(dv)
    dv.add(f"{col(C_DIL1)}{R_DATA1}:{col(C_DILN)}{data_last}")

    # group & hide helper columns
    for c in range(C_A, C_HELP_LAST + 1):
        cd = ws.column_dimensions[col(c)]
        cd.outlineLevel = 1
        cd.hidden = True
    ws.sheet_properties.outlinePr.summaryRight = False
    ws.freeze_panes = "B13"

    add_readme(wb)
    wb.save(path)
    return path


def add_readme(wb):
    ws = wb.create_sheet("Readme")
    lines = [
        ("TCID50 calculator — how to use", F_TITLE),
        ("", None),
        ("1. Set the four PARAMETERS (yellow cells) on the TCID50 sheet:", F_BOLD),
        ("     • Initial dilution (1:x) — the first dilution applied, e.g. 10 = 1:10 (10^-1).", None),
        ("     • Dilution factor — fold change per step, e.g. 10 for 10-fold serial dilutions.", None),
        ("     • Volume per well (µl) — inoculation volume; sets the TCID50/ml conversion (×1000/volume).", None),
        ("     • Wells per dilution — replicate wells scored per dilution (e.g. 8).", None),
        ("", None),
        ("2. For each plate, type its name in column A and paste the number of infected wells", F_BOLD),
        ("   at each dilution into the blue cells (left = initial dilution, then more dilute).", None),
        ("   Leave trailing cells blank for dilutions you did not test. A tested dilution with", None),
        ("   zero infected wells must be entered as 0 (blank = not tested).", None),
        ("", None),
        ("3. Read the results to the right:", F_BOLD),
        ("     • RM = Reed-Muench (1938), cumulative method — matches the 'FINAL on cells' column", None),
        ("       of the original MJ-protocol sheet. 'log endpoint' is log10 of the 50% endpoint", None),
        ("       dilution; TCID50/ml and its log10 are the titre.", None),
        ("     • SK = Spearman-Karber — an alternative endpoint estimate with a standard error", None),
        ("       and 95% confidence interval (Karber variance). It agrees with RM to ~0.1 log", None),
        ("       ONLY when the series fully brackets 0–100%; on plates that do not bracket the", None),
        ("       endpoint the two diverge and the SK value is a lower bound, not a point estimate.", None),
        ("", None),
        ("   'titre' = reciprocal of the 50% endpoint dilution = TCID50 per inoculum (per 'volume'", F_SMALL),
        ("   µl). TCID50/ml = titre × 1000/volume. (TCID50 is a 50%-endpoint unit, not a particle", F_SMALL),
        ("   count; as a rough bridge, PFU/ml ≈ 0.69 × TCID50/ml under Poisson statistics.)", F_SMALL),
        ("", None),
        ("   Notes columns flag problems:", F_BOLD),
        ("     • 'titre > last dilution' — the series never dropped below 50%; dilute further", None),
        ("       (RM is left blank; report the plate as a lower bound or re-run).", None),
        ("     • 'titre < first dilution' — already <50% at the first dilution.", None),
        ("     • 'top<100%' / 'tail>0' — the series does not fully bracket 0–100%, so the", None),
        ("       Spearman-Karber estimate is biased (Reed-Muench is unaffected when a 50%", None),
        ("       crossing exists).", None),
        ("     • 'CI undefined' — every dilution was 0% or 100% infected, so the binomial", None),
        ("       variance is 0; no confidence interval is shown (a 0-width CI would be misleading).", None),
        ("     • 'input check' column — flags counts >wells, negatives, non-integers, or an", None),
        ("       interior blank. Also confirm 'n tested' equals the number of dilutions you pasted.", None),
        ("", None),
        ("Reporting conventions:", F_BOLD),
        ("     • Report log10 TCID50/ml to 1 decimal place (or the titre to 2–3 significant figures).", None),
        ("     • Average replicate plates as the MEAN OF THE log10 TITRES (= geometric mean of", None),
        ("       TCID50/ml). Do not arithmetically average the linear TCID50/ml column — it biases high.", None),
        ("     • Exclude plates that did not bracket the endpoint (RM blank) from the mean, or", None),
        ("       report them only as a lower bound.", None),
        ("", None),
        ("Method (Reed-Muench): cumulative infected (summed from the most dilute end up) and", F_SMALL),
        ("cumulative uninfected (summed from the least dilute end down) give a % at each dilution;", F_SMALL),
        ("the proportionate distance h = (%above−50)/(%above−%below) interpolates the endpoint:", F_SMALL),
        ("log10(endpoint) = log10(dilution above 50%) − h·log10(factor).", F_SMALL),
        ("", None),
        ("Validated against the MJ-protocol worked example (h=0.318, log TCID50=−4.318,", F_SMALL),
        ("titre 1.04×10^5 /ml) and cross-checked cell-by-cell against tcid50.py.", F_SMALL),
        ("Helper columns (cumInf/cumUninf/ratio) are hidden — use the outline [+] to inspect them.", F_SMALL),
    ]
    for i, (text, font) in enumerate(lines, start=1):
        c = ws.cell(i, 1, text)
        if font:
            c.font = font
    ws.column_dimensions["A"].width = 100


if __name__ == "__main__":
    import sys
    out = sys.argv[1] if len(sys.argv) > 1 else "/Users/rgross/Desktop/TCID50/TCID50_calculator.xlsx"
    # ship with one worked example that fully brackets the endpoint
    example = [("Example (delete me)", [8, 8, 8, 8, 7, 4, 1, 0])]
    build(out, fill_plates=example)
    print("wrote", out)
