import sys
import time
import clr
import xlwings as xw
import tkinter as tk
from tkinter import filedialog

# ── 0. File & load-case selector GUIs ───────────────────────────────────────
_DEFAULT_MODEL = r"C:\SOM Works\226002-345M\ETABS\20260213_Model 7_Gravity_B\021326_Model 7_Gravity_B.EDB"
_DEFAULT_EXCEL = r"C:\Users\Jia-Hau.Liu\Global_Seismic_TH1.xlsm"

def _file_selector_gui():
    """Window 1: pick ETABS model and Excel file. Returns (model_path, excel_path)."""
    result = [None]

    root = tk.Tk()
    root.title("ETABS Export — Select Files")
    root.resizable(False, False)

    tk.Label(root, text="Step 1: Select files", font=("Segoe UI", 11, "bold"),
             pady=10).grid(row=0, column=0, columnspan=3, padx=16)

    # ETABS model
    tk.Label(root, text="ETABS Model (.EDB):", anchor="w",
             font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w", padx=16, pady=4)
    etabs_var = tk.StringVar(value=_DEFAULT_MODEL)
    etabs_entry = tk.Entry(root, textvariable=etabs_var, width=60, font=("Segoe UI", 9))
    etabs_entry.grid(row=2, column=0, columnspan=2, padx=(16, 4), pady=(0, 8), sticky="ew")
    def browse_etabs():
        p = filedialog.askopenfilename(
            title="Select ETABS Model",
            filetypes=[("ETABS model", "*.EDB"), ("All files", "*.*")])
        if p: etabs_var.set(p)
    tk.Button(root, text="Browse...", command=browse_etabs, width=10).grid(
        row=2, column=2, padx=(0, 16), pady=(0, 8))

    # Excel file
    tk.Label(root, text="Excel File (.xlsm / .xlsx):", anchor="w",
             font=("Segoe UI", 9)).grid(row=3, column=0, sticky="w", padx=16, pady=4)
    excel_var = tk.StringVar(value=_DEFAULT_EXCEL)
    excel_entry = tk.Entry(root, textvariable=excel_var, width=60, font=("Segoe UI", 9))
    excel_entry.grid(row=4, column=0, columnspan=2, padx=(16, 4), pady=(0, 12), sticky="ew")
    def browse_excel():
        p = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsm *.xlsx"), ("All files", "*.*")])
        if p: excel_var.set(p)
    tk.Button(root, text="Browse...", command=browse_excel, width=10).grid(
        row=4, column=2, padx=(0, 16), pady=(0, 12))

    def on_next():
        result[0] = (etabs_var.get().strip(), excel_var.get().strip())
        root.destroy()

    btn_row = tk.Frame(root, pady=8)
    btn_row.grid(row=5, column=0, columnspan=3)
    tk.Button(btn_row, text="Next →", command=on_next, width=14,
              bg="#1565c0", fg="white", font=("Segoe UI", 10, "bold")).pack(side="left", padx=6)
    tk.Button(btn_row, text="Cancel", command=root.destroy, width=10,
              font=("Segoe UI", 10)).pack(side="left", padx=6)

    root.mainloop()

    if result[0] is None:
        raise SystemExit("Export cancelled by user.")
    return result[0]


_DEFAULT_CASES  = {"EQX","EQY","EQXP","EQYP","EQXN","EQYN",
                   "SX-1E","SY-1E","SX-2E","SY-2E","SX-2N","SY-2N"}
_DEFAULT_COMBOS = {"SEISMASS"}

def _case_selector_gui(all_cases, all_combos):
    selected = [None]

    root = tk.Tk()
    root.title("ETABS Export — Select Load Cases & Combinations")
    root.resizable(True, True)

    tk.Label(root, text="Select load cases and combinations to export:",
             font=("Segoe UI", 10), pady=8).pack()

    panels = tk.Frame(root, padx=10)
    panels.pack(fill="both", expand=True)

    def make_panel(parent, title, items, defaults):
        frame = tk.LabelFrame(parent, text=title, padx=6, pady=6,
                              font=("Segoe UI", 9, "bold"))
        vars_ = {}

        # Select All / Clear All
        btn_row = tk.Frame(frame)
        btn_row.pack(fill="x", pady=(0, 4))
        tk.Button(btn_row, text="Select All", width=10,
                  command=lambda: [v.set(True)  for v in vars_.values()]).pack(side="left", padx=2)
        tk.Button(btn_row, text="Clear All",  width=10,
                  command=lambda: [v.set(False) for v in vars_.values()]).pack(side="left", padx=2)

        # Scrollable checkbox list
        canvas = tk.Canvas(frame, width=220, height=320, highlightthickness=0)
        sb = tk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        inner = tk.Frame(canvas)
        canvas.create_window((0, 0), window=inner, anchor="nw")

        for item in items:
            v = tk.BooleanVar(value=(item in defaults))
            tk.Checkbutton(inner, text=item, variable=v, anchor="w", width=24).pack(fill="x")
            vars_[item] = v

        inner.update_idletasks()
        canvas.config(scrollregion=canvas.bbox("all"))
        canvas.bind("<MouseWheel>",
                    lambda e: canvas.yview_scroll(-1 * (e.delta // 120), "units"))
        return frame, vars_

    lc_frame, lc_vars = make_panel(panels, "Load Cases",        all_cases,  _DEFAULT_CASES)
    co_frame, co_vars = make_panel(panels, "Load Combinations", all_combos, _DEFAULT_COMBOS)
    lc_frame.pack(side="left", fill="both", expand=True, padx=5, pady=5)
    co_frame.pack(side="left", fill="both", expand=True, padx=5, pady=5)

    def on_run():
        cases  = [c for c, v in lc_vars.items() if v.get()]
        combos = [c for c, v in co_vars.items() if v.get()]
        selected[0] = (cases, combos)
        root.destroy()

    btn_row = tk.Frame(root, pady=10)
    btn_row.pack()
    tk.Button(btn_row, text="Run Export", command=on_run, width=14,
              bg="#2e7d32", fg="white", font=("Segoe UI", 10, "bold")).pack(side="left", padx=6)
    tk.Button(btn_row, text="Cancel", command=root.destroy, width=10,
              font=("Segoe UI", 10)).pack(side="left", padx=6)

    root.mainloop()

    if selected[0] is None:
        raise SystemExit("Export cancelled by user.")
    return selected[0]

# ── 1. Connect to ETABS via .NET ─────────────────────────────────────────────
ETABS_PATH = r"C:\Program Files\Computers and Structures\ETABS 22"
sys.path.append(ETABS_PATH)
clr.AddReference("ETABSv1")

from ETABSv1 import Helper, cHelper, eItemTypeElm, eLoadCaseType
import System

helper = cHelper(Helper())

import subprocess

EXE_PATH = r"C:\Program Files\Computers and Structures\ETABS 22\ETABS.exe"

# ── Show file selector (Window 1) ─────────────────────────────────────────────
MODEL_FILE, EXCEL_FILE = _file_selector_gui()
print(f"ETABS model: {MODEL_FILE}")
print(f"Excel file:  {EXCEL_FILE}")

# Check if a valid ETABS instance with the correct model is already running
SapModel = None
etabs = helper.GetObject("CSI.ETABS.API.ETABSObject")
if etabs is not None:
    try:
        sm = etabs.SapModel
        model_path = (sm.GetModelFilename() if sm else "") or ""
        import os as _os
        _sel = _os.path.splitext(MODEL_FILE.replace("/", "\\"))[0].lower()
        _open = _os.path.splitext(model_path.replace("/", "\\"))[0].lower()
        if _sel in _open or _open in _sel:
            print(f"Reusing open ETABS: {model_path}")
            SapModel = sm
    except:
        pass

# If no valid instance found, check if a different model is open before launching
if SapModel is None:
    # If ETABS is running but with a different model, warn and abort instead of force-killing
    etabs_check = helper.GetObject("CSI.ETABS.API.ETABSObject")
    if etabs_check is not None:
        try:
            open_path = (etabs_check.SapModel.GetModelFilename() or "").strip()
        except:
            open_path = ""
        if open_path:
            raise RuntimeError(
                f"ETABS is open with a different model:\n  {open_path}\n\n"
                f"Please close ETABS (or open the correct model) and run the script again.\n"
                f"The script will NOT force-close ETABS to avoid corrupting your file."
            )
    # No ETABS running — safe to launch fresh
    print("Launching ETABS and opening model (one-time setup)...")
    etabs = helper.CreateObject(EXE_PATH)
    etabs.ApplicationStart()
    etabs.Visible = True
    etabs.Unhide()
    time.sleep(12)
    SapModel = etabs.SapModel
    if SapModel is None:
        raise RuntimeError("SapModel unavailable after launch.")
    ret = SapModel.File.OpenFile(MODEL_FILE)
    if ret != 0:
        raise RuntimeError(f"Failed to open model (ret={ret})")
    print(f"Connected: {SapModel.GetModelFilename()}")

# ── 2. Detect model length units → conversion factor to inches ────────────────
_units_val = int(SapModel.GetPresentUnits())
# eUnits: 1=lb_in, 2=lb_ft, 3=kip_in, 4=kip_ft,
#         5=kN_mm, 6=kN_m, 7=kgf_mm, 8=kgf_m, 9=N_mm, 10=N_m,
#         11=Ton_mm, 12=Ton_m, 13=kN_cm, 14=tf_m, 15=tf_mm, 16=tf_cm
_IN_UNITS = {1, 3}
_FT_UNITS = {2, 4}
_MM_UNITS = {5, 7, 9, 11, 15}
_M_UNITS  = {6, 8, 10, 12, 14}
_CM_UNITS = {13, 16}
if   _units_val in {1, 2}:  length_to_in = 1.0  if _units_val==1 else 12.0;  force_to_kip = 0.001;       moment_to_kipft = force_to_kip * length_to_in / 12.0
elif _units_val in {3, 4}:  length_to_in = 1.0  if _units_val==3 else 12.0;  force_to_kip = 1.0;         moment_to_kipft = force_to_kip * length_to_in / 12.0
elif _units_val in {5,6,13}: length_to_in = (1/25.4) if _units_val==5 else (39.37008 if _units_val==6 else 1/2.54); force_to_kip = 1.0/4.44822; moment_to_kipft = 0.737562 if _units_val==6 else force_to_kip*length_to_in/12.0
elif _units_val in {7, 8}:  length_to_in = 1/25.4 if _units_val==7 else 39.37008; force_to_kip = 1.0/453.592; moment_to_kipft = force_to_kip * length_to_in / 12.0
elif _units_val in {9, 10}: length_to_in = 1/25.4 if _units_val==9 else 39.37008;  force_to_kip = 1.0/4448.22; moment_to_kipft = force_to_kip * length_to_in / 12.0
elif _units_val in {11,12,14,15,16}: length_to_in = {11:1/25.4,12:39.37008,14:39.37008,15:1/25.4,16:1/2.54}[_units_val]; force_to_kip = 2.20462; moment_to_kipft = force_to_kip * length_to_in / 12.0
else:
    length_to_in = 1.0; force_to_kip = 1.0; moment_to_kipft = 1.0
    print(f"WARNING: Unknown unit enum ({_units_val}), no conversion applied.")
print(f"Model units enum: {_units_val}, length_to_in: {length_to_in:.6g}, force_to_kip: {force_to_kip:.6g}, moment_to_kipft: {moment_to_kipft:.6g}")

# Response spectrum cases (used throughout for Case Type / Step Type logic)
_linrsp_cases = {"SX-1E", "SY-1E", "SX-2E", "SY-2E", "SX-2N", "SY-2N"}

# ── 3. Build joint → (label, story) lookup ───────────────────────────────────
print("Building joint label/story lookup...")
_empty_str = System.Array[System.String]([])
_empty_dbl = System.Array[System.Double]([])

ret, n_pts, all_names, all_labels, all_stories = SapModel.PointObj.GetLabelNameList(
    0, _empty_str, _empty_str, _empty_str
)
# Map unique_name → (label, story)
joint_info = {all_names[i]: (all_labels[i], all_stories[i]) for i in range(n_pts)}
print(f"  {n_pts} joints loaded.")

# ── Show load-case selector GUI ───────────────────────────────────────────────
ret_ac, _n_ac, _all_case_names = SapModel.LoadCases.GetNameList(0, _empty_str)
ret_rc, _n_rc, _all_combo_names = SapModel.RespCombo.GetNameList(0, _empty_str)
_all_case_names  = list(_all_case_names)  if ret_ac == 0 else list(_DEFAULT_CASES)
_all_combo_names = list(_all_combo_names) if ret_rc == 0 else list(_DEFAULT_COMBOS)

print("Opening load-case selector...")
load_cases, LOAD_COMBOS = _case_selector_gui(_all_case_names, _all_combo_names)
print(f"Selected cases:  {load_cases}")
print(f"Selected combos: {LOAD_COMBOS}")

# ── 3. Extract joint displacements for all 6 load cases ──────────────────────

SapModel.Results.Setup.DeselectAllCasesAndCombosForOutput()
for lc in load_cases:
    ret = SapModel.Results.Setup.SetCaseSelectedForOutput(lc, True)
    if ret != 0:
        print(f"WARNING: '{lc}' not found — skipping.")

ret, num, obj, elm, acase, step_type, step_num, \
    u1, u2, u3, r1, r2, r3 = SapModel.Results.JointDispl(
    "All", eItemTypeElm.GroupElm,
    0,
    _empty_str, _empty_str, _empty_str, _empty_str,
    _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl,
    _empty_dbl, _empty_dbl, _empty_dbl
)

if ret != 0:
    raise RuntimeError("Failed to retrieve results. Make sure analysis has been run.")

print(f"Retrieved {num} records from ETABS.")

# ── 4. Connect to Excel ───────────────────────────────────────────────────────
import os as _os
_excel_name = _os.path.basename(EXCEL_FILE)
# Use already-open workbook if available, otherwise open it
try:
    wb = xw.books[_excel_name]
    print(f"Using open workbook: {_excel_name}")
except KeyError:
    wb = xw.books.open(EXCEL_FILE)
    print(f"Opened workbook: {EXCEL_FILE}")
ws = wb.sheets["Data"]

# ── 5. Read and combine headers from rows 2 & 3 (BI to BT) ──────────────────
row2 = ws.range("BI2:BT2").value
row3 = ws.range("BI3:BT3").value

headers = []
for h2, h3 in zip(row2, row3):
    parts = [str(v).strip() for v in [h2, h3] if v not in (None, "")]
    headers.append(" ".join(parts).lower())

print("Detected headers:", headers)

# ── 6. Map each column header to the correct ETABS field ─────────────────────
def map_value(header, i):
    h = header
    # Story — looked up from joint_info using the unique name (elm)
    if h == "story":
        return joint_info.get(elm[i], ("", ""))[1]
    # Label — user-visible label from joint_info
    if h == "label":
        return joint_info.get(elm[i], (obj[i], ""))[0]
    # Unique name — the system unique name returned directly
    if "unique" in h or h == "unique name":
        return elm[i]
    # Output case
    if h == "output case" or h == "load case" or h == "case name":
        return acase[i]
    # Case type — depends on case
    if h == "case type":
        return "LinRespSpec" if acase[i] in _linrsp_cases else "LinStatic"
    # Step type — empty for equivalent static, actual value for RS
    if h == "step type":
        st = step_type[i]
        return "" if acase[i] not in _linrsp_cases else ("" if st in (None, "") else st)
    # Step number — blank
    if "step" in h and ("num" in h or "number" in h):
        return ""
    # Displacements (no unit conversion — return in model's native units)
    if h.startswith("ux"):
        return round(u1[i] * length_to_in, 6)
    if h.startswith("uy"):
        return round(u2[i] * length_to_in, 6)
    if h.startswith("uz"):
        return round(u3[i] * length_to_in, 6)
    # Rotations
    if h.startswith("rx"):
        return round(r1[i], 8)
    if h.startswith("ry"):
        return round(r2[i], 8)
    if h.startswith("rz"):
        return round(r3[i], 8)
    return ""   # unrecognised column — leave empty

# ── 7. Clear existing data from row 4 downwards ───────────────────────────────
last_used_row = ws.range("BI" + str(ws.cells.last_cell.row)).end("up").row
if last_used_row >= 4:
    ws.range(f"BI4:BT{last_used_row}").clear_contents()
    print(f"Cleared existing data from BI4:BT{last_used_row}.")

# ── 8. Build rows and paste ───────────────────────────────────────────────────
rows = [[map_value(h, i) for h in headers] for i in range(num)]

ws.range("BI4").value = rows
print(f"Pasted {len(rows)} rows into 'Data' sheet starting at BI4.")

# ── 9. Joint Drifts → CU:DD ──────────────────────────────────────────────────
print("Extracting joint drifts...")

ret2, num2, d_story, d_label, d_name, d_case, d_steptype, d_stepnum, \
    d_dispx, d_dispy, d_driftx, d_drifty = SapModel.Results.JointDrifts(
    0, _empty_str, _empty_str, _empty_str, _empty_str, _empty_str,
    _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl
)

if ret2 != 0:
    raise RuntimeError("Failed to retrieve joint drifts.")

print(f"Retrieved {num2} joint drift records.")

# Read headers for CU:DD
hrow2 = ws.range("CU2:DD2").value
hrow3 = ws.range("CU3:DD3").value

drift_headers = []
for h2, h3 in zip(hrow2, hrow3):
    parts = [str(v).strip() for v in [h2, h3] if v not in (None, "")]
    drift_headers.append(" ".join(parts).lower())

print("Drift headers:", drift_headers)

def map_drift(header, i):
    h = header
    if h == "story":
        return d_story[i]
    if h == "label":
        return d_label[i]
    if "unique" in h:
        return d_name[i]
    if h == "output case":
        return d_case[i]
    if h == "case type":
        return "LinRespSpec" if d_case[i] in _linrsp_cases else "LinStatic"
    if h == "step type":
        st = d_steptype[i]
        return "" if d_case[i] not in _linrsp_cases else ("" if st in (None, "") else st)
    if "step" in h and ("num" in h or "number" in h):
        return ""
    if "disp x" in h:
        return round(d_dispx[i] * length_to_in, 6)
    if "disp y" in h:
        return round(d_dispy[i] * length_to_in, 6)
    if "drift x" in h or "drift  x" in h:
        return round(d_driftx[i], 6)
    if "drift y" in h or "drift  y" in h:
        return round(d_drifty[i], 6)
    return ""

# Clear CU:DD from row 4 down
last_row2 = ws.range("CU" + str(ws.cells.last_cell.row)).end("up").row
if last_row2 >= 4:
    ws.range(f"CU4:DD{last_row2}").clear_contents()
    print(f"Cleared existing data from CU4:DD{last_row2}.")

drift_rows = [[map_drift(h, i) for h in drift_headers] for i in range(num2)]
ws.range("CU4").value = drift_rows
print(f"Pasted {len(drift_rows)} rows into 'Data' sheet starting at CU4.")

# ── 10. Story data → A:F ──────────────────────────────────────────────────────
print("Extracting story data...")

_empty_bool = System.Array[System.Boolean]([])

# GetNameList returns proper stories top→bottom (RF..B1) but misses base level (B2)
ret_nl, n_nl, s_names = SapModel.Story.GetNameList(0, _empty_str)
if ret_nl != 0:
    raise RuntimeError("Failed to retrieve story name list.")

story_rows = []
for name in list(s_names):
    _, elev    = SapModel.Story.GetElevation(name, 0.0)
    _, height  = SapModel.Story.GetHeight(name, 0.0)
    _, master  = SapModel.Story.GetMasterStory(name, False)
    _, _, sim  = SapModel.Story.GetSimilarTo(name, False, '')
    _, splice, _ = SapModel.Story.GetSplice(name, False, 0.0)
    story_rows.append([
        name,
        round(height * length_to_in, 4) if height else None,
        "Yes" if master else "No",
        sim if sim else None,
        "Yes" if splice else "No",
        round(elev * length_to_in, 4),
    ])

# GetStories returns bottom→top including base level (B2) which GetNameList misses
ret_gs, n_gs, gs_names, gs_elevs, gs_heights, gs_master, gs_sim, gs_splice, _ = SapModel.Story.GetStories(
    0, _empty_str, _empty_dbl, _empty_dbl, _empty_bool, _empty_str, _empty_bool, _empty_dbl
)
if ret_gs == 0:
    known = {r[0] for r in story_rows}
    for i in range(n_gs):
        if gs_names[i] not in known:
            # Base level (e.g. B2) — append at bottom
            story_rows.append([
                gs_names[i],
                round(gs_heights[i] * length_to_in, 4) if gs_heights[i] else None,
                "Yes" if gs_master[i] else "No",
                gs_sim[i] if gs_sim[i] else None,
                "Yes" if gs_splice[i] else "No",
                round(gs_elevs[i] * length_to_in, 4),
            ])

# Clear A:F from row 4 down
last_row3 = ws.range("A" + str(ws.cells.last_cell.row)).end("up").row
if last_row3 >= 4:
    ws.range(f"A4:F{last_row3}").clear_contents()

ws.range("A4").value = story_rows
print(f"Pasted {len(story_rows)} story rows into A4:F{3 + len(story_rows)}.")

# ── 11. Modal Participating Mass Ratios → H:V ─────────────────────────────────
print("Extracting modal participating mass ratios...")

# Select only modal load cases for output
ret_cn, n_cases, modal_case_names = SapModel.LoadCases.GetNameList(0, _empty_str, eLoadCaseType.Modal)
if ret_cn != 0 or n_cases == 0:
    raise RuntimeError("No modal load cases found in the model.")
SapModel.Results.Setup.DeselectAllCasesAndCombosForOutput()
for mc in list(modal_case_names):
    SapModel.Results.Setup.SetCaseSelectedForOutput(mc, True)
SapModel.Results.Setup.SetOptionModeShape(1, 1000, True)

ret_m, n_m, m_case, m_steptype, m_stepnum, m_period, \
    m_ux, m_uy, m_uz, m_sumux, m_sumuy, m_sumuz, \
    m_rx, m_ry, m_rz, m_sumrx, m_sumry, m_sumrz = SapModel.Results.ModalParticipatingMassRatios(
    0, _empty_str, _empty_str, _empty_dbl, _empty_dbl,
    _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl,
    _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl, _empty_dbl
)

if ret_m != 0:
    raise RuntimeError(
        "No modal results found. In ETABS: Analyze > Run Analysis, "
        "ensure the 'Modal' case is checked, run analysis, then re-run this script."
    )

print(f"Retrieved {n_m} modal records.")

modal_rows = []
for i in range(n_m):
    modal_rows.append([
        None,                           # G — empty spacer
        m_case[i],                      # H — Case
        i + 1,                          # I — Mode
        round(m_period[i], 6),          # J — Period (sec)
        round(m_ux[i], 6),              # K — UX
        round(m_uy[i], 6),              # L — UY
        round(m_uz[i], 6),              # M — UZ
        round(m_sumux[i], 6),           # N — SumUX
        round(m_sumuy[i], 6),           # O — SumUY
        round(m_sumuz[i], 6),           # P — SumUZ
        round(m_rx[i], 6),              # Q — RX
        round(m_ry[i], 6),              # R — RY
        round(m_rz[i], 6),              # S — RZ
        round(m_sumrx[i], 6),           # T — SumRX
        round(m_sumry[i], 6),           # U — SumRY
        round(m_sumrz[i], 6),           # V — SumRZ
    ])

last_row_m = ws.range("H" + str(ws.cells.last_cell.row)).end("up").row
if last_row_m >= 4:
    ws.range(f"G4:V{last_row_m}").clear_contents()

ws.range("G4").value = modal_rows
print(f"Done. Pasted {len(modal_rows)} modal rows into G4:V{3 + len(modal_rows)}.")

# ── 12. Story Drifts → X:AH ───────────────────────────────────────────────────
print("Extracting story drifts...")

sd_cases = load_cases

SapModel.Results.Setup.DeselectAllCasesAndCombosForOutput()
for lc in sd_cases:
    ret = SapModel.Results.Setup.SetCaseSelectedForOutput(lc, True)
    if ret != 0:
        print(f"  WARNING: '{lc}' not found — skipping.")

ret_sd, n_sd, sd_story, sd_case, sd_steptype, sd_stepnum, \
    sd_direction, sd_drift, sd_label, sd_x, sd_y, sd_z = SapModel.Results.StoryDrifts(
    0, _empty_str, _empty_str, _empty_str, _empty_dbl,
    _empty_str, _empty_dbl, _empty_str, _empty_dbl, _empty_dbl, _empty_dbl
)

if ret_sd != 0:
    raise RuntimeError("Failed to retrieve story drifts.")

print(f"Retrieved {n_sd} story drift records.")

# Read headers from rows 2 & 3 for X:AH
sd_row2 = ws.range("X2:AH2").value
sd_row3 = ws.range("X3:AH3").value
sd_headers = []
for h2, h3 in zip(sd_row2, sd_row3):
    parts = [str(v).strip() for v in [h2, h3] if v not in (None, "")]
    sd_headers.append(" ".join(parts).lower())
print("Story drift headers:", sd_headers)

def map_story_drift(header, i):
    h = header
    if h == "story":
        return sd_story[i]
    if h == "output case":
        return sd_case[i]
    if h == "case type":
        return "LinRespSpec" if sd_case[i] in _linrsp_cases else "LinStatic"
    if h == "step type":
        st = sd_steptype[i]
        return "" if st in (None, "Single Value", "") else st
    if h == "direction":
        return sd_direction[i]
    if h == "drift" or h == "drift/":
        return round(sd_drift[i], 8)
    if h == "label":
        return sd_label[i]
    if h.startswith("x"):
        return round(sd_x[i] * length_to_in, 4)
    if h.startswith("y"):
        return round(sd_y[i] * length_to_in, 4)
    if h.startswith("z"):
        return round(sd_z[i] * length_to_in, 4)
    return ""

# Clear X:AH from row 4 down
last_row_sd = ws.range("X" + str(ws.cells.last_cell.row)).end("up").row
if last_row_sd >= 4:
    ws.range(f"X4:AH{last_row_sd}").clear_contents()

sd_rows = [[map_story_drift(h, i) for h in sd_headers] for i in range(n_sd)]
ws.range("X4").value = sd_rows
print(f"Pasted {len(sd_rows)} story drift rows into X4:AH{3 + len(sd_rows)}.")

# ── 13. Diaphragm Max Over Avg Drifts → AJ:AU ────────────────────────────────
print("Extracting diaphragm max/avg drifts...")

# Use DatabaseTables API — DiaphragmMaxOverAvgDrifts is not in Results
dma_lc = System.Array[System.String](sd_cases)
SapModel.DatabaseTables.SetLoadCasesSelectedForDisplay(dma_lc)

ret_dma, _, _, dma_fields, n_dma, dma_flat = SapModel.DatabaseTables.GetTableForDisplayArray(
    "Diaphragm Max Over Avg Drifts", _empty_str, "", 0, _empty_str, 0, _empty_str
)
if ret_dma != 0:
    raise RuntimeError(f"Failed to retrieve diaphragm max/avg drifts (ret={ret_dma}).")

dma_fields = list(dma_fields)
dma_flat   = list(dma_flat)
ncols_dma  = len(dma_fields)
print(f"Retrieved {n_dma} diaphragm drift records. Fields: {dma_fields}")

_keep_dma      = ['Story', 'OutputCase', 'CaseType', 'StepType', 'Item',
                  'Max Drift', 'Avg Drift', 'Ratio', 'Label',
                  'Max Loc X', 'Max Loc Y', 'Max Loc Z']
_dma_idx       = {f: i for i, f in enumerate(dma_fields)}
_dma_len_fields = {"Max Loc X", "Max Loc Y", "Max Loc Z"}
_dma_num_fields = {"Max Drift", "Avg Drift", "Ratio", "Max Loc X", "Max Loc Y", "Max Loc Z"}

def parse_dma(val, field):
    if val is None or val == "":
        return ""
    if field in _dma_num_fields:
        try:
            v = float(val)
            return v * length_to_in if field in _dma_len_fields else v
        except: return val
    return val

dma_rows = []
for r in range(n_dma):
    rec_full = dma_flat[r * ncols_dma:(r + 1) * ncols_dma]
    row = [parse_dma(rec_full[_dma_idx[f]] if f in _dma_idx else None, f) for f in _keep_dma]
    dma_rows.append(row)

last_row_dma = ws.range("AJ" + str(ws.cells.last_cell.row)).end("up").row
if last_row_dma >= 4:
    ws.range(f"AJ4:AU{last_row_dma}").clear_contents()

ws.range("AJ4").value = dma_rows
print(f"Pasted {len(dma_rows)} diaphragm drift rows into AJ4:AU{3 + len(dma_rows)}.")

# ── 14. Story Forces → AW:BG ──────────────────────────────────────────────────
print("Extracting story forces...")

sf_row2 = ws.range("AW2:BG2").value
sf_row3 = ws.range("AW3:BG3").value
sf_headers = []
for h2, h3 in zip(sf_row2, sf_row3):
    parts = [str(v).strip() for v in [h2, h3] if v not in (None, "")]
    sf_headers.append(" ".join(parts).lower())
print("Story force headers:", sf_headers)

SapModel.DatabaseTables.SetLoadCasesSelectedForDisplay(dma_lc)
SapModel.DatabaseTables.SetLoadCombinationsSelectedForDisplay(System.Array[System.String](LOAD_COMBOS))

ret_sf, _, _, sf_fields, n_sf, sf_flat = SapModel.DatabaseTables.GetTableForDisplayArray(
    "Story Forces", _empty_str, "", 0, _empty_str, 0, _empty_str
)
if ret_sf != 0:
    raise RuntimeError(f"Failed to retrieve story forces (ret={ret_sf}).")

sf_fields = list(sf_fields)
sf_flat   = list(sf_flat)
ncols_sf  = len(sf_fields)
print(f"Retrieved {n_sf} story force records. Fields: {sf_fields}")

_keep_sf          = ['Story', 'OutputCase', 'CaseType', 'StepType', 'Location',
                     'P', 'VX', 'VY', 'T', 'MX', 'MY']
_sf_idx           = {f: i for i, f in enumerate(sf_fields)}
_sf_moment_fields = {"T", "MX", "MY"}
_sf_force_fields  = {"P", "VX", "VY"}

def parse_sf(val, field):
    if val is None or val == "":
        return ""
    if field in _sf_force_fields or field in _sf_moment_fields:
        try:
            v = float(val)
            if field in _sf_moment_fields:
                return v * moment_to_kipft
            return v * force_to_kip
        except: return val
    return val

sf_rows = []
for r in range(n_sf):
    rec_full = sf_flat[r * ncols_sf:(r + 1) * ncols_sf]
    row = [parse_sf(rec_full[_sf_idx[f]] if f in _sf_idx else None, f) for f in _keep_sf]
    sf_rows.append(row)

last_row_sf = ws.range("AW" + str(ws.cells.last_cell.row)).end("up").row
if last_row_sf >= 4:
    ws.range(f"AW4:BG{last_row_sf}").clear_contents()

ws.range("AW4").value = sf_rows
print(f"Pasted {len(sf_rows)} story force rows into AW4:BG{3 + len(sf_rows)}.")

# ── 15. Diaphragm Center of Mass Displacements → BV:CG ───────────────────────
print("Extracting diaphragm center of mass displacements...")

dcm_row2 = ws.range("BV2:CG2").value
dcm_row3 = ws.range("BV3:CG3").value
dcm_headers = []
for h2, h3 in zip(dcm_row2, dcm_row3):
    parts = [str(v).strip() for v in [h2, h3] if v not in (None, "")]
    dcm_headers.append(" ".join(parts).lower())
print("DCM headers:", dcm_headers)

SapModel.DatabaseTables.SetLoadCasesSelectedForDisplay(dma_lc)

for table_key in ["Diaphragm Center Of Mass Displacements",
                  "Diaphragm Center of Mass Displacements",
                  "Diaphragm CM Displacements"]:
    ret_dcm, _, _, dcm_fields, n_dcm, dcm_flat = SapModel.DatabaseTables.GetTableForDisplayArray(
        table_key, _empty_str, "", 0, _empty_str, 0, _empty_str
    )
    if ret_dcm == 0:
        print(f"  Table key found: {table_key!r}")
        break
    print(f"  Table key {table_key!r}: ret={ret_dcm}")
else:
    raise RuntimeError("Could not find Diaphragm Center of Mass Displacements table.")

dcm_fields = list(dcm_fields)
dcm_flat   = list(dcm_flat)
ncols_dcm  = len(dcm_fields)
print(f"Retrieved {n_dcm} records. Fields: {dcm_fields}")

_keep_dcm       = ['Story', 'Diaphragm', 'OutputCase', 'CaseType', 'StepType',
                   'UX', 'UY', 'RZ', 'Point', 'X', 'Y', 'Z']
_dcm_idx        = {f: i for i, f in enumerate(dcm_fields)}
_dcm_len_fields = {"UX", "UY", "X", "Y", "Z"}
_dcm_num_fields = {"UX", "UY", "RZ", "X", "Y", "Z"}

def parse_dcm(val, field):
    if val is None or val == "":
        return ""
    if field in _dcm_num_fields:
        try:
            v = float(val)
            return v * length_to_in if field in _dcm_len_fields else v
        except: return val
    return val

dcm_rows = []
for r in range(n_dcm):
    rec_full = dcm_flat[r * ncols_dcm:(r + 1) * ncols_dcm]
    row = [parse_dcm(rec_full[_dcm_idx[f]] if f in _dcm_idx else None, f) for f in _keep_dcm]
    dcm_rows.append(row)

last_row_dcm = ws.range("BV" + str(ws.cells.last_cell.row)).end("up").row
if last_row_dcm >= 4:
    ws.range(f"BV4:CG{last_row_dcm}").clear_contents()

ws.range("BV4").value = dcm_rows
print(f"Pasted {len(dcm_rows)} DCM rows into BV4:CG{3 + len(dcm_rows)}.")

# ── 16. Story Stiffness → CI:CR ───────────────────────────────────────────────
print("Extracting story stiffness...")

ss_row2 = ws.range("CI2:CR2").value
ss_row3 = ws.range("CI3:CR3").value
ss_headers = []
for h2, h3 in zip(ss_row2, ss_row3):
    parts = [str(v).strip() for v in [h2, h3] if v not in (None, "")]
    ss_headers.append(" ".join(parts).lower())
print("Story stiffness headers:", ss_headers)

SapModel.DatabaseTables.SetLoadCasesSelectedForDisplay(dma_lc)

for table_key in ["Story Stiffness",
                  "Story Stiffnesses"]:
    ret_ss, _, _, ss_fields, n_ss, ss_flat = SapModel.DatabaseTables.GetTableForDisplayArray(
        table_key, _empty_str, "", 0, _empty_str, 0, _empty_str
    )
    if ret_ss == 0:
        print(f"  Table key found: {table_key!r}")
        break
    print(f"  Table key {table_key!r}: ret={ret_ss}")
else:
    raise RuntimeError("Could not find Story Stiffness table.")

ss_fields = list(ss_fields)
ss_flat   = list(ss_flat)
ncols_ss  = len(ss_fields)
print(f"Retrieved {n_ss} records. Fields: {ss_fields}")

_keep_ss         = ['Story', 'OutputCase', 'CaseType', 'StepType',
                    'ShearX', 'DriftX', 'StiffX', 'ShearY', 'DriftY', 'StiffY']
_ss_idx          = {f: i for i, f in enumerate(ss_fields)}
_ss_force_fields = {"ShearX", "ShearY"}
_ss_len_fields   = {"DriftX", "DriftY"}
_ss_stiff_fields = {"StiffX", "StiffY"}

def parse_ss(val, field):
    if val is None or val == "":
        return ""
    if field in _ss_force_fields | _ss_len_fields | _ss_stiff_fields:
        try:
            v = float(val)
            if field in _ss_force_fields: return v * force_to_kip
            if field in _ss_len_fields:   return v * length_to_in
            if field in _ss_stiff_fields: return v * force_to_kip / length_to_in
        except: return val
    return val

ss_rows = []
for r in range(n_ss):
    rec_full = ss_flat[r * ncols_ss:(r + 1) * ncols_ss]
    row = [parse_ss(rec_full[_ss_idx[f]] if f in _ss_idx else None, f) for f in _keep_ss]
    ss_rows.append(row)

last_row_ss = ws.range("CI" + str(ws.cells.last_cell.row)).end("up").row
if last_row_ss >= 4:
    ws.range(f"CI4:CR{last_row_ss}").clear_contents()

ws.range("CI4").value = ss_rows
print(f"Pasted {len(ss_rows)} story stiffness rows into CI4:CR{3 + len(ss_rows)}.")

# ── 17. Base Reactions → DF:DQ ────────────────────────────────────────────────
print("Extracting base reactions...")

br_row2 = ws.range("DF2:DQ2").value
br_row3 = ws.range("DF3:DQ3").value
br_headers = []
for h2, h3 in zip(br_row2, br_row3):
    parts = [str(v).strip() for v in [h2, h3] if v not in (None, "")]
    br_headers.append(" ".join(parts).lower())
print("Base reaction headers:", br_headers)

br_cases = System.Array[System.String](list(sd_cases))
br_combos = System.Array[System.String](LOAD_COMBOS)
SapModel.DatabaseTables.SetLoadCasesSelectedForDisplay(br_cases)
SapModel.DatabaseTables.SetLoadCombinationsSelectedForDisplay(br_combos)

for table_key in ["Base Reactions", "Structure Results - Base Reactions"]:
    ret_br, _, _, br_fields, n_br, br_flat = SapModel.DatabaseTables.GetTableForDisplayArray(
        table_key, _empty_str, "", 0, _empty_str, 0, _empty_str
    )
    if ret_br == 0:
        print(f"  Table key found: {table_key!r}")
        break
    print(f"  Table key {table_key!r}: ret={ret_br}")
else:
    raise RuntimeError("Could not find Base Reactions table.")

br_fields = list(br_fields)
br_flat   = list(br_flat)
ncols_br  = len(br_fields)
print(f"Retrieved {n_br} records. Fields: {br_fields}")

_keep_br          = ['OutputCase', 'CaseType', 'StepType',
                     'FX', 'FY', 'FZ', 'MX', 'MY', 'MZ', 'X', 'Y', 'Z']
_br_idx           = {f: i for i, f in enumerate(br_fields)}
_br_force_fields  = {"FX", "FY", "FZ"}
_br_moment_fields = {"MX", "MY", "MZ"}
_br_coord_fields  = {"X", "Y", "Z"}

def parse_br(val, field):
    if val is None or val == "":
        return ""
    if field in _br_force_fields | _br_moment_fields | _br_coord_fields:
        try:
            v = float(val)
            if field in _br_force_fields:  return v * force_to_kip
            if field in _br_moment_fields: return v * moment_to_kipft
            if field in _br_coord_fields:  return v * length_to_in / 12.0
        except: return val
    return val

br_rows = []
for r in range(n_br):
    rec_full = br_flat[r * ncols_br:(r + 1) * ncols_br]
    row = [parse_br(rec_full[_br_idx[f]] if f in _br_idx else None, f) for f in _keep_br]
    br_rows.append(row)

last_row_br = ws.range("DF" + str(ws.cells.last_cell.row)).end("up").row
if last_row_br >= 4:
    ws.range(f"DF4:DQ{last_row_br}").clear_contents()

ws.range("DF4").value = br_rows
print(f"Pasted {len(br_rows)} base reaction rows into DF4:DQ{3 + len(br_rows)}.")

# ── 18. Clear gap columns that must remain empty ──────────────────────────────
print("Clearing gap columns...")
_gap_cols = ["AV", "BH", "CH", "CS", "CT", "DR", "DS"]
for col in _gap_cols:
    last = ws.range(col + str(ws.cells.last_cell.row)).end("up").row
    if last >= 4:
        ws.range(f"{col}4:{col}{last}").clear_contents()
        print(f"  Cleared {col}4:{col}{last}.")

# ── 19. Update Named Ranges in Name Manager ────────────────────────────────────
print("Updating named ranges...")

_name_updates = {
    "StoryDefinitions":          f"=Data!$A$2:$F${3 + len(story_rows)}",
    "ModalMassRatios":           f"=Data!$H$2:$V${3 + len(modal_rows)}",
    "StoryDrifts":               f"=Data!$X$2:$AH${3 + len(sd_rows)}",
    "DiaphragmMaxOverAvgDrifts": f"=Data!$AJ$2:$AU${3 + len(dma_rows)}",
    "StoryForces":               f"=Data!$AW$2:$BG${3 + len(sf_rows)}",
    "JointDisplacements":        f"=Data!$BI$2:$BT${3 + num}",
    "DiaphragmCMDisplacements":  f"=Data!$BV$2:$CG${3 + len(dcm_rows)}",
    "StoryStiffness":            f"=Data!$CI$2:$CR${3 + len(ss_rows)}",
    "JointDrifts":               f"=Data!$CU$2:$DD${3 + len(drift_rows)}",
    "BaseReactions":             f"=Data!$DF$2:$DQ${3 + len(br_rows)}",
}

for name_obj in wb.names:
    short = name_obj.name.split("!")[-1]   # strip sheet prefix if any
    if short in _name_updates:
        name_obj.refers_to = _name_updates[short]
        print(f"  {short} -> {_name_updates[short]}")

print("Named ranges updated.")
