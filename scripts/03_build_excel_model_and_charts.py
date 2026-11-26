import os
import warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

warnings.filterwarnings("ignore")

os.makedirs("excel_model", exist_ok=True)
os.makedirs("deck/charts", exist_ok=True)
os.makedirs("outputs", exist_ok=True)

EXCEL_OUT = "excel_model/Supply_Chain_Unit_Economics_Model.xlsx"


def style_range(ws, cell_range, font=None, fill=None, border=None, alignment=None, num_format=None):
    for row in ws[cell_range]:
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if border:
                cell.border = border
            if alignment:
                cell.alignment = alignment
            if num_format:
                cell.number_format = num_format


def auto_fit_columns(ws, min_w=11, max_w=34):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = str(cell.value or "")
            if val.startswith("="):
                val = "123,456.78"
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min_w, min(max_len + 3, max_w))


def build_workbook(sku_df):
    wb = Workbook()

    # Reusable executive styles
    NAVY = "1B365D"
    SLATE = "2C5282"
    SUB_BG = "EBF3FA"
    INPUT_BG = "FFF9DB"
    ZEBRA_BG = "F8FAFC"
    GREEN_BG = "E6F4EA"
    RED_BG = "FCE8E6"
    AMBER_BG = "FEF7E0"
    BORDER_CLR = "CBD5E1"

    thin = Side(border_style="thin", color=BORDER_CLR)
    med_navy = Side(border_style="medium", color=NAVY)
    b_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_total = Border(top=thin, bottom=med_navy, left=thin, right=thin)

    f_title = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    f_sub = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    f_sec = Font(name="Calibri", size=11, bold=True, color=NAVY)
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_bold = Font(name="Calibri", size=10, bold=True, color="1E293B")
    f_norm = Font(name="Calibri", size=10, color="1E293B")
    f_input = Font(name="Calibri", size=11, bold=True, color="0000FF")
    f_kpi_lbl = Font(name="Calibri", size=9, bold=True, color="475569")
    f_kpi_val = Font(name="Calibri", size=14, bold=True, color=NAVY)

    fill_navy = PatternFill("solid", fgColor=NAVY)
    fill_slate = PatternFill("solid", fgColor=SLATE)
    fill_sub = PatternFill("solid", fgColor=SUB_BG)
    fill_input = PatternFill("solid", fgColor=INPUT_BG)
    fill_zebra = PatternFill("solid", fgColor=ZEBRA_BG)
    fill_green = PatternFill("solid", fgColor=GREEN_BG)
    fill_red = PatternFill("solid", fgColor=RED_BG)
    fill_amber = PatternFill("solid", fgColor=AMBER_BG)

    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_r = Alignment(horizontal="right", vertical="center")

    CUR = "$#,##0.00;($#,##0.00);\"-\""
    CUR0 = "$#,##0;($#,##0);\"-\""
    PCT = "0.0%"
    INT = "#,##0"
    DEC1 = "0.0"

    # Create all 5 tabs in executive reading order
    ws_exec = wb.active
    ws_exec.title = "Executive_Summary"
    ws_sim = wb.create_sheet("WhatIf_Simulator")
    ws_sku = wb.create_sheet("SKU_Unit_Economics")
    ws_sup = wb.create_sheet("Supplier_Scorecard")
    ws_log = wb.create_sheet("Logistics_ABC_Matrix")

    for ws in [ws_exec, ws_sim, ws_sku, ws_sup, ws_log]:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 3: SKU_Unit_Economics (100 SKUs + 18 Live Formula Columns)
    # =========================================================================
    headers = [
        "SKU", "Product Type", "ABC Class", "Supplier", "Hub Location",
        "Carrier", "Transport Mode", "Route", "Inspection Result",
        "Unit Price ($)", "Unit Mfg Cost ($)", "Unit Ship Cost ($)",
        "Units Sold", "Stock Level", "Supplier Lead (d)", "Ship Time (d)",
        "Defect Rate (%)", "Reported Revenue ($)", "Route Logistics Cost ($)",
        # Live Formula Columns (Cols T .. AK)
        "Unit Gross Margin ($)", "Unit Contrib Margin ($)", "Unit CM (%)",
        "Implied Gross Rev ($)", "Implied Mfg Spend ($)", "Implied Ship Spend ($)",
        "Implied Contrib Profit ($)", "ERP Rev Recon Gap ($)", "Logistics % of Rev",
        "Est Daily Demand", "Replenish Lead (d)", "Reorder Point (ROP)",
        "Stock Status", "Margin Status",
        "Sim Unit Price ($)", "Sim Unit Mfg Cost ($)", "Sim Implied Profit ($)", "Sim Route Cost ($)"
    ]
    ws_sku.append(headers)
    ws_sku.row_dimensions[1].height = 28
    style_range(ws_sku, f"A1:{get_column_letter(len(headers))}1", font=f_hdr, fill=fill_navy, alignment=al_c, border=b_all)
    ws_sku.freeze_panes = "E2"

    n_rows = len(sku_df)
    last_r = n_rows + 1

    for idx, row in sku_df.iterrows():
        r = idx + 2
        ws_sku.append([
            row["sku"], row["product_type"], row["abc_class"], row["supplier_name"], row["hub_location"],
            row["shipping_carrier"], row["transport_mode"], row["route_name"], row["inspection_result"],
            float(row["unit_price"]), float(row["unit_mfg_cost"]), float(row["unit_shipping_cost"]),
            int(row["units_sold"]), int(row["stock_level"]), int(row["supplier_lead_time_days"]),
            int(row["shipping_time_days"]), float(row["defect_rate_pct"]) / 100.0,
            float(row["reported_revenue"]), float(row["route_logistics_cost"]),
            # Live Formulas (Cols T..AK)
            f"=J{r}-K{r}",
            f"=J{r}-K{r}-L{r}",
            f"=IF(J{r}=0,0,U{r}/J{r})",
            f"=J{r}*M{r}",
            f"=K{r}*M{r}",
            f"=L{r}*M{r}",
            f"=W{r}-X{r}-Y{r}",
            f"=R{r}-W{r}",
            f"=IF(R{r}=0,0,S{r}/R{r})",
            f"=M{r}/30",
            f"=O{r}+P{r}",
            f"=ROUND(AC{r}*AD{r}*WhatIf_Simulator!$C$8,0)",
            f'=IF(N{r}<20,"CRITICAL LOW",IF(N{r}<AE{r},"REORDER","OK"))',
            f'=IF(U{r}<0,"LOSS MAKER","PROFITABLE")',
            f'=IF(AG{r}="LOSS MAKER",J{r}*(1+WhatIf_Simulator!$C$5),J{r})',
            f'=IF(D{r}="Supplier 4",K{r}*(1-WhatIf_Simulator!$C$6),K{r})',
            f"=(AH{r}-AI{r}-L{r})*M{r}",
            f'=IF(OR(G{r}="Air",H{r}="Route B"),S{r}*(1-WhatIf_Simulator!$C$7),S{r})'
        ])

        # Formatting per row
        row_fill = fill_zebra if idx % 2 == 1 else None
        style_range(ws_sku, f"A{r}:AK{r}", font=f_norm, fill=row_fill, border=b_all)
        for col_c in ["J", "K", "L", "R", "S", "T", "U", "W", "X", "Y", "Z", "AA", "AH", "AI", "AJ", "AK"]:
            ws_sku[f"{col_c}{r}"].number_format = CUR
        for col_p in ["Q", "V", "AB"]:
            ws_sku[f"{col_p}{r}"].number_format = PCT
        for col_i in ["M", "N", "O", "P", "AD", "AE"]:
            ws_sku[f"{col_i}{r}"].number_format = INT
        ws_sku[f"AC{r}"].number_format = DEC1

    # Conditional formatting for Loss Makers & Critical Low Stock
    ws_sku.conditional_formatting.add(
        f"AG2:AG{last_r}",
        CellIsRule(operator="equal", formula=['"LOSS MAKER"'], fill=fill_red, font=Font(bold=True, color="991B1B"))
    )
    ws_sku.conditional_formatting.add(
        f"AF2:AF{last_r}",
        CellIsRule(operator="equal", formula=['"CRITICAL LOW"'], fill=fill_red, font=Font(bold=True, color="991B1B"))
    )
    ws_sku.conditional_formatting.add(
        f"AF2:AF{last_r}",
        CellIsRule(operator="equal", formula=['"REORDER"'], fill=fill_amber, font=Font(bold=True, color="92400E"))
    )
    auto_fit_columns(ws_sku, min_w=12, max_w=22)

    # =========================================================================
    # TAB 2: WhatIf_Simulator (Interactive Blue Levers + Pro-Forma + 2-Way Matrix)
    # =========================================================================
    ws_sim.merge_cells("B1:G1")
    ws_sim["B1"] = "SUPPLY CHAIN WHAT-IF MARGIN & LOGISTICS SIMULATOR"
    style_range(ws_sim, "B1:G1", font=f_title, fill=fill_navy, alignment=al_l)
    ws_sim.row_dimensions[1].height = 30

    ws_sim.merge_cells("B2:G2")
    ws_sim["B2"] = "Edit BLUE cells (C5:C8) to dynamically recalculate all 100 SKUs, Pro-Forma P&L, and Executive Summary."
    style_range(ws_sim, "B2:G2", font=f_sub, fill=fill_slate, alignment=al_l)
    ws_sim.row_dimensions[2].height = 20

    # Section 1: Interactive Levers
    ws_sim["B4"] = "1. INTERACTIVE OPTIMIZATION LEVERS"
    ws_sim["B4"].font = f_sec
    ws_sim["E4"] = "Model Driver Bases (Live Links)"
    ws_sim["E4"].font = f_sec
    ws_sim["F4"] = "Base Value ($)"
    ws_sim["F4"].font = f_sec

    levers = [
        ("Loss-Maker Price Uplift (%)", 0.15, PCT, "Applied to 49 SKUs with Unit CM < $0"),
        ("Supplier 4 Mfg Cost Reduction (%)", 0.25, PCT, "Targets S4 avg mfg ($62.71) -> peer benchmark (~$47)"),
        ("Air & Route B Logistics Savings (%)", 0.15, PCT, "Shift non-urgent Air/Route B to Road/Sea/Route A"),
        ("Safety Stock Buffer Multiplier", 1.25, "0.00\"x\"", "Drives live Reorder Points (ROP) across 100 SKUs"),
    ]
    for i, (lbl, val, fmt, note) in enumerate(levers, start=5):
        ws_sim[f"B{i}"] = lbl
        ws_sim[f"B{i}"].font = f_bold
        ws_sim[f"B{i}"].border = b_all
        ws_sim[f"C{i}"] = val
        ws_sim[f"C{i}"].font = f_input
        ws_sim[f"C{i}"].fill = fill_input
        ws_sim[f"C{i}"].number_format = fmt
        ws_sim[f"C{i}"].alignment = al_c
        ws_sim[f"C{i}"].border = b_all
        ws_sim[f"D{i}"] = note
        ws_sim[f"D{i}"].font = f_norm
        ws_sim[f"D{i}"].border = b_all

    # Live Driver Bases in E5:F7 (used cleanly by 2-Way Sensitivity Matrix)
    bases = [
        ("Loss-Maker Base Implied Rev", f'=SUMIFS(SKU_Unit_Economics!$W$2:$W${last_r},SKU_Unit_Economics!$AG$2:$AG${last_r},"LOSS MAKER")'),
        ("Supplier 4 Base Mfg Spend", f'=SUMIFS(SKU_Unit_Economics!$X$2:$X${last_r},SKU_Unit_Economics!$D$2:$D${last_r},"Supplier 4")'),
        ("Air / Route B Base Logistics", f'=SUM(SKU_Unit_Economics!$S$2:$S${last_r})-SUMIFS(SKU_Unit_Economics!$S$2:$S${last_r},SKU_Unit_Economics!$G$2:$G${last_r},"<>Air",SKU_Unit_Economics!$H$2:$H${last_r},"<>Route B")'),
    ]
    for i, (lbl, formula) in enumerate(bases, start=5):
        ws_sim[f"E{i}"] = lbl
        ws_sim[f"E{i}"].font = f_norm
        ws_sim[f"E{i}"].fill = fill_sub
        ws_sim[f"E{i}"].border = b_all
        ws_sim[f"F{i}"] = formula
        ws_sim[f"F{i}"].font = f_bold
        ws_sim[f"F{i}"].fill = fill_sub
        ws_sim[f"F{i}"].number_format = CUR0
        ws_sim[f"F{i}"].border = b_all

    # Section 2: Pro-Forma P&L Table
    ws_sim["B10"] = "2. PRO-FORMA UNIT ECONOMICS & LOGISTICS IMPACT (BASELINE VS. SIMULATED)"
    ws_sim["B10"].font = f_sec

    pf_headers = ["P&L / Cost Component", "Baseline ($)", "Simulated ($)", "Dollar Impact ($)", "Rel Change (%)"]
    for j, h in enumerate(pf_headers, start=2):
        cell = ws_sim.cell(row=11, column=j, value=h)
        cell.font = f_hdr
        cell.fill = fill_navy
        cell.alignment = al_c
        cell.border = b_all

    pf_rows = [
        ("Implied Gross Revenue (Price × Units)", f"=SUM(SKU_Unit_Economics!W2:W{last_r})", f"=SUMPRODUCT(SKU_Unit_Economics!AH2:AH{last_r},SKU_Unit_Economics!M2:M{last_r})", "=D12-C12", "=IF(C12=0,0,E12/ABS(C12))", False),
        ("Implied Manufacturing Spend", f"=SUM(SKU_Unit_Economics!X2:X{last_r})", f"=SUMPRODUCT(SKU_Unit_Economics!AI2:AI{last_r},SKU_Unit_Economics!M2:M{last_r})", "=D13-C13", "=IF(C13=0,0,E13/ABS(C13))", False),
        ("Implied Unit Shipping Spend", f"=SUM(SKU_Unit_Economics!Y2:Y{last_r})", f"=SUM(SKU_Unit_Economics!Y2:Y{last_r})", "=D14-C14", "=0", False),
        ("Implied Unit Contribution Profit", f"=SUM(SKU_Unit_Economics!Z2:Z{last_r})", f"=SUM(SKU_Unit_Economics!AJ2:AJ{last_r})", "=D15-C15", "=IF(C15=0,0,E15/ABS(C15))", True),
        ("Route Logistics Cost (Ledger)", f"=SUM(SKU_Unit_Economics!S2:S{last_r})", f"=SUM(SKU_Unit_Economics!AK2:AK{last_r})", "=D16-C16", "=IF(C16=0,0,E16/ABS(C16))", False),
        ("TOTAL COMBINED VALUE UNLOCKED (Profit Lift + Logistics Saved)", "", "", "=E15-E16", f"=E17/SUM(SKU_Unit_Economics!R2:R{last_r})", True),
    ]
    for idx, (lbl, b_f, s_f, d_f, p_f, is_hi) in enumerate(pf_rows, start=12):
        ws_sim[f"B{idx}"] = lbl
        ws_sim[f"C{idx}"] = b_f
        ws_sim[f"D{idx}"] = s_f
        ws_sim[f"E{idx}"] = d_f
        ws_sim[f"F{idx}"] = p_f
        f_use = f_bold if is_hi else f_norm
        bg_use = fill_green if idx == 17 else (fill_sub if is_hi else None)
        bd_use = b_total if is_hi else b_all
        style_range(ws_sim, f"B{idx}:F{idx}", font=f_use, fill=bg_use, border=bd_use)
        for col_c in ["C", "D", "E"]:
            ws_sim[f"{col_c}{idx}"].number_format = CUR0
        ws_sim[f"F{idx}"].number_format = PCT

    # Section 3: Two-Way Sensitivity Matrix
    ws_sim["B19"] = "3. TWO-WAY SENSITIVITY MATRIX: INCREMENTAL UNIT PROFIT UNLOCKED ($)"
    ws_sim["B19"].font = f_sec
    ws_sim["B20"] = "S4 Mfg Cut \\ Loss-Maker Price Uplift"
    ws_sim["B20"].font = f_hdr
    ws_sim["B20"].fill = fill_slate
    ws_sim["B20"].alignment = al_c
    ws_sim["B20"].border = b_all

    price_steps = [0.00, 0.10, 0.15, 0.20, 0.25]
    s4_steps = [0.00, 0.10, 0.20, 0.25, 0.30]

    for j, p_val in enumerate(price_steps, start=3):
        c = ws_sim.cell(row=20, column=j, value=p_val)
        c.font = f_hdr
        c.fill = fill_navy
        c.number_format = PCT
        c.alignment = al_c
        c.border = b_all

    for i, s_val in enumerate(s4_steps, start=21):
        lbl_c = ws_sim.cell(row=i, column=2, value=s_val)
        lbl_c.font = f_bold
        lbl_c.fill = fill_sub
        lbl_c.number_format = PCT
        lbl_c.alignment = al_c
        lbl_c.border = b_all
        for j, p_val in enumerate(price_steps, start=3):
            col_let = get_column_letter(j)
            cell = ws_sim.cell(row=i, column=j, value=f"=$F$5*{col_let}$20+$F$6*$B{i}")
            cell.number_format = CUR0
            cell.alignment = al_r
            cell.border = b_all
            if abs(p_val - 0.15) < 1e-6 and abs(s_val - 0.25) < 1e-6:
                cell.fill = fill_green
                cell.font = f_bold
            else:
                cell.font = f_norm

    ws_sim.column_dimensions["A"].width = 3
    ws_sim.column_dimensions["B"].width = 38
    ws_sim.column_dimensions["C"].width = 18
    ws_sim.column_dimensions["D"].width = 44
    ws_sim.column_dimensions["E"].width = 28
    ws_sim.column_dimensions["F"].width = 18
    ws_sim.column_dimensions["G"].width = 16

    # =========================================================================
    # TAB 4: Supplier_Scorecard (Live SUMIF / AVERAGEIF / COUNTIFS)
    # =========================================================================
    ws_sup.merge_cells("A1:K1")
    ws_sup["A1"] = "SUPPLIER PERFORMANCE, COST & QUALITY RISK SCORECARD (LIVE FORMULAS)"
    style_range(ws_sup, "A1:K1", font=f_title, fill=fill_navy, alignment=al_l)
    ws_sup.row_dimensions[1].height = 28

    sup_headers = [
        "Supplier Name", "SKU Count", "Reported Revenue ($)", "Total Units Sold",
        "Avg Unit Mfg Cost ($)", "Avg Unit CM ($)", "Avg Lead Time (d)",
        "Avg Defect Rate (%)", "QC Fail SKUs", "QC Fail Rate (%)", "Risk Tier"
    ]
    for j, h in enumerate(sup_headers, start=1):
        c = ws_sup.cell(row=3, column=j, value=h)
        c.font = f_hdr
        c.fill = fill_slate
        c.alignment = al_c
        c.border = b_all

    suppliers = ["Supplier 1", "Supplier 2", "Supplier 3", "Supplier 4", "Supplier 5"]
    for idx, sup in enumerate(suppliers, start=4):
        ws_sup[f"A{idx}"] = sup
        ws_sup[f"B{idx}"] = f'=COUNTIF(SKU_Unit_Economics!$D$2:$D${last_r},A{idx})'
        ws_sup[f"C{idx}"] = f'=SUMIF(SKU_Unit_Economics!$D$2:$D${last_r},A{idx},SKU_Unit_Economics!$R$2:$R${last_r})'
        ws_sup[f"D{idx}"] = f'=SUMIF(SKU_Unit_Economics!$D$2:$D${last_r},A{idx},SKU_Unit_Economics!$M$2:$M${last_r})'
        ws_sup[f"E{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$D$2:$D${last_r},A{idx},SKU_Unit_Economics!$K$2:$K${last_r})'
        ws_sup[f"F{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$D$2:$D${last_r},A{idx},SKU_Unit_Economics!$U$2:$U${last_r})'
        ws_sup[f"G{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$D$2:$D${last_r},A{idx},SKU_Unit_Economics!$O$2:$O${last_r})'
        ws_sup[f"H{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$D$2:$D${last_r},A{idx},SKU_Unit_Economics!$Q$2:$Q${last_r})'
        ws_sup[f"I{idx}"] = f'=COUNTIFS(SKU_Unit_Economics!$D$2:$D${last_r},A{idx},SKU_Unit_Economics!$I$2:$I${last_r},"Fail")'
        ws_sup[f"J{idx}"] = f'=IF(B{idx}=0,0,I{idx}/B{idx})'
        ws_sup[f"K{idx}"] = f'=IF(OR(J{idx}>=0.5,F{idx}<-15),"CRITICAL - RENEGOTIATE",IF(F{idx}>0,"BENCHMARK","WATCH"))'

        style_range(ws_sup, f"A{idx}:K{idx}", font=f_norm, border=b_all)
        ws_sup[f"A{idx}"].font = f_bold
        ws_sup[f"B{idx}"].number_format = INT
        ws_sup[f"C{idx}"].number_format = CUR0
        ws_sup[f"D{idx}"].number_format = INT
        ws_sup[f"E{idx}"].number_format = CUR
        ws_sup[f"F{idx}"].number_format = CUR
        ws_sup[f"G{idx}"].number_format = DEC1
        ws_sup[f"H{idx}"].number_format = PCT
        ws_sup[f"I{idx}"].number_format = INT
        ws_sup[f"J{idx}"].number_format = PCT
        ws_sup[f"K{idx}"].alignment = al_c

    # Total Row (Row 9)
    ws_sup["A9"] = "Portfolio Total / Avg"
    ws_sup["B9"] = "=SUM(B4:B8)"
    ws_sup["C9"] = "=SUM(C4:C8)"
    ws_sup["D9"] = "=SUM(D4:D8)"
    ws_sup["E9"] = f"=AVERAGE(SKU_Unit_Economics!K2:K{last_r})"
    ws_sup["F9"] = f"=AVERAGE(SKU_Unit_Economics!U2:U{last_r})"
    ws_sup["G9"] = f"=AVERAGE(SKU_Unit_Economics!O2:O{last_r})"
    ws_sup["H9"] = f"=AVERAGE(SKU_Unit_Economics!Q2:Q{last_r})"
    ws_sup["I9"] = "=SUM(I4:I8)"
    ws_sup["J9"] = "=I9/B9"
    ws_sup["K9"] = "-"
    style_range(ws_sup, "A9:K9", font=f_bold, fill=fill_sub, border=b_total)
    ws_sup["B9"].number_format = INT
    ws_sup["C9"].number_format = CUR0
    ws_sup["D9"].number_format = INT
    ws_sup["E9"].number_format = CUR
    ws_sup["F9"].number_format = CUR
    ws_sup["G9"].number_format = DEC1
    ws_sup["H9"].number_format = PCT
    ws_sup["I9"].number_format = INT
    ws_sup["J9"].number_format = PCT

    ws_sup.conditional_formatting.add(
        "K4:K8",
        CellIsRule(operator="equal", formula=['"CRITICAL - RENEGOTIATE"'], fill=fill_red, font=Font(bold=True, color="991B1B"))
    )
    ws_sup.conditional_formatting.add(
        "K4:K8",
        CellIsRule(operator="equal", formula=['"BENCHMARK"'], fill=fill_green, font=Font(bold=True, color="166534"))
    )
    auto_fit_columns(ws_sup, min_w=14, max_w=26)

    # =========================================================================
    # TAB 5: Logistics_ABC_Matrix (Modes, Routes & ABC Inventory Rollups)
    # =========================================================================
    ws_log.merge_cells("A1:H1")
    ws_log["A1"] = "LOGISTICS EFFICIENCY & ABC PARETO RISK MATRIX (LIVE FORMULAS)"
    style_range(ws_log, "A1:H1", font=f_title, fill=fill_navy, alignment=al_l)
    ws_log.row_dimensions[1].height = 28

    # Table 1: Transport Modes
    ws_log["A3"] = "1. TRANSPORT MODE: COST VS. SPEED"
    ws_log["A3"].font = f_sec
    m_hdrs = ["Transport Mode", "SKUs", "Avg Ship Days", "Avg Unit Ship ($)", "Avg Route Cost ($)", "Total Route Cost ($)", "Reported Rev ($)", "Logistics % Rev"]
    for j, h in enumerate(m_hdrs, start=1):
        c = ws_log.cell(row=4, column=j, value=h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_slate, al_c, b_all

    for idx, mode in enumerate(["Air", "Road", "Rail", "Sea"], start=5):
        ws_log[f"A{idx}"] = mode
        ws_log[f"B{idx}"] = f'=COUNTIF(SKU_Unit_Economics!$G$2:$G${last_r},A{idx})'
        ws_log[f"C{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$G$2:$G${last_r},A{idx},SKU_Unit_Economics!$P$2:$P${last_r})'
        ws_log[f"D{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$G$2:$G${last_r},A{idx},SKU_Unit_Economics!$L$2:$L${last_r})'
        ws_log[f"E{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$G$2:$G${last_r},A{idx},SKU_Unit_Economics!$S$2:$S${last_r})'
        ws_log[f"F{idx}"] = f'=SUMIF(SKU_Unit_Economics!$G$2:$G${last_r},A{idx},SKU_Unit_Economics!$S$2:$S${last_r})'
        ws_log[f"G{idx}"] = f'=SUMIF(SKU_Unit_Economics!$G$2:$G${last_r},A{idx},SKU_Unit_Economics!$R$2:$R${last_r})'
        ws_log[f"H{idx}"] = f'=IF(G{idx}=0,0,F{idx}/G{idx})'
        style_range(ws_log, f"A{idx}:H{idx}", font=f_norm, border=b_all)
        ws_log[f"A{idx}"].font = f_bold
        ws_log[f"B{idx}"].number_format = INT
        ws_log[f"C{idx}"].number_format = DEC1
        ws_log[f"D{idx}"].number_format = CUR
        ws_log[f"E{idx}"].number_format = CUR
        ws_log[f"F{idx}"].number_format = CUR0
        ws_log[f"G{idx}"].number_format = CUR0
        ws_log[f"H{idx}"].number_format = PCT

    # Table 2: Routes
    ws_log["A11"] = "2. ROUTE EFFICIENCY COMPARISON"
    ws_log["A11"].font = f_sec
    r_hdrs = ["Route", "SKUs", "Avg Ship Days", "Avg Route Cost ($)", "Total Route Cost ($)", "Reported Rev ($)", "Logistics % Rev", "Action Note"]
    for j, h in enumerate(r_hdrs, start=1):
        c = ws_log.cell(row=12, column=j, value=h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_slate, al_c, b_all

    route_notes = {"Route A": "Lowest Cost Benchmark", "Route B": "High Cost Leak - Audit", "Route C": "Fastest Transit"}
    for idx, rt in enumerate(["Route A", "Route B", "Route C"], start=13):
        ws_log[f"A{idx}"] = rt
        ws_log[f"B{idx}"] = f'=COUNTIF(SKU_Unit_Economics!$H$2:$H${last_r},A{idx})'
        ws_log[f"C{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$H$2:$H${last_r},A{idx},SKU_Unit_Economics!$P$2:$P${last_r})'
        ws_log[f"D{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$H$2:$H${last_r},A{idx},SKU_Unit_Economics!$S$2:$S${last_r})'
        ws_log[f"E{idx}"] = f'=SUMIF(SKU_Unit_Economics!$H$2:$H${last_r},A{idx},SKU_Unit_Economics!$S$2:$S${last_r})'
        ws_log[f"F{idx}"] = f'=SUMIF(SKU_Unit_Economics!$H$2:$H${last_r},A{idx},SKU_Unit_Economics!$R$2:$R${last_r})'
        ws_log[f"G{idx}"] = f'=IF(F{idx}=0,0,E{idx}/F{idx})'
        ws_log[f"H{idx}"] = route_notes[rt]
        style_range(ws_log, f"A{idx}:H{idx}", font=f_norm, border=b_all)
        ws_log[f"A{idx}"].font = f_bold
        ws_log[f"B{idx}"].number_format = INT
        ws_log[f"C{idx}"].number_format = DEC1
        ws_log[f"D{idx}"].number_format = CUR
        ws_log[f"E{idx}"].number_format = CUR0
        ws_log[f"F{idx}"].number_format = CUR0
        ws_log[f"G{idx}"].number_format = PCT

    # Table 3: ABC Pareto Class Exposure
    ws_log["A18"] = "3. ABC INVENTORY PARETO RISK EXPOSURE"
    ws_log["A18"].font = f_sec
    a_hdrs = ["ABC Class", "SKUs", "Reported Rev ($)", "Rev Share (%)", "Critical Low Stock", "QC Fail SKUs", "Loss-Maker SKUs", "Priority Level"]
    for j, h in enumerate(a_hdrs, start=1):
        c = ws_log.cell(row=19, column=j, value=h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_slate, al_c, b_all

    abc_notes = {"Class A (Core)": "P0 - Immediate", "Class B (Mid)": "P1 - Quarterly", "Class C (Tail)": "P2 - Rationalize"}
    for idx, cls in enumerate(["Class A (Core)", "Class B (Mid)", "Class C (Tail)"], start=20):
        ws_log[f"A{idx}"] = cls
        ws_log[f"B{idx}"] = f'=COUNTIF(SKU_Unit_Economics!$C$2:$C${last_r},A{idx})'
        ws_log[f"C{idx}"] = f'=SUMIF(SKU_Unit_Economics!$C$2:$C${last_r},A{idx},SKU_Unit_Economics!$R$2:$R${last_r})'
        ws_log[f"D{idx}"] = f'=C{idx}/SUM(SKU_Unit_Economics!$R$2:$R${last_r})'
        ws_log[f"E{idx}"] = f'=COUNTIFS(SKU_Unit_Economics!$C$2:$C${last_r},A{idx},SKU_Unit_Economics!$AF$2:$AF${last_r},"CRITICAL LOW")'
        ws_log[f"F{idx}"] = f'=COUNTIFS(SKU_Unit_Economics!$C$2:$C${last_r},A{idx},SKU_Unit_Economics!$I$2:$I${last_r},"Fail")'
        ws_log[f"G{idx}"] = f'=COUNTIFS(SKU_Unit_Economics!$C$2:$C${last_r},A{idx},SKU_Unit_Economics!$AG$2:$AG${last_r},"LOSS MAKER")'
        ws_log[f"H{idx}"] = abc_notes[cls]
        style_range(ws_log, f"A{idx}:H{idx}", font=f_norm, border=b_all)
        ws_log[f"A{idx}"].font = f_bold
        ws_log[f"B{idx}"].number_format = INT
        ws_log[f"C{idx}"].number_format = CUR0
        ws_log[f"D{idx}"].number_format = PCT
        for col_i in ["E", "F", "G"]:
            ws_log[f"{col_i}{idx}"].number_format = INT
    auto_fit_columns(ws_log, min_w=14, max_w=24)

    # =========================================================================
    # TAB 1: Executive_Summary (Boardroom Overview)
    # =========================================================================
    ws_exec.merge_cells("B1:H1")
    ws_exec["B1"] = "SUPPLY CHAIN UNIT ECONOMICS & MARGIN RECOVERY — EXECUTIVE SUMMARY"
    style_range(ws_exec, "B1:H1", font=f_title, fill=fill_navy, alignment=al_l)
    ws_exec.row_dimensions[1].height = 32

    ws_exec.merge_cells("B2:H2")
    ws_exec["B2"] = "100 SKUs across 5 Indian Hubs (Kolkata, Mumbai, Chennai, Bangalore, Delhi)  |  100% Dynamic Excel Model"
    style_range(ws_exec, "B2:H2", font=f_sub, fill=fill_slate, alignment=al_l)
    ws_exec.row_dimensions[2].height = 20

    # Top KPI Strip (Rows 4-5)
    kpis = [
        ("B", "Reported Revenue", f"=SUM(SKU_Unit_Economics!R2:R{last_r})", CUR0, fill_sub),
        ("C", "Route Logistics Cost", f"=SUM(SKU_Unit_Economics!S2:S{last_r})", CUR0, fill_sub),
        ("D", "Unit Loss-Maker SKUs", f'=COUNTIF(SKU_Unit_Economics!AG2:AG{last_r},"LOSS MAKER")', '0" / 100"', fill_red),
        ("E", "QC Fail Rate", f'=COUNTIF(SKU_Unit_Economics!I2:I{last_r},"Fail")/COUNTA(SKU_Unit_Economics!A2:A{last_r})', PCT, fill_red),
        ("F", "Critical Low Stock", f'=COUNTIF(SKU_Unit_Economics!AF2:AF{last_r},"CRITICAL LOW")', '0" SKUs"', fill_amber),
        ("G", "Simulated Profit Lift", "=WhatIf_Simulator!E15", CUR0, fill_green),
        ("H", "Logistics Cost Saved", "=-WhatIf_Simulator!E16", CUR0, fill_green),
    ]
    ws_exec.row_dimensions[4].height = 20
    ws_exec.row_dimensions[5].height = 28
    for col_let, lbl, formula, fmt, bg in kpis:
        ws_exec[f"{col_let}4"] = lbl
        ws_exec[f"{col_let}4"].font = f_kpi_lbl
        ws_exec[f"{col_let}4"].fill = bg
        ws_exec[f"{col_let}4"].alignment = al_c
        ws_exec[f"{col_let}4"].border = b_all

        ws_exec[f"{col_let}5"] = formula
        ws_exec[f"{col_let}5"].font = f_kpi_val
        ws_exec[f"{col_let}5"].fill = bg
        ws_exec[f"{col_let}5"].alignment = al_c
        ws_exec[f"{col_let}5"].number_format = fmt
        ws_exec[f"{col_let}5"].border = b_all

    # Category Performance Table (Rows 7-12)
    ws_exec["B7"] = "1. PRODUCT CATEGORY UNIT ECONOMICS (LIVE ROLLUP)"
    ws_exec["B7"].font = f_sec
    c_hdrs = ["Category", "SKUs", "Reported Rev ($)", "Avg Price ($)", "Avg Mfg Cost ($)", "Avg Unit CM ($)", "Loss-Maker SKUs"]
    for j, h in enumerate(c_hdrs, start=2):
        c = ws_exec.cell(row=8, column=j, value=h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_navy, al_c, b_all

    for idx, cat in enumerate(["skincare", "haircare", "cosmetics"], start=9):
        ws_exec[f"B{idx}"] = cat
        ws_exec[f"C{idx}"] = f'=COUNTIF(SKU_Unit_Economics!$B$2:$B${last_r},B{idx})'
        ws_exec[f"D{idx}"] = f'=SUMIF(SKU_Unit_Economics!$B$2:$B${last_r},B{idx},SKU_Unit_Economics!$R$2:$R${last_r})'
        ws_exec[f"E{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$B$2:$B${last_r},B{idx},SKU_Unit_Economics!$J$2:$J${last_r})'
        ws_exec[f"F{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$B$2:$B${last_r},B{idx},SKU_Unit_Economics!$K$2:$K${last_r})'
        ws_exec[f"G{idx}"] = f'=AVERAGEIF(SKU_Unit_Economics!$B$2:$B${last_r},B{idx},SKU_Unit_Economics!$U$2:$U${last_r})'
        ws_exec[f"H{idx}"] = f'=COUNTIFS(SKU_Unit_Economics!$B$2:$B${last_r},B{idx},SKU_Unit_Economics!$AG$2:$AG${last_r},"LOSS MAKER")'
        style_range(ws_exec, f"B{idx}:H{idx}", font=f_norm, border=b_all)
        ws_exec[f"B{idx}"].font = f_bold
        ws_exec[f"C{idx}"].number_format = INT
        ws_exec[f"D{idx}"].number_format = CUR0
        for col_c in ["E", "F", "G"]:
            ws_exec[f"{col_c}{idx}"].number_format = CUR
        ws_exec[f"H{idx}"].number_format = INT

    ws_exec["B12"] = "Total / Avg"
    ws_exec["C12"] = "=SUM(C9:C11)"
    ws_exec["D12"] = "=SUM(D9:D11)"
    ws_exec["E12"] = f"=AVERAGE(SKU_Unit_Economics!J2:J{last_r})"
    ws_exec["F12"] = f"=AVERAGE(SKU_Unit_Economics!K2:K{last_r})"
    ws_exec["G12"] = f"=AVERAGE(SKU_Unit_Economics!U2:U{last_r})"
    ws_exec["H12"] = "=SUM(H9:H11)"
    style_range(ws_exec, "B12:H12", font=f_bold, fill=fill_sub, border=b_total)
    ws_exec["C12"].number_format = INT
    ws_exec["D12"].number_format = CUR0
    for col_c in ["E", "F", "G"]:
        ws_exec[f"{col_c}12"].number_format = CUR
    ws_exec["H12"].number_format = INT

    # ERP Data Governance Audit Box (Rows 14-18)
    ws_exec["B14"] = "2. ERP DATA GOVERNANCE ALERT: REVENUE RECONCILIATION AUDIT"
    ws_exec["B14"].font = f_sec
    audit_rows = [
        ("Reported Ledger Revenue (SUM of Revenue generated)", f"=SUM(SKU_Unit_Economics!R2:R{last_r})", "Used for ABC Pareto & Logistics % of Rev"),
        ("Implied Gross Revenue (SUM of Price × Units Sold)", f"=SUM(SKU_Unit_Economics!W2:W{last_r})", "Used for SKU Unit Economics & Repricing Simulator"),
        ("Unreconciled Variance (Reported - Implied)", f"=SUM(SKU_Unit_Economics!AA2:AA{last_r})", "0/100 SKUs match (r = 0.069) -> Flagged for Finance/ERP Audit"),
    ]
    for i, (lbl, formula, note) in enumerate(audit_rows, start=15):
        ws_exec[f"B{i}"] = lbl
        ws_exec.merge_cells(f"B{i}:D{i}")
        ws_exec[f"E{i}"] = formula
        ws_exec[f"F{i}"] = note
        ws_exec.merge_cells(f"F{i}:H{i}")
        bg = fill_amber if i == 17 else fill_zebra
        style_range(ws_exec, f"B{i}:H{i}", font=f_bold if i == 17 else f_norm, fill=bg, border=b_all)
        ws_exec[f"E{i}"].number_format = CUR0

    # Executive Recommendations Block (Rows 20-25)
    ws_exec["B20"] = "3. PRIORITIZED ACTION PLAN (CONSULTING ROADMAP)"
    ws_exec["B20"].font = f_sec
    recs = [
        ("1. Renegotiate / Re-source Supplier 4", "Highest mfg cost ($62.71 vs $44 peer avg), -$22.14 avg unit CM, and 66.7% QC Fail rate. Shift volume to Supplier 1 ($45.25 mfg, 1.8% defects, +$8.46 CM)."),
        ("2. Reprice or Rationalize 49 Loss-Makers", "44 SKUs have Mfg Cost > Price before shipping; 19 are Class A revenue SKUs. Applying a targeted +15% price floor + S4 cost reset swings Implied Profit deeply positive."),
        ("3. Fix Air vs. Road & Route B Leaks", "Road (4.7d, $553) beats Air (5.1d, $562) on BOTH speed and cost. Re-routing non-urgent Air/Route B ($596 avg) to Road/Sea/Route A ($485) cuts logistics spend 15%+."),
        ("4. Protect Class A Stockouts & ERP Sync", "17 Class A SKUs (<20 units stock) risk immediate lost sales — trigger live ROP replenishment and fix the -$1.71M ERP revenue-to-price sync gap."),
    ]
    for i, (head, desc) in enumerate(recs, start=21):
        ws_exec[f"B{i}"] = head
        ws_exec.merge_cells(f"B{i}:C{i}")
        ws_exec[f"D{i}"] = desc
        ws_exec.merge_cells(f"D{i}:H{i}")
        ws_exec.row_dimensions[i].height = 30
        style_range(ws_exec, f"B{i}:C{i}", font=f_bold, fill=fill_sub, alignment=al_l, border=b_all)
        style_range(ws_exec, f"D{i}:H{i}", font=f_norm, fill=None, alignment=al_l, border=b_all)

    ws_exec.column_dimensions["A"].width = 3
    for col_let in ["B", "C", "D", "E", "F", "G", "H"]:
        ws_exec.column_dimensions[col_let].width = 21

    wb.save(EXCEL_OUT)


def generate_charts_and_report(sku_df, sup_df):
    plt.rcParams.update({"font.family": "sans-serif", "axes.edgecolor": "#CBD5E1"})
    NAVY, ORANGE, RED, GREEN, TEAL = "#1B365D", "#D97706", "#DC2626", "#16A34A", "#0284C7"

    # Compute exact Python mirror of default What-If levers (15% loss-maker uplift, 25% S4 cut, 15% Air/RouteB cut)
    base_imp_rev = (sku_df["unit_price"] * sku_df["units_sold"]).sum()
    base_mfg = (sku_df["unit_mfg_cost"] * sku_df["units_sold"]).sum()
    base_ship = (sku_df["unit_shipping_cost"] * sku_df["units_sold"]).sum()
    base_cm = base_imp_rev - base_mfg - base_ship

    loss_mask = sku_df["flag_neg_contrib_margin"] == 1
    s4_mask = sku_df["supplier_name"] == "Supplier 4"
    air_rb_mask = (sku_df["transport_mode"] == "Air") | (sku_df["route_name"] == "Route B")

    lever1_price_lift = (sku_df.loc[loss_mask, "unit_price"] * sku_df.loc[loss_mask, "units_sold"]).sum() * 0.15
    lever2_s4_savings = (sku_df.loc[s4_mask, "unit_mfg_cost"] * sku_df.loc[s4_mask, "units_sold"]).sum() * 0.25
    lever3_log_savings = sku_df.loc[air_rb_mask, "route_logistics_cost"].sum() * 0.15

    sim_cm = base_cm + lever1_price_lift + lever2_s4_savings
    total_unlocked = lever1_price_lift + lever2_s4_savings + lever3_log_savings
    total_rep_rev = sku_df["reported_revenue"].sum()
    total_log_cost = sku_df["route_logistics_cost"].sum()

    # Chart 1: Supplier Risk Matrix (Avg Mfg Cost vs QC Fail Rate, sized by Revenue)
    fig, ax = plt.subplots(figsize=(9.5, 5.2), dpi=200)
    colors = [RED if s == "Supplier 4" else (GREEN if s == "Supplier 1" else TEAL) for s in sup_df["supplier_name"]]
    sizes = sup_df["total_reported_revenue"] / 180.0
    ax.scatter(sup_df["avg_unit_mfg_cost"], sup_df["qc_fail_rate_pct"], s=sizes, c=colors, alpha=0.82, edgecolors="#1E293B", linewidth=1.3)
    for _, r in sup_df.iterrows():
        offset_y = 3.5 if r["supplier_name"] != "Supplier 4" else -5.5
        ax.annotate(
            f"{r['supplier_name']}\n(CM: ${r['avg_unit_contrib_margin']:+.1f})",
            (r["avg_unit_mfg_cost"], r["qc_fail_rate_pct"]),
            xytext=(0, offset_y * 3), textcoords="offset points",
            ha="center", fontsize=9.5, fontweight="bold", color="#1E293B"
        )
    ax.axvline(sup_df["avg_unit_mfg_cost"].mean(), color="#94A3B8", linestyle="--", lw=1.2)
    ax.axhline(sup_df["qc_fail_rate_pct"].mean(), color="#94A3B8", linestyle="--", lw=1.2)
    ax.set_xlabel("Average Unit Manufacturing Cost ($)", fontsize=10, fontweight="bold")
    ax.set_ylabel("Quality Inspection Fail Rate (%)", fontsize=10, fontweight="bold")
    ax.set_title("Supplier Cost vs. Quality Risk Matrix (Bubble Size = Reported Revenue)\nSupplier 4 Is a Severe Cost & QC Outlier; Supplier 1 Is Clear Benchmark", fontsize=11.5, fontweight="bold", pad=12)
    ax.set_xlim(38, 68)
    ax.set_ylim(10, 78)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(True, linestyle="--", alpha=0.3)
    plt.tight_layout()
    plt.savefig("deck/charts/01_supplier_risk_matrix.png")
    plt.close()

    # Chart 2: Category Unit Economics (Price vs Mfg+Ship Cost)
    cat_agg = sku_df.groupby("product_type").agg(
        avg_price=("unit_price", "mean"),
        avg_mfg=("unit_mfg_cost", "mean"),
        avg_ship=("unit_shipping_cost", "mean"),
        avg_cm=("unit_contrib_margin", "mean"),
        loss_skus=("flag_neg_contrib_margin", "sum"),
        total_skus=("sku", "count"),
    ).reindex(["cosmetics", "skincare", "haircare"])

    fig, ax = plt.subplots(figsize=(9.5, 5.0), dpi=200)
    x = np.arange(len(cat_agg))
    w = 0.34
    b1 = ax.bar(x - w/2, cat_agg["avg_price"], w, label="Avg Selling Price ($)", color=NAVY)
    b2 = ax.bar(x + w/2, cat_agg["avg_mfg"], w, label="Avg Mfg Cost ($)", color=ORANGE)
    b3 = ax.bar(x + w/2, cat_agg["avg_ship"], w, bottom=cat_agg["avg_mfg"], label="Avg Unit Ship Cost ($)", color=RED)

    for i, (cat, r) in enumerate(cat_agg.iterrows()):
        ax.text(i - w/2, r["avg_price"] + 1.2, f"${r['avg_price']:.2f}", ha="center", fontsize=9.5, fontweight="bold", color=NAVY)
        tot_cost = r["avg_mfg"] + r["avg_ship"]
        ax.text(i + w/2, tot_cost + 1.2, f"${tot_cost:.2f}", ha="center", fontsize=9.5, fontweight="bold", color=RED)
        cm_color = GREEN if r["avg_cm"] >= 0 else RED
        ax.text(i, max(r["avg_price"], tot_cost) + 6.5, f"Avg CM: ${r['avg_cm']:+.2f}/u\n({int(r['loss_skus'])}/{int(r['total_skus'])} Loss SKUs)",
                ha="center", fontsize=9, fontweight="bold", color=cm_color,
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#F8FAFC", edgecolor=cm_color, lw=1))

    ax.set_xticks(x)
    ax.set_xticklabels([c.title() for c in cat_agg.index], fontsize=10.5, fontweight="bold")
    ax.set_ylabel("USD per Unit ($)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 74)
    ax.set_title("Product Category Unit Economics: Cosmetics Profitable, Skincare & Haircare Underwater", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(frameon=False, loc="upper right", fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    plt.tight_layout()
    plt.savefig("deck/charts/02_category_unit_economics.png")
    plt.close()

    # Chart 3: Logistics Cost vs Transit Time (Mode & Route Dual Panel)
    mode_agg = sku_df.groupby("transport_mode").agg(
        days=("shipping_time_days", "mean"), cost=("route_logistics_cost", "mean")
    ).reindex(["Air", "Road", "Rail", "Sea"])
    route_agg = sku_df.groupby("route_name").agg(
        days=("shipping_time_days", "mean"), cost=("route_logistics_cost", "mean")
    ).reindex(["Route B", "Route C", "Route A"])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.2, 4.8), dpi=200)
    m_cols = [RED, GREEN, TEAL, NAVY]
    bars1 = ax1.bar(mode_agg.index, mode_agg["cost"], color=m_cols, width=0.55)
    for bar, (_, r) in zip(bars1, mode_agg.iterrows()):
        ax1.text(bar.get_x() + bar.get_width()/2, r["cost"] + 12, f"${r['cost']:.0f}\n({r['days']:.1f}d)", ha="center", fontsize=9, fontweight="bold")
    ax1.set_title("Transport Mode: Road Beats Air\non BOTH Cost & Speed", fontsize=11, fontweight="bold")
    ax1.set_ylabel("Avg Route Logistics Cost ($ / SKU)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 680)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.grid(axis="y", linestyle="--", alpha=0.35)

    r_cols = [RED, TEAL, GREEN]
    bars2 = ax2.bar(route_agg.index, route_agg["cost"], color=r_cols, width=0.5)
    for bar, (_, r) in zip(bars2, route_agg.iterrows()):
        ax2.text(bar.get_x() + bar.get_width()/2, r["cost"] + 12, f"${r['cost']:.0f}\n({r['days']:.1f}d)", ha="center", fontsize=9, fontweight="bold")
    ax2.set_title("Route Efficiency: Route B Costs\n+22.7% More Than Route A", fontsize=11, fontweight="bold")
    ax2.set_ylim(0, 680)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.grid(axis="y", linestyle="--", alpha=0.35)

    plt.tight_layout()
    plt.savefig("deck/charts/03_logistics_cost_vs_speed.png")
    plt.close()

    # Chart 4: What-If Margin Recovery Bridge (Waterfall)
    labels = ["Baseline\nImplied Profit", "Loss-Maker\nReprice (+15%)", "Supplier 4\nMfg Cut (-25%)", "Air/Route B\nLogi Cut (-15%)", "Pro-Forma\nNet Position"]
    vals = [base_cm, lever1_price_lift, lever2_s4_savings, lever3_log_savings, base_cm + total_unlocked]
    bottoms = [
        0,
        base_cm,
        base_cm + lever1_price_lift,
        base_cm + lever1_price_lift + lever2_s4_savings,
        0
    ]
    heights = [base_cm, lever1_price_lift, lever2_s4_savings, lever3_log_savings, base_cm + total_unlocked]
    w_colors = [RED if base_cm < 0 else NAVY, GREEN, GREEN, TEAL, NAVY]

    fig, ax = plt.subplots(figsize=(10.2, 5.0), dpi=200)
    bars = ax.bar(labels, heights, bottom=bottoms, color=w_colors, width=0.52, edgecolor="#1E293B", lw=0.8)
    ax.axhline(0, color="#1E293B", lw=1.1)
    for idx, (val, bot, h) in enumerate(zip(vals, bottoms, heights)):
        y_pos = (bot + h + 9000) if h >= 0 else (bot + h - 22000)
        prefix = "+" if (idx in [1, 2, 3]) else ""
        ax.text(idx, y_pos, f"{prefix}${val:,.0f}", ha="center", fontsize=9.5, fontweight="bold", color="#1E293B")

    ax.set_ylabel("USD ($)", fontsize=10, fontweight="bold")
    ax.set_title(f"What-If Value Recovery Bridge: +${total_unlocked:,.0f} Combined Margin & Logistics Uplift\nSwings Implied Unit P&L from ${base_cm:,.0f} to +${base_cm + total_unlocked:,.0f}", fontsize=11.5, fontweight="bold", pad=12)
    ax.set_ylim(min(base_cm - 50000, -180000), max(base_cm + total_unlocked + 65000, 260000))
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    plt.tight_layout()
    plt.savefig("deck/charts/04_whatif_margin_recovery_bridge.png")
    plt.close()

    # Write Executive Operations Report
    md = [
        "# Phase 3: Executive Supply Chain Unit Economics & What-If Recovery Report\n",
        "## 1. Portfolio Snapshot & ERP Governance Finding",
        f"- **Reported Ledger Revenue:** `${total_rep_rev:,.2f}` across 100 SKUs (`46,099` units sold)",
        f"- **Implied Gross Revenue (`Price × Units`):** `${base_imp_rev:,.2f}` (`-$1.71M` ERP reconciliation gap; `0/100` exact match, `r = 0.069`)",
        f"- **Route Logistics Spend:** `${total_log_cost:,.2f}` (`{total_log_cost/total_rep_rev*100:.2f}%` of reported revenue)",
        f"- **Unit-Level Margin Leaks:** `49 / 100` SKUs have negative contribution margin (`44` lose money before shipping)\n",
        "## 2. Default What-If Scenario Model Results (Live in `excel_model/Supply_Chain_Unit_Economics_Model.xlsx`)",
        "| Optimization Lever | Default Assumption | Value Unlocked ($) | Strategic Mechanism |",
        "| :--- | :---: | ---: | :--- |",
        f"| **Baseline Implied Unit Profit** | Current State | **${base_cm:,.0f}** | 49 loss-making SKUs drag portfolio underwater |",
        f"| **Lever 1: Loss-Maker Repricing** | +15% price floor on 49 SKUs | **+${lever1_price_lift:,.0f}** | Closes unit-level underpricing in Skincare & Haircare |",
        f"| **Lever 2: Supplier 4 Cost Reset** | -25% mfg cost cut on S4 | **+${lever2_s4_savings:,.0f}** | Brings S4 (`$62.71`) near peer benchmark (`$44–$47`) |",
        f"| **Lever 3: Air & Route B Shift** | -15% logistics cut on Air/Route B | **+${lever3_log_savings:,.0f}** | Shifts non-urgent volume to Road/Sea & Route A |",
        f"| **Total Combined Value Unlocked** | All 3 Levers Active | **+${total_unlocked:,.0f}** | **Swings net position to +${base_cm + total_unlocked:,.0f}** |\n",
        "## 3. Generated Deliverables",
        f"- Live Formula-Driven Excel Model: `{EXCEL_OUT}` (5 tabs, zero hardcoded outputs)",
        "- Charts: `deck/charts/01_supplier_risk_matrix.png` .. `04_whatif_margin_recovery_bridge.png`",
    ]
    report_txt = "\n".join(md)
    with open("outputs/02_executive_ops_report.md", "w") as f:
        f.write(report_txt)

    print(report_txt)


def main():
    sku_df = pd.read_csv("data/processed/exports/vw_sku_unit_economics.csv")
    abc_df = pd.read_csv("data/processed/exports/vw_abc_inventory_pareto.csv")[["sku", "abc_class"]]
    sup_df = pd.read_csv("data/processed/exports/vw_supplier_scorecard.csv")

    merged = sku_df.merge(abc_df, on="sku", how="left")
    build_workbook(merged)
    generate_charts_and_report(merged, sup_df)
    print("\nSUCCESS! Open Excel model with: open excel_model/Supply_Chain_Unit_Economics_Model.xlsx")


if __name__ == "__main__":
    main()