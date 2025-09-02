"""
triangle_plant_model.py
Полная финансовая модель для "Завод по производству треугольных изделий".
Скрипт рассчитывает: прогноз выручки/затрат, P&L, CFO/CFI/CFF, Unlevered FCF, FCFE,
NPV/IRR/PI/DPP, чувствительность NPV к цене/сырью/объему, строит графики и (опционально) сохраняет Excel и PPTX.
Автор: Lex
"""

import math
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path
from copy import deepcopy

# Optional (for saving)
try:
    import xlsxwriter
    from pptx import Presentation
    from pptx.util import Inches
    PPTX_AVAILABLE = True
except Exception:
    PPTX_AVAILABLE = False

# ---------------------------
# ========== INPUTS =========
# ---------------------------
ASS = {
    # horizon and production
    "horizon": 5,  # years of projection from start of production
    "volume": [50_000, 70_000, 90_000, 100_000, 100_000],  # units Y1..Y5

    # pricing & growth
    "price_y1": 60.0,  # price per unit in Y1 (without VAT)
    "price_growth": 0.15,  # 15% p.a.

    # raw materials
    "rm_kg_per_unit": 1.6,
    "rm_price_y1": 27.0,  # per kg
    "rm_index": 0.085,  # 8.5% p.a.

    # costs
    "personnel_annual": 380_000.0,  # fixed per year, no growth for 7 years
    "selling_fixed": 100_000.0,
    "selling_var_share": 0.02,  # 2% of revenue
    "overhead_other": 700_000.0,

    # marketing
    "marketing_e0": 1_500.0,  # upfront, amortized to P&L over marketing_life years
    "marketing_life": 2,

    # capex
    "land_cost": 70_000.0,
    "land_area_ha": 3.45,
    "building_area_sqm": 3_402,
    "building_price_per_sqm": 1_050.0,
    "building_life": 30,
    "equipment_cost": 15_000.0,
    "equipment_life": 15,

    # working capital policy
    "wc_share_rm": 0.08,  # 8% of annual raw material cost
    "wc_share_rev": 0.035,  # 3.5% of revenue

    # financing
    "equity_investment": 2_000_000.0,
    "cb_rate": 0.12,  # key rate assumption
    "bank_margin": 0.05,  # above key rate
    "loan_term": 5,  # years
    "cost_of_equity": 0.30,  # 30% for discounting equity cashflows

    # taxes
    "tax_rate": 0.25,  # profit tax
    "vat": 0.20,  # VAT neutral assumption (we work pre-VAT)
    "property_tax_rate": 0.02,  # 2% of average NBV
    "land_tax_rate": 0.0005,  # 0.05% = 0.0005 of land value

    # misc
    "discount_rate_override": None,  # if you want to override WACC for NPV
}

# Derived
ASS["loan_rate"] = ASS["cb_rate"] + ASS["bank_margin"]

# ---------------------------
# ===== build time series ===
# ---------------------------
def series_price(horizon, price_y1, growth, price_factor=1.0):
    """Price series Y1..Yn"""
    return [price_y1 * ((1+growth)**(t)) * price_factor for t in range(0, horizon)]

def series_rm_price(horizon, price_y1, index, rm_factor=1.0):
    return [price_y1 * ((1+index)**(t)) * rm_factor for t in range(0, horizon)]

def series_volume(vol_list, vol_factor=1.0):
    return [v * vol_factor for v in vol_list]

# ---------------------------
# ========== MODEL ==========
# ---------------------------
def build_model(ass: dict, factors=None):
    """
    Build full model and return results in dict:
    - dfs: DataFrames for years with columns for P&L, cashflows, debt schedule, etc.
    - KPIs: dict with NPV/IRR/WACC/etc.
    If factors provided: dict with keys 'price', 'rm', 'volume' multipliers.
    """
    a = deepcopy(ass)
    f = {"price":1.0, "rm":1.0, "volume":1.0}
    if factors:
        f.update(factors)

    n = a["horizon"]
    years = [f"Y{t}" for t in range(1, n+1)]

    # series
    price = series_price(n, a["price_y1"], a["price_growth"], price_factor=f["price"])
    rm_price = series_rm_price(n, a["rm_price_y1"], a["rm_index"], rm_factor=f["rm"])
    volume = series_volume(a["volume"], vol_factor=f["volume"])

    revenue = [volume[i] * price[i] for i in range(n)]
    rm_cost_per_unit = [a["rm_kg_per_unit"] * rm_price[i] for i in range(n)]
    rm_total = [rm_cost_per_unit[i] * volume[i] for i in range(n)]

    personnel = [a["personnel_annual"]] * n
    selling = [a["selling_fixed"] + a["selling_var_share"] * revenue[i] for i in range(n)]
    overhead = [a["overhead_other"]] * n
    marketing_am = [ (a["marketing_e0"] / a["marketing_life"]) if i < a["marketing_life"] else 0.0 for i in range(n) ]

    # depreciation (straight-line)
    building_cost = a["building_area_sqm"] * a["building_price_per_sqm"]
    equip_cost = a["equipment_cost"]
    dep_build = [building_cost / a["building_life"]] * n
    dep_equip = [equip_cost / a["equipment_life"]] * n
    depreciation = [dep_build[i] + dep_equip[i] for i in range(n)]

    # property tax: 2% of average NBV (we compute opening/closing NBV)
    # Opening NBV build year t = cost - dep_build*(t-1); closing = cost - dep_build*t
    prop_tax = []
    for i in range(n):
        open_build = max(0.0, building_cost - dep_build[0]*i)
        close_build = max(0.0, building_cost - dep_build[0]*(i+1))
        open_equip = max(0.0, equip_cost - dep_equip[0]*i)
        close_equip = max(0.0, equip_cost - dep_equip[0]*(i+1))
        avg_nbv = 0.5*( (open_build + close_build) + (open_equip + close_equip) )
        prop_tax.append(a["property_tax_rate"] * avg_nbv)

    land_tax = [a["land_tax_rate"] * a["land_cost"]] * n

    # OPEX before depreciation
    opex_before_dep = [rm_total[i] + personnel[i] + selling[i] + overhead[i] + marketing_am[i] + prop_tax[i] + land_tax[i] for i in range(n)]

    ebit = [revenue[i] - opex_before_dep[i] - depreciation[i] for i in range(n)]

    # Working capital required each year
    wc_req = [ a["wc_share_rm"] * rm_total[i] + a["wc_share_rev"] * revenue[i] for i in range(n) ]
    # ΔWC: year1 = wc_req[0] - 0 (increase), intermediate = wc_req[i] - wc_req[i-1], last year we include release: wc_req[n-1] -> -wc_req[n-1]
    delta_wc = []
    prev = 0.0
    for i in range(n):
        if i < n-1:
            d = wc_req[i] - prev
        else:
            # final year: release working capital by subtracting final level
            d = (wc_req[i] - prev) - wc_req[i]
        delta_wc.append(d)
        prev = wc_req[i]

    # Initial investment needs at t0 (E0)
    capex_total = a["land_cost"] + building_cost + equip_cost + a["marketing_e0"]
    # include initial WC increase if positive (delta_wc[0] > 0)
    initial_wc = max(0.0, delta_wc[0])
    uses0 = capex_total + initial_wc

    equity0 = a["equity_investment"]
    debt0 = max(0.0, uses0 - equity0)

    # Debt schedule equal principal
    loan_rate = a["loan_rate"]
    loan_term = a["loan_term"]
    principal_ann = debt0 / loan_term if loan_term>0 else 0.0
    debt_openings = []
    principals = []
    interests = []
    outstanding = debt0
    for i in range(n):
        debt_openings.append(outstanding)
        interest_i = outstanding * loan_rate
        interests.append(interest_i)
        principal_i = min(principal_ann, outstanding)
        principals.append(principal_i)
        outstanding = max(0.0, outstanding - principal_i)

    # EBT, tax, net income
    ebt = [ ebit[i] - interests[i] for i in range(n) ]
    tax = [ max(0.0, ebt[i]) * a["tax_rate"] for i in range(n) ]  # no tax shield on losses modeled
    net_income = [ ebt[i] - tax[i] for i in range(n) ]

    # CFO (levered) = Net Income + Depreciation - ΔWC
    cfo = [ net_income[i] + depreciation[i] - delta_wc[i] for i in range(n) ]

    # CFI: only initial capex at t0 (we assume no additional capex during 5 years)
    cfi0 = -capex_total
    cfi = [0.0]*n

    # CFF: at t0 equity + debt in; later payments are -principal - interest
    cff0 = equity0 + debt0
    cff = [ -(principals[i] + interests[i]) for i in range(n) ]

    # FCFE per year: cfo + cfi (none post t0) + cff (payments) but more straightforward: NI + Dep - ΔWC - Principal - Interest
    fcfe = [ net_income[i] + depreciation[i] - delta_wc[i] - principals[i] - interests[i] for i in range(n) ]
    fcfe0 = -equity0  # equity initial from shareholders

    # Unlevered FCF: NOPAT + Dep - ΔWC (NOPAT = EBIT*(1-tax))
    nopat = [ ebit[i] * (1 - a["tax_rate"]) for i in range(n) ]
    fcf_unlevered = [ nopat[i] + depreciation[i] - delta_wc[i] for i in range(n) ]
    fcf0_unlevered = cfi0  # initial capex negative

    # WACC
    total_cap = equity0 + debt0
    wd = (debt0 / total_cap) if total_cap>0 else 0.0
    we = (equity0 / total_cap) if total_cap>0 else 1.0
    cost_debt_after_tax = a["loan_rate"] * (1 - a["tax_rate"])
    wacc = we * a["cost_of_equity"] + wd * cost_debt_after_tax

    # NPV/IRR calculations
    def npv(rate, cashflows):
        return sum(cf / ((1+rate)**t) for t, cf in enumerate(cashflows))  # t=0..n

    def irr(cashflows, guess=0.1):
        # use numpy's irr with simple fallback
        try:
            irr_val = np.irr(cashflows)
            return irr_val
        except Exception:
            # fallback bisection
            low, high = -0.9999, 5.0
            for _ in range(200):
                mid = 0.5*(low+high)
                val = npv(mid, cashflows)
                if abs(val) < 1e-6:
                    return mid
                if val > 0:
                    low = mid
                else:
                    high = mid
            return mid

    # Build cashflow vectors
    # Unlevered cashflows: t0 = fcf0_unlevered (negative capex), t1..tn = fcf_unlevered
    cf_unlevered = [ fcf0_unlevered ] + fcf_unlevered
    # Equity cashflows (FCFE): t0 = fcfe0 (negative equity), t1..tn = fcfe
    cf_equity = [ fcfe0 ] + fcfe

    # NPV/IRR
    disc_for_unlev = a["discount_rate_override"] if a["discount_rate_override"] is not None else wacc
    npv_unlev = npv(disc_for_unlev, cf_unlevered)
    irr_unlev = irr(cf_unlevered)
    npv_equity = npv(a["cost_of_equity"], cf_equity)
    irr_equity = irr(cf_equity)

    # Profitability index (PV inflows / PV outflows)
    pv_inflows = sum( max(0.0, cf)/((1+disc_for_unlev)**t) for t,cf in enumerate(cf_unlevered) )
    pv_outflows = sum( max(0.0, -cf)/((1+disc_for_unlev)**t) for t,cf in enumerate(cf_unlevered) )
    pi_unlev = pv_inflows / pv_outflows if pv_outflows>0 else float('nan')

    # Discounted payback: find smallest t where cumulative discounted cashflow >= 0
    cum = 0.0
    dpp = None
    for t, cf in enumerate(cf_unlevered):
        cum += cf / ((1+disc_for_unlev)**t)
        if cum >= 0 and dpp is None:
            dpp = t
            break

    # Collect DataFrames for detailed reporting
    df = pd.DataFrame(index=years)
    df["Volume"] = volume
    df["Price"] = price
    df["Revenue"] = revenue
    df["RM_price_per_kg"] = rm_price
    df["RM_cost_per_unit"] = rm_cost_per_unit
    df["RM_total"] = rm_total
    df["Personnel"] = personnel
    df["Selling"] = selling
    df["Overhead"] = overhead
    df["Marketing_amort"] = marketing_am
    df["Property_tax"] = prop_tax
    df["Land_tax"] = land_tax
    df["Opex_before_dep"] = opex_before_dep
    df["Depreciation"] = depreciation
    df["EBIT"] = ebit
    df["Interest"] = interests
    df["EBT"] = ebt
    df["Tax"] = tax
    df["Net_income"] = net_income
    df["WC_required"] = wc_req
    df["Delta_WC"] = delta_wc
    df["CFO"] = cfo
    df["Principal"] = principals
    df["CFF_payments"] = cff
    df["FCFE"] = fcfe
    df["NOPAT"] = nopat
    df["FCF_unlevered"] = fcf_unlevered
    df["Debt_opening"] = debt_openings
    df["Debt_closing"] = [debt_openings[i] - principals[i] for i in range(n)]

    kpis = {
        "capex_total": capex_total,
        "uses0": uses0,
        "equity0": equity0,
        "debt0": debt0,
        "wacc": wacc,
        "disc_for_unlev": disc_for_unlev,
        "npv_unlevered": npv_unlev,
        "irr_unlevered": irr_unlev,
        "npv_equity": npv_equity,
        "irr_equity": irr_equity,
        "pi_unlev": pi_unlev,
        "dpp_unlev": dpp,
        "cf_unlevered_vector": cf_unlevered,
        "cf_equity_vector": cf_equity,
        "fcf_unlevered": fcf_unlevered,
        "fcfe_vector": [fcfe0] + fcfe,
        "revenue_series": revenue,
    }

    return {"df": df, "kpis": kpis}

# ---------------------------
# ===== sensitivity analysis
# ---------------------------
def sensitivity_analysis(ass, param, factors=[0.8, 0.9, 1.0, 1.1, 1.2]):
    """
    param: "price" or "rm" or "volume"
    Returns DataFrame with Factor vs NPV_unlevered
    """
    rows = []
    for f in factors:
        fac = {"price":1.0, "rm":1.0, "volume":1.0}
        fac[param] = f
        out = build_model(ass, factors=fac)
        rows.append({"param": param, "factor": f, "npv_unlevered": out["kpis"]["npv_unlevered"]})
    return pd.DataFrame(rows)

# ---------------------------
# ===== visualizations ======
# ---------------------------
def plot_revenue_vs_opex(df, outdir="output"):
    Path(outdir).mkdir(parents=True, exist_ok=True)
    plt.figure(figsize=(8,4.5))
    plt.plot(df.index, df["Revenue"], marker='o', label="Revenue")
    plt.plot(df.index, df["Opex_before_dep"], marker='o', label="OPEX before dep")
    plt.title("Revenue vs OPEX (before depreciation)")
    plt.grid(True, linestyle='--', alpha=0.4)
    plt.legend()
    p = Path(outdir)/"revenue_opex.png"
    plt.savefig(p, bbox_inches='tight', dpi=150)
    plt.close()
    return str(p)

def plot_fcf_unlevered(df, outdir="output"):
    Path(outdir).mkdir(parents=True, exist_ok=True)
    plt.figure(figsize=(8,4))
    plt.bar(df.index, df["FCF_unlevered"])
    plt.title("FCF (unlevered) by year")
    plt.grid(axis='y', linestyle='--', alpha=0.4)
    p = Path(outdir)/"fcf_unlevered.png"
    plt.savefig(p, bbox_inches='tight', dpi=150)
    plt.close()
    return str(p)

def plot_fin_profile(cf_unlevered_vector, cf_equity_vector, outdir="output"):
    Path(outdir).mkdir(parents=True, exist_ok=True)
    # financial profile -> cumulative (levered) net cashflow (include t0)
    net_cf_levered = [cf_equity_vector[0]] + cf_equity_vector[1:]
    cum = np.cumsum(net_cf_levered)
    plt.figure(figsize=(8,4))
    plt.plot(range(0, len(cum)), cum, marker='o')
    plt.title("Financial profile (cumulative cash flow) - equity perspective")
    plt.xlabel("Period (t=0..N)")
    plt.grid(True, linestyle='--', alpha=0.4)
    p = Path(outdir)/"fin_profile_cum.png"
    plt.savefig(p, bbox_inches='tight', dpi=150)
    plt.close()
    return str(p)

# ---------------------------
# ===== fixed save functions =====
# ---------------------------
def save_excel_report(build_result, ass, filename="model_output.xlsx"):
    """
    Saves the results of the model in Excel.
    - build_result: dict with keys "df" (DataFrame) and "kpis" (dict)
    - ass: Dictionary of Assumptions (ASS)
    """
    # # Input data checks
    if not isinstance(build_result, dict) or "df" not in build_result or "kpis" not in build_result:
        raise ValueError("The uild_result must be a dict with the keys 'df' and 'kpis''")

    df = build_result["df"]
    k = build_result["kpis"]

    # Let's try to use openpyxl (more often installed), if not, we'll fall to xlsxwriter.
    engine = "openpyxl"
    try:
        # Verification: If openpyxl is not installed, it will cause an error when creating ExcelWriter
        with pd.ExcelWriter(filename, engine=engine) as writer:
            # Main table (projections)
            df.to_excel(writer, sheet_name="Projections", index=True)

            # KPIs as a table
            k_items = []
            for key, val in k.items():
                # If the value is a list/vector, we add it to the line for writing
                if isinstance(val, (list, tuple, np.ndarray)):
                    sval = ", ".join([f"{x:.2f}" if isinstance(x, (int,float)) else str(x) for x in val])
                else:
                    sval = val
                k_items.append((key, sval))
            kpis_df = pd.DataFrame(k_items, columns=["KPI", "Value"])
            kpis_df.to_excel(writer, sheet_name="KPIs", index=False)

            # Assumptions sheet
            ass_items = [(kname, aval) for kname, aval in ass.items()]
            ass_df = pd.DataFrame(ass_items, columns=["Parameter", "Value"])
            ass_df.to_excel(writer, sheet_name="Assumptions", index=False)

            # Writer closed automatically by context manager
        return filename

    except Exception as e_openpyxl:
        # fallback to xlsxwriter if openpyxl not available
        engine = "xlsxwriter"
        with pd.ExcelWriter(filename, engine=engine) as writer:
            df.to_excel(writer, sheet_name="Projections", index=True)
            kpis_df.to_excel(writer, sheet_name="KPIs", index=False)
            ass_df.to_excel(writer, sheet_name="Assumptions", index=False)
        return filename


def save_pptx(build_result, ass, images=None, filename="model_report.pptx"):
    """
    Saves a simple PPTX report with KPIs and inserts images (if available).
    - build_result: dict с "kpis"
    - ass: Dictionary of assumptions
    - images: list of paths to PNG/JPG images
    """
    if not PPTX_AVAILABLE:
        print("python-pptx not found — PPTX will not be saved.")
        return None

    if not isinstance(build_result, dict) or "kpis" not in build_result:
        raise ValueError("build_result must be a dict with the key 'kpis'")

    k = build_result["kpis"]
    images = images or []

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Title slide
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "Investment project: Triangular Products Factory"
    try:
        slide.placeholders[1].text = "Mini-report on the financial model (5 years)"
    except Exception:
        pass

    # Assumptions slide
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Key assumptions"
    tx = slide.shapes.placeholders[1].text_frame
    tx.clear()
    # покажем несколько ключевых предположений
    lines = [
        f"Production (Y1..Y5): {' / '.join(map(str, ass.get('volume', [])))}",
        f"Price Y1: {ass.get('price_y1', '-')}, рост цены: {ass.get('price_growth', '-')*100:.1f}%",
        f"СRaw material Y1 (за кг): {ass.get('rm_price_y1', '-')}, index: {ass.get('rm_index', '-')*100:.2f}%",
        f"CapEx (land+building+equipment+marketing): {k.get('capex_total', '—')}"
    ]
    for i, line in enumerate(lines):
        p = tx.add_paragraph() if i>0 else tx.paragraphs[0]
        p.text = line

    # KPI slide
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Key indicators (base)"
    tx = slide.shapes.placeholders[1].text_frame
    tx.clear()
    kpi_lines = [
        f"WACC: {k.get('wacc', 0)*100:.2f}%",
        f"NPV (unlevered): {k.get('npv_unlevered', 0):,.2f} у.е.",
        f"IRR (unlevered): {k.get('irr_unlevered', 0)*100:.2f}%",
        f"NPV (equity): {k.get('npv_equity', 0):,.2f} у.е.",
        f"IRR (equity): {k.get('irr_equity', 0)*100:.2f}%"
    ]
    for i, line in enumerate(kpi_lines):
        p = tx.add_paragraph() if i>0 else tx.paragraphs[0]
        p.text = line

    # Add images as separate slides
    for img in images:
        try:
            slide = prs.slides.add_slide(prs.slide_layouts[5])
            slide.shapes.title.text = Path(img).stem
            slide.shapes.add_picture(img, Inches(1.0), Inches(1.3), height=Inches(4.5))
        except Exception as e:
            print(f"Warning: couldn't insert image {img}: {e}")

    prs.save(filename)
    return filename

# ---------------------------
# ===== run & output ========
# ---------------------------
def run_all(save_outputs=True, outdir="output"):
    Path(outdir).mkdir(parents=True, exist_ok=True)
    base = build_model(ASS)
    df = base["df"]
    kpis = base["kpis"]

    # Print summary KPIs
    print("\n=== Key indicators (base) ===")
    print(f"Total CapEx (E0): {kpis['capex_total']:,.2f} у.е.")
    print(f"Uses at E0 (capex + initial WC): {kpis['uses0']:,.2f} у.е.")
    print(f"Equity (E0): {kpis['equity0']:,.2f} у.е.; Debt (E0): {kpis['debt0']:,.2f} у.е. (rate {ASS['loan_rate']*100:.2f}%)")
    print(f"WACC: {kpis['wacc']*100:.2f}%")
    print(f"NPV (Unlevered, discount=WACC): {kpis['npv_unlevered']:,.2f} у.е.")
    print(f"IRR (Unlevered): {kpis['irr_unlevered']*100:.2f}%")
    print(f"NPV (Equity @ {ASS['cost_of_equity']*100:.1f}%): {kpis['npv_equity']:,.2f} у.е.")
    print(f"IRR (Equity): {kpis['irr_equity']*100:.2f}%")
    print(f"Profitability Index (unlevered): {kpis['pi_unlev']:.3f}")
    print(f"Discounted payback (years, unlevered): {kpis['dpp_unlev']}")

    # Show main table
    pd.options.display.float_format = '{:,.2f}'.format
    display_df = df[["Volume","Price","Revenue","RM_total","Personnel","Selling","Overhead","Marketing_amort",
                     "Property_tax","Land_tax","Opex_before_dep","Depreciation","EBIT","Interest","EBT","Tax","Net_income",
                     "WC_required","Delta_WC","CFO","Principal","FCFE","NOPAT","FCF_unlevered"]]
    print("\n=== Main table (Y1..Y5) ===")
    print(display_df)

    # Sensitivity
    print("\n=== NPV Sensitivity (Unlevered) ===")
    sens_price = sensitivity_analysis(ASS, "price")
    sens_rm = sensitivity_analysis(ASS, "rm")
    sens_vol = sensitivity_analysis(ASS, "volume")
    sens_all = pd.concat([sens_price, sens_rm, sens_vol], ignore_index=True)
    print(sens_all.pivot_table(index="param", columns="factor", values="npv_unlevered"))

    # Plots
    img1 = plot_revenue_vs_opex(df, outdir=outdir)
    img2 = plot_fcf_unlevered(df, outdir=outdir)
    img3 = plot_fin_profile(kpis["cf_unlevered_vector"], kpis["cf_equity_vector"], outdir=outdir)

    if save_outputs:
        excel_file = Path(outdir) / "financial_model.xlsx"
        pptx_file = Path(outdir) / "financial_model.pptx"

        save_excel_report(base, ASS, filename=str(excel_file))
        save_pptx(base, ASS, images=[img1, img2, img3], filename=str(pptx_file))

        print(f"\n Files are saved in {outdir}:")
        print(f"- Excel: {excel_file}")
        print(f"- PPTX:  {pptx_file}")

    return base

# Entry point
if __name__ == "__main__":
    run_all(save_outputs=True, outdir="output")