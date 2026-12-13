"""Signline Advertising LLC (FICTIONAL) - builds sample data, analysis and all outputs.
Run:  python scripts/fetch_gcc.py   (optional, refreshes real GCC data)
      python scripts/build_all.py
"""
import json, pathlib
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

ROOT = pathlib.Path(__file__).resolve().parent.parent
DATA, OUT, PBI = ROOT / "data", ROOT / "outputs", ROOT / "powerbi"
for d in (DATA, OUT, PBI): d.mkdir(exist_ok=True)
rng = np.random.default_rng(42)
COMPANY = "Signline Advertising LLC (fictional)"
START, END = pd.Timestamp("2024-12-01"), pd.Timestamp("2026-11-30")

# ------------------------------------------------------------------ 1. synthetic data
INDUSTRIES = {  # weight, avg order multiplier
    "Hospitality": (.14, 1.3), "Malls": (.10, 1.6), "Retail": (.20, .8), "Healthcare": (.09, 1.0),
    "Education": (.08, .8), "Banking": (.07, 1.4), "F&B": (.16, .6), "Offices": (.10, .9),
    "Transportation": (.06, 1.2)}
PRODUCTS = {  # weight, median AED
    "3D Signs": (.22, 18000), "Lightboxes": (.18, 9000), "Large-Format Graphics": (.20, 5500),
    "Digital Signs": (.08, 42000), "Vehicle Graphics": (.12, 4000), "Exhibition Stands": (.07, 60000),
    "Wayfinding": (.13, 25000)}
EMIRATES = {"Dubai": .55, "Abu Dhabi": .27, "Sharjah": .18}
SOURCES = {"Referral": .28, "Website": .22, "Repeat/Account": .0, "Cold Call": .12,
           "Exhibition": .14, "LinkedIn": .12, "Google Ads": .12}
REPS = ["Rep A - Aisha", "Rep B - Omar", "Rep C - Priya", "Rep D - Daniel", "Rep E - Fatima"]
PREFIX = ["Al Noor", "Gulf", "Palm", "Desert Rose", "Marina", "Oasis", "Falcon", "Pearl", "Crescent",
          "Horizon", "Zenith", "Sandstone", "Azure", "Emerald", "Dune", "Skyline", "Coral", "Saffron",
          "Cedar", "Majestic", "Silverline", "Bluewave", "Amber", "Nakheel View", "Creekside"]
SUFFIX = {"Hospitality": ["Hotel", "Resorts", "Suites"], "Malls": ["Mall", "Shopping Centre"],
          "Retail": ["Trading", "Boutique", "Stores"], "Healthcare": ["Clinic", "Medical Centre", "Hospital"],
          "Education": ["School", "Academy", "Institute"], "Banking": ["Bank", "Finance", "Exchange"],
          "F&B": ["Cafe", "Restaurant", "Bakery"], "Offices": ["Properties", "Consultancy", "Holdings"],
          "Transportation": ["Logistics", "Transport", "Fleet Services"]}

def pick(d): k = list(d); w = np.array([d[x] if not isinstance(d[x], tuple) else d[x][0] for x in k]); return k, w / w.sum()

def make_clients(n=320):
    ik, iw = pick(INDUSTRIES); ek, ew = pick(EMIRATES); names = set(); rows = []
    while len(rows) < n:
        ind = rng.choice(ik, p=iw)
        nm = f"{rng.choice(PREFIX)} {rng.choice(SUFFIX[ind])}"
        if nm in names: continue
        names.add(nm)
        rows.append({"client_id": f"C{len(rows)+1:04d}", "client": nm + " (sample)", "industry": ind,
                     "emirate": rng.choice(ek, p=ew), "activity": rng.pareto(1.3) + .2})
    return pd.DataFrame(rows)

def make_orders(clients, n=1500):
    pk, pw = pick(PRODUCTS); sk, sw = pick(SOURCES)
    days = pd.date_range(START, END); dw = np.array([1 + .15 * np.sin((d.month - 3) / 12 * 2 * np.pi)
        + (.25 if d.month in (10, 11, 12, 1) else 0) - (.3 if d.month in (7, 8) else 0) for d in days])
    dw *= np.linspace(.85, 1.15, len(days)); dw /= dw.sum()   # mild growth + seasonality
    cw = clients.activity.values / clients.activity.sum()
    dates = np.sort(rng.choice(days, size=n, p=dw)); rows = []; seen = {}
    rep_of = {c: rng.choice(REPS) for c in clients.client_id}
    for i, dt in enumerate(dates):
        c = clients.iloc[rng.choice(len(clients), p=cw)]
        prod = rng.choice(pk, p=pw)
        val = PRODUCTS[prod][1] * INDUSTRIES[c.industry][1] * rng.lognormal(0, .55)
        repeat = c.client_id in seen
        src = "Repeat/Account" if repeat and rng.random() < .7 else (seen.get(c.client_id) or rng.choice(sk, p=sw))
        seen.setdefault(c.client_id, src)
        rows.append({"order_id": f"SO-{i+1:05d}", "order_date": pd.Timestamp(dt).date(), "client_id": c.client_id,
                     "client": c.client, "industry": c.industry, "emirate": c.emirate, "product_type": prod,
                     "order_value_aed": round(val / 50) * 50, "lead_source": src, "sales_rep": rep_of[c.client_id],
                     "repeat_client": "Yes" if repeat else "No"})
    return pd.DataFrame(rows)

def make_leads(n=60):
    first = ["Ahmed", "Mariam", "Rahul", "Sara", "Khalid", "Noura", "John", "Fatima", "Yousef", "Anita",
             "Hassan", "Layla", "Vikram", "Reem", "Michael", "Huda", "Imran", "Elena", "Tariq", "Zainab"]
    last = ["Al Mansoori", "Khan", "Sharma", "Haddad", "Fernandes", "Al Suwaidi", "Thomas", "Rahman",
            "Nair", "Al Hashimi", "Smith", "Qureshi", "Menon", "Saleh", "Ibrahim"]
    ik, iw = pick(INDUSTRIES); ek, ew = pick(EMIRATES)
    srcs = [s for s in SOURCES if s != "Repeat/Account"]; sw = np.array([SOURCES[s] for s in srcs]); sw /= sw.sum()
    status = ["Not Contacted", "Attempted to Contact", "Contact in Future", "Contacted", "Pre-Qualified"]
    rows = []
    for i in range(n):
        f, l, ind = rng.choice(first), rng.choice(last), rng.choice(ik, p=iw)
        co = f"{rng.choice(PREFIX)} {rng.choice(SUFFIX[ind])} (sample)"
        rows.append({"First Name": f, "Last Name": l, "Company": co,
                     "Email": f"{f.lower()}.{l.lower().replace(' ', '')}{i}@example.com",
                     "Phone": f"+971 5{rng.integers(0, 9)} 555 {rng.integers(1000, 9999)}",
                     "Industry": ind, "Lead Source": rng.choice(srcs, p=sw), "Emirate": rng.choice(ek, p=ew),
                     "Lead Status": rng.choice(status, p=[.3, .2, .15, .2, .15]),
                     "Estimated Value": int(round(rng.lognormal(np.log(20000), .7) / 500) * 500)})
    return pd.DataFrame(rows)

clients = make_clients(); orders = make_orders(clients); leads = make_leads()
orders.to_csv(DATA / "orders.csv", index=False); leads.to_csv(DATA / "leads.csv", index=False)

# ------------------------------------------------------------------ 2. analysis
o = orders.copy(); o["order_date"] = pd.to_datetime(o.order_date); o["month"] = o.order_date.dt.to_period("M").astype(str)
by_month = o.groupby("month").agg(orders=("order_id", "count"), revenue_aed=("order_value_aed", "sum")).reset_index()
def summ(col):
    t = o.groupby(col).agg(orders=("order_id", "count"), revenue_aed=("order_value_aed", "sum"),
                           avg_order_aed=("order_value_aed", "mean")).sort_values("revenue_aed", ascending=False)
    t["share_%"] = (t.revenue_aed / t.revenue_aed.sum() * 100).round(1); t["avg_order_aed"] = t.avg_order_aed.round(0)
    return t.reset_index()
by_product, by_industry, by_emirate, by_source_rev = summ("product_type"), summ("industry"), summ("emirate"), summ("lead_source")
top_clients = o.groupby(["client", "industry", "emirate"]).agg(orders=("order_id", "count"),
    revenue_aed=("order_value_aed", "sum")).sort_values("revenue_aed", ascending=False).head(15).reset_index()

# RFM
snap = pd.Timestamp("2026-12-01")
rfm = o.groupby(["client_id", "client", "industry", "emirate"]).agg(
    recency_days=("order_date", lambda s: (snap - s.max()).days), frequency=("order_id", "count"),
    monetary_aed=("order_value_aed", "sum")).reset_index()
rfm["R"] = pd.qcut(rfm.recency_days.rank(method="first"), 5, labels=[5, 4, 3, 2, 1]).astype(int)
rfm["F"] = pd.qcut(rfm.frequency.rank(method="first"), 5, labels=[1, 2, 3, 4, 5]).astype(int)
rfm["M"] = pd.qcut(rfm.monetary_aed.rank(method="first"), 5, labels=[1, 2, 3, 4, 5]).astype(int)
def seg(r):
    if r.R >= 4 and r.F >= 4 and r.M >= 4: return "Champions"
    if r.F >= 4 and r.R >= 3: return "Loyal Clients"
    if r.R >= 4 and r.F <= 2: return "New / Promising"
    if r.R <= 2 and r.F >= 3: return "At Risk (high value, lapsing)"
    if r.R <= 2: return "Hibernating / Lost"
    return "Needs Attention"
rfm["segment"] = rfm.apply(seg, axis=1)
seg_summary = rfm.groupby("segment").agg(clients=("client_id", "count"), revenue_aed=("monetary_aed", "sum"),
    avg_recency_days=("recency_days", "mean"), avg_orders=("frequency", "mean")).sort_values("revenue_aed", ascending=False)
seg_summary["revenue_share_%"] = (seg_summary.revenue_aed / seg_summary.revenue_aed.sum() * 100).round(1)
seg_summary = seg_summary.round(1).reset_index()

repeat_clients = (rfm.frequency > 1).mean() * 100
repeat_rev = o[o.repeat_client == "Yes"].order_value_aed.sum() / o.order_value_aed.sum() * 100

# lead-source conversion: each client's first-order source = a won lead; leads lost per source are
# simulated with fixed sample win rates so the funnel is internally consistent.
WIN = {"Referral": .38, "Website": .14, "Cold Call": .06, "Exhibition": .20, "LinkedIn": .11, "Google Ads": .09}
first_src = o.sort_values("order_date").groupby("client_id").lead_source.first().value_counts()
conv = pd.DataFrame({"won_clients": first_src.reindex(list(WIN)).fillna(0).astype(int)})
conv["total_leads"] = (conv.won_clients / pd.Series(WIN) * rng.uniform(.9, 1.1, len(WIN))).round().astype(int)
conv["conversion_%"] = (conv.won_clients / conv.total_leads * 100).round(1)
conv = conv.join(by_source_rev.set_index("lead_source")[["revenue_aed"]]).sort_values("conversion_%", ascending=False).reset_index(names="lead_source")
conv.to_csv(DATA / "lead_funnel_sample.csv", index=False)

# ------------------------------------------------------------------ 3. GCC scoring (real data only)
g = pd.DataFrame(json.load(open(DATA / "gcc_indicators.json")))
gw = g.pivot(index="country", columns="indicator", values="value")
gy = g.pivot(index="country", columns="indicator", values="year")
WEIGHTS = {"GDP (current US$)": .25, "Household consumption (current US$)": .25, "GDP growth (annual %)": .20,
           "GDP per capita (current US$)": .10, "International tourist arrivals": .10, "Population": .10}
score = pd.Series(0.0, index=gw.index)
for k, w in WEIGHTS.items():
    col = gw[k]; score += w * (col - col.min()) / (col.max() - col.min()) * 100
gcc = gw.copy(); gcc["Score (0-100)"] = score.round(1); gcc = gcc.sort_values("Score (0-100)", ascending=False)
gcc["Rank"] = range(1, len(gcc) + 1)
best = gcc.index[0]
sources = g[["indicator", "indicator_code", "source_url", "api_url", "accessed"]].drop_duplicates("indicator_code")

# ------------------------------------------------------------------ 4a. Power BI CSVs
dim_date = pd.DataFrame({"date": pd.date_range(START, END)})
dim_date = dim_date.assign(year=dim_date.date.dt.year, month_num=dim_date.date.dt.month,
    month_name=dim_date.date.dt.strftime("%b"), year_month=dim_date.date.dt.strftime("%Y-%m"),
    quarter="Q" + dim_date.date.dt.quarter.astype(str))
dim_client = clients[["client_id", "client", "industry", "emirate"]].merge(
    rfm[["client_id", "recency_days", "frequency", "monetary_aed", "R", "F", "M", "segment"]], on="client_id", how="left")
dim_client["segment"] = dim_client.segment.fillna("No orders")
dim_client = dim_client[dim_client.segment != "No orders"]
prods = pd.DataFrame({"product_type": list(PRODUCTS)}); prods.insert(0, "product_id", [f"P{i+1}" for i in range(len(prods))])
fact = orders.merge(prods, on="product_type")[["order_id", "order_date", "client_id", "product_id", "lead_source",
                                                "sales_rep", "repeat_client", "order_value_aed"]]
fact.to_csv(PBI / "fact_orders.csv", index=False); dim_date.to_csv(PBI / "dim_date.csv", index=False)
dim_client.to_csv(PBI / "dim_client.csv", index=False); prods.to_csv(PBI / "dim_product.csv", index=False)

# ------------------------------------------------------------------ 4b. Excel
HDR = PatternFill("solid", fgColor="1F3A5F"); WH = Font(color="FFFFFF", bold=True)
wb = Workbook(); ws = wb.active; ws.title = "README"
for r in [["Signline Advertising LLC - Sales & GCC Analysis"], ["FICTIONAL COMPANY. ALL SALES/LEAD DATA IS SYNTHETIC SAMPLE DATA."],
          ["GCC sheet uses real World Bank data - see GCC_Sources sheet."], [f"Orders: {len(orders)}  |  Period: {START.date()} to {END.date()}"]]:
    ws.append(r)
ws["A1"].font = Font(size=16, bold=True); ws["A2"].font = Font(bold=True, color="C00000"); ws.column_dimensions["A"].width = 80

def sheet(name, df, money=()):
    s = wb.create_sheet(name)
    for row in dataframe_to_rows(df, index=False, header=True): s.append(row)
    for c in s[1]: c.fill, c.font = HDR, WH
    for i, col in enumerate(df.columns, 1):
        s.column_dimensions[s.cell(1, i).column_letter].width = max(12, min(40, len(str(col)) + 4))
        if col in money or "aed" in str(col).lower() or "US$" in str(col):
            for c in s.iter_cols(min_col=i, max_col=i, min_row=2):
                for x in c: x.number_format = "#,##0"
    s.freeze_panes = "A2"; return s

def bar(s, title, col, n, anchor, kind="col", cat=1):
    ch = BarChart(); ch.type = kind; ch.title = title; ch.height, ch.width = 8, 16; ch.legend = None
    ch.add_data(Reference(s, min_col=col, min_row=1, max_row=n + 1), titles_from_data=True)
    ch.set_categories(Reference(s, min_col=cat, min_row=2, max_row=n + 1)); s.add_chart(ch, anchor)

raw = sheet("Raw_Orders", orders)
s = sheet("Sales_by_Month", by_month)
lc = LineChart(); lc.title = "Monthly revenue (AED)"; lc.height, lc.width = 8, 20; lc.legend = None
lc.add_data(Reference(s, min_col=3, min_row=1, max_row=len(by_month) + 1), titles_from_data=True)
lc.set_categories(Reference(s, min_col=1, min_row=2, max_row=len(by_month) + 1)); s.add_chart(lc, "E2")
bar(sheet("Sales_by_Product", by_product), "Revenue by product (AED)", 3, len(by_product), "G2", "bar")
bar(sheet("Sales_by_Industry", by_industry), "Revenue by industry (AED)", 3, len(by_industry), "G2", "bar")
s = sheet("Sales_by_Emirate", by_emirate)
pc = PieChart(); pc.title = "Revenue share by emirate"; pc.add_data(Reference(s, min_col=3, min_row=1, max_row=4), titles_from_data=True)
pc.set_categories(Reference(s, min_col=1, min_row=2, max_row=4)); s.add_chart(pc, "G2")
sheet("Top_Clients", top_clients)
s = sheet("Segments_Summary", seg_summary); bar(s, "Clients per RFM segment", 2, len(seg_summary), "H2")
sheet("RFM_Clients", rfm.sort_values("monetary_aed", ascending=False))
s = sheet("Lead_Conversion", conv); bar(s, "Conversion % by lead source (sample)", 4, len(conv), "G2")
kpi = pd.DataFrame({"KPI": ["Total revenue (AED)", "Orders", "Average order (AED)", "Active clients",
    "Repeat-client rate (% clients with 2+ orders)", "Revenue from repeat orders (%)"],
    "Value": [o.order_value_aed.sum(), len(o), round(o.order_value_aed.mean()), len(rfm), round(repeat_clients, 1), round(repeat_rev, 1)]})
sheet("KPIs", kpi)
gx = gcc.reset_index(); s = sheet("GCC_Comparison", gx)
bar(s, "GCC market attractiveness score", list(gx.columns).index("Score (0-100)") + 1, len(gx), "A9")
s.cell(8, 1, f"Data year per cell differs (latest available): " + "; ".join(
    f"{k}: {', '.join(sorted(set(gy[k].astype(str))))}" for k in gy.columns)).font = Font(italic=True)
s.cell(25, 1, "Weights: " + ", ".join(f"{k} {int(v*100)}%" for k, v in WEIGHTS.items()) + ". Each indicator min-max scaled 0-100.")
s.cell(26, 1, "Industry % of GDP is shown for context but NOT scored: in the GCC it is dominated by oil & gas, not construction.")
s.cell(27, 1, "Tourist arrivals are 2019/2020 (latest in World Bank) and COVID-affected - low weight.")
sheet("GCC_Sources", sources); sheet("Leads_Zoho", leads)
wb.save(OUT / "Signline_Sales_Analysis.xlsx")

# ------------------------------------------------------------------ 4c. PowerPoint
NAVY, ORANGE, GREY = RGBColor(0x1F, 0x3A, 0x5F), RGBColor(0xE8, 0x7A, 0x1E), RGBColor(0x55, 0x55, 0x55)
prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
def slide(title, bullets=(), note="Sample data - fictional company"):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bx = sl.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(1.1)); bx.fill.solid(); bx.fill.fore_color.rgb = NAVY; bx.line.fill.background()
    tf = bx.text_frame; tf.text = title; p = tf.paragraphs[0]; p.font.size, p.font.bold, p.font.color.rgb = Pt(30), True, RGBColor(255, 255, 255)
    if bullets:
        tb = sl.shapes.add_textbox(Inches(.6), Inches(1.4), Inches(6.2 if note != "full" else 12), Inches(5.3)).text_frame; tb.word_wrap = True
        for i, b in enumerate(bullets):
            p = tb.paragraphs[0] if i == 0 else tb.add_paragraph(); p.text = "• " + b; p.font.size = Pt(18); p.space_after = Pt(10)
    ft = sl.shapes.add_textbox(Inches(.6), Inches(7.0), Inches(12), Inches(.4)).text_frame
    ft.text = f"{COMPANY}  |  {'Sample data - fictional company' if note == 'full' else note}"; ft.paragraphs[0].font.size = Pt(11); ft.paragraphs[0].font.color.rgb = GREY
    return sl
def chart(sl, cats, vals, kind=XL_CHART_TYPE.BAR_CLUSTERED, name="AED"):
    cd = CategoryChartData(); cd.categories = list(cats); cd.add_series(name, [float(v) for v in vals])
    c = sl.shapes.add_chart(kind, Inches(7), Inches(1.4), Inches(5.9), Inches(5.3), cd).chart
    c.has_legend = False; c.plots[0].series[0].format.fill.solid(); c.plots[0].series[0].format.fill.fore_color.rgb = ORANGE
    c.value_axis.tick_labels.font.size = c.category_axis.tick_labels.font.size = Pt(11)
    return c

tot = o.order_value_aed.sum() / 1e6
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg = sl.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height); bg.fill.solid(); bg.fill.fore_color.rgb = NAVY; bg.line.fill.background()
tb = sl.shapes.add_textbox(Inches(.8), Inches(2.3), Inches(11.5), Inches(3)).text_frame
for i, (t, sz) in enumerate([("Growing Signline: Sales Insights & GCC Expansion", 40), ("Business development proposal", 24),
                             ("Signline Advertising LLC is a fictional company. Sales data is synthetic sample data; GCC data is real (World Bank).", 14)]):
    p = tb.paragraphs[0] if i == 0 else tb.add_paragraph(); p.text = t; p.font.size = Pt(sz); p.font.color.rgb = RGBColor(255, 255, 255); p.font.bold = i == 0
tb.word_wrap = True

topp, topi = by_product.iloc[0], by_industry.iloc[0]
sl = slide("Key findings: sales performance", [
    f"AED {tot:.1f}M revenue from {len(o):,} orders over 24 months (avg AED {o.order_value_aed.mean():,.0f}).",
    f"{topp.product_type} is the #1 product ({topp['share_%']}% of revenue).",
    f"{topi.industry} is the #1 industry ({topi['share_%']}%).",
    f"Dubai delivers {by_emirate.set_index('emirate').loc['Dubai','share_%']}% of revenue.",
    f"{repeat_clients:.0f}% of clients ordered more than once; repeat orders = {repeat_rev:.0f}% of revenue."])
chart(sl, by_month.month, by_month.revenue_aed, XL_CHART_TYPE.COLUMN_CLUSTERED)

sl = slide("Products & industries", [f"{r.product_type}: AED {r.revenue_aed/1e6:.1f}M ({r['share_%']}%)" for _, r in by_product.iterrows()] +
           ["High-ticket items (exhibition stands, digital signs) need fewer orders for the same revenue."])
chart(sl, by_industry.industry[::-1], by_industry.revenue_aed[::-1])

segs = seg_summary.set_index("segment")
champ = segs.loc["Champions"] if "Champions" in segs.index else segs.iloc[0]
risk = segs.loc["At Risk (high value, lapsing)"] if "At Risk (high value, lapsing)" in segs.index else None
sl = slide("Customer segments (RFM) & target segment", [
    f"Champions: {int(champ.clients)} clients generate {champ['revenue_share_%']}% of revenue - protect with account management.",
    (f"Target: 'At Risk' - {int(risk.clients)} high-value clients who have gone quiet "
     f"({risk['revenue_share_%']}% of revenue). A win-back call campaign is the cheapest growth." if risk is not None else ""),
    f"Best lead source: {conv.iloc[0].lead_source} ({conv.iloc[0]['conversion_%']}% conversion); weakest: {conv.iloc[-1].lead_source} ({conv.iloc[-1]['conversion_%']}%).",
    "Shift effort from cold calling to referral programme + exhibitions."])
chart(sl, seg_summary.segment[::-1], seg_summary.clients[::-1], name="Clients")

sl = slide(f"GCC expansion: recommend {best}", [
    f"{best} scores highest ({gcc.loc[best,'Score (0-100)']}/100) on market size, consumer spending and growth.",
    f"Population {gw.loc[best,'Population']/1e6:.1f}M; GDP US${gw.loc[best,'GDP (current US$)']/1e9:,.0f}B; growth {gw.loc[best,'GDP growth (annual %)']:.1f}% (World Bank, {gy.loc[best,'GDP (current US$)']}).",
    f"Runner-up: {gcc.index[1]} ({gcc.iloc[1]['Score (0-100)']}/100) - richest per head, smaller market.",
    "Risks: local licensing/partner requirements, price competition, higher sales cost. Not scored: regulation, competitors.",
    "Source: World Bank Open Data, accessed " + sources.accessed.iloc[0] + " (links in Excel 'GCC_Sources')."])
chart(sl, gcc.index[::-1], gcc["Score (0-100)"][::-1], name="Score")

slide("Next steps (90 days)", [
    "Weeks 1-2: import 60 open leads into Zoho CRM; tag by segment and source.",
    "Weeks 2-6: win-back calls to 'At Risk' clients with a refresh/maintenance offer.",
    "Weeks 4-8: launch client referral incentive; book 2 trade exhibitions.",
    f"Weeks 6-12: {best} desk research + 10 discovery calls with hotel, mall & retail groups; validate with a local partner.",
    "Ongoing: monthly Power BI review of revenue, segments and conversion by rep."], note="full")
prs.save(OUT / "Signline_Business_Proposal.pptx")

json.dump({"revenue_aed": int(o.order_value_aed.sum()), "orders": len(o), "top_product": topp.product_type,
           "top_industry": topi.industry, "repeat_client_rate": round(repeat_clients, 1), "repeat_revenue": round(repeat_rev, 1),
           "segments": seg_summary[["segment", "clients", "revenue_share_%"]].to_dict("records"),
           "conversion": conv[["lead_source", "conversion_%"]].to_dict("records"),
           "gcc_rank": gcc["Score (0-100)"].to_dict(), "emirate": by_emirate[["emirate", "share_%"]].to_dict("records")},
          open(OUT / "summary.json", "w"), indent=1)
print(open(OUT / "summary.json").read())
