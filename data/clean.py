"""Practice project: clean the first 3,000 rows of a public salary survey.
Usage: python -I clean.py            (downloads survey.csv on first run)
       python -I clean.py survey.csv (use a local copy)
Needs pandas, openpyxl, matplotlib. LibreOffice is optional (stores formula results in the file)."""
import re, sys, shutil, subprocess, tempfile, urllib.request, zipfile
from pathlib import Path
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.formula import ArrayFormula

URL = "https://raw.githubusercontent.com/rfordatascience/tidytuesday/master/data/2021/2021-05-18/survey.csv"
HERE = Path(__file__).resolve().parent
src = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "survey.csv"
if not src.exists():
    urllib.request.urlretrieve(URL, src)
raw = pd.read_csv(src, dtype=str, keep_default_na=False, nrows=3000)
raw.insert(0, "raw_row", range(2, len(raw) + 2))      # row number in the Raw sheet
d = raw.copy(); log = []; flags = {i: [] for i in d.index}
def note(rule, col, n, why): log.append((len(log) + 1, rule, col, int(n), why))
def flag(mask, text):
    for i in mask.index[mask]: flags[i].append(text)

# 1 duplicates
cols = [c for c in raw if c not in ("raw_row", "timestamp")]
dup = d.duplicated(cols, keep="first")
note("Remove repeat submissions", "all except timestamp", dup.sum(), "Every answer identical, only the timestamp differs. First one kept. Assumed to be double submissions. Raw rows: " + ", ".join(map(str, d.raw_row[dup])))
d = d[~dup].copy()
# 2 blanks and spaces
txt = [c for c in cols if c not in ("additional_context_on_job_title", "additional_context_on_income", "currency_other")]
t = d[txt].apply(lambda s: s.str.replace(r"\s+", " ", regex=True).str.strip())
note("Trim extra spaces", "all kept text columns", (t != d[txt]).any(axis=1).sum(), "Leading, trailing and doubled spaces only.")
d[txt] = t
NA = ["na", "n/a", ""]
na = d[txt].apply(lambda s: s.str.lower().isin(NA))
d[txt] = d[txt].mask(na)
note("Turn 'NA' text into empty cells", "all kept text columns", na.any(axis=1).sum(), f"{int(na.sum().sum())} cells. Missing bonus stays empty; it is not assumed to be 0.")
# 3 country
US = {"united states","usa","us","u.s.","united states of america","u.s.a.","united stated","united state","u.s.a","america","the united states","u.s>","isa","united state of america","united statws","u.s","unites states","u. s.","united sates","united states of american","uniited states","usa-- virgin islands"}
UK = {"united kingdom","uk","england","scotland","great britain","northern ireland","england/uk","england, uk.","britain"}
OTHER = {"the netherlands":"Netherlands","netherlands":"Netherlands","canada, ottawa, ontario":"Canada","finland":"Finland","sri lanka":"Sri Lanka","france":"France","canada":"Canada"}
UNCLEAR = {"contracts", "global"}
def country(v):
    k = v.lower()
    if k in US: return "United States"
    if k in UK: return "United Kingdom"
    if k in UNCLEAR or len(v) > 40: return None
    return OTHER.get(k, v)
old = d.country; d["country"] = old.map(country)
note("Standardise country names", "country", ((old != d.country) & d.country.notna()).sum(), f"{raw.country.nunique()} spellings became {d.country.nunique()} countries or territories, using a fixed lookup list. England, Scotland and Northern Ireland are grouped as United Kingdom.")
bad = d.country.isna(); flag(bad, "Country unclear")
note("Leave unclear country empty and flag", "country", bad.sum(), "The answer is not a country. Not guessed from city or currency. See Raw for the original text.")
odd = old.str.lower().isin(["isa", "usa-- virgin islands", "america"]); flag(odd, "Country mapped by assumption")
note("Flag country mapped by assumption", "country", odd.sum(), "'ISA' read as a typo of USA, 'America' as United States, and the US Virgin Islands grouped under United States.")
# 4 currency
cur = d.currency.copy(); o = cur.eq("Other")
codes = {"NOK":"NOK","INR":"INR","MYR":"MYR","KWD":"KWD","CHF":"CHF","Peso Argentino":"ARS"}
d.loc[o, "currency"] = d.currency_other[o].map(codes)
an = cur.eq("AUD/NZD"); d.loc[an, "currency"] = d.country[an].map({"Australia":"AUD","New Zealand":"NZD"})
note("Resolve combined currency codes", "currency", ((cur != d.currency) & d.currency.notna()).sum(), "'Other' filled from the respondent's own note; 'AUD/NZD' split by country. Amounts are not converted.")
nc = d.currency.isna(); flag(nc, "Currency unclear")
note("Flag unclear currency", "currency", nc.sum(), "No usable code given, so left empty.")
mm = d.country.eq("United States") & d.currency.ne("USD") & ~nc; flag(mm, "US with non-USD pay")
note("Flag US rows not paid in USD", "currency", mm.sum(), "May be correct. Value kept, row left out of the US pay figures.")
# 5 types
d["submitted"] = pd.to_datetime(d.timestamp, format="%m/%d/%Y %H:%M:%S")
note("Convert text to real dates", "timestamp > submitted", len(d), "Read as month/day/year (the file contains days above 12 in second place).")
for c in ("annual_salary", "other_monetary_comp"): d[c] = pd.to_numeric(d[c])
note("Convert text to numbers", "annual_salary, other_monetary_comp", len(d), "No unreadable values.")
main = d.currency.isin(["USD","CAD","GBP","EUR","AUD","NZD","CHF"])
lo, hi = main & d.annual_salary.lt(10000), main & d.annual_salary.gt(1_000_000)
flag(lo, "Salary very low, check unit"); flag(hi, "Salary very high, check")
note("Flag very low salary", "annual_salary", lo.sum(), "Below 10,000 in a major currency. Some look like thousands (58 = 58,000?) but could be hourly pay. Not changed.")
note("Flag very high salary", "annual_salary", hi.sum(), "Above 1,000,000 in a major currency. Could be real or a typing error. Not changed.")
# 6 labels
for c in ("overall_years_of_professional_experience", "years_of_experience_in_field"):
    b = d[c].copy(); d[c] = b.str.replace("5-7 years", "5 - 7 years")
    note("Use one label style", c, (b != d[c]).sum(), "'5-7 years' became '5 - 7 years' to match the other groups.")
b = d.city.copy()
ny = d.state.eq("New York") & b.str.lower().isin(["nyc","new york city","new york, ny","new york"])
dc = d.state.eq("District of Columbia") & b.str.lower().str.replace(r"[.,]", "", regex=True).isin(["dc","washington dc","washington","washington d c"])
d.loc[ny, "city"] = "New York"; d.loc[dc, "city"] = "Washington"
note("Merge common city spellings", "city", (b != d.city).sum(), "New York and Washington DC only, and only where the state agrees. Other cities left as typed.")
ms = d.state.fillna("").str.contains(","); flag(ms, "More than one state")
note("Flag several states in one cell", "state", ms.sum(), "Kept as given; the main state is not known.")
ns = d.country.eq("United States") & d.state.isna(); flag(ns, "US state missing")
note("Flag missing US state", "state", ns.sum(), "Not filled in from the city.")
note("Leave out free-text columns", "2 context columns, currency_other", len(d), "Personal comments are not needed for analysis. Their text is also removed from the Raw sheet for privacy.")
d["review_flag"] = d.index.map(lambda i: "; ".join(flags[i]))
d["in_us_pay_stats"] = (d.country.eq("United States") & d.currency.eq("USD") & ~lo & ~hi).map({True:"Yes", False:"No"})
ren = {"how_old_are_you":"age_group","other_monetary_comp":"other_pay","overall_years_of_professional_experience":"experience_total","years_of_experience_in_field":"experience_in_field","highest_level_of_education_completed":"education"}
keep = ["raw_row","submitted","how_old_are_you","industry","job_title","annual_salary","other_monetary_comp","currency","country","state","city","overall_years_of_professional_experience","years_of_experience_in_field","highest_level_of_education_completed","gender","race","in_us_pay_stats","review_flag"]
c = d[keep].rename(columns=ren)

# workbook
wb = Workbook(); s = wb.active; s.title = "Summary"
H, HF = PatternFill("solid", fgColor="1F4E78"), Font(name="Calibri", bold=True, color="FFFFFF")
def head(ws, r, n, c0=1):
    for x in range(c0, c0 + n):
        q = ws.cell(r, x); q.fill, q.font, q.alignment = H, HF, Alignment(vertical="center", wrap_text=True)
def sheet(name, df, widths):
    ws = wb.create_sheet(name); ws.append(list(df.columns))
    for r, row in enumerate(df.itertuples(index=False), 2):
        for k, v in enumerate(row, 1):
            if pd.isna(v) or v == "" : continue
            q = ws.cell(r, k, v.to_pydatetime() if isinstance(v, pd.Timestamp) else v)
            if isinstance(v, str): q.data_type = "s"      # never let survey text act as a formula
    head(ws, 1, df.shape[1]); ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    for k, w in enumerate(widths, 1): ws.column_dimensions[L(k)].width = w
    return ws
wc = sheet("Clean", c, [10,17,12,32,36,15,12,11,18,20,20,17,19,30,20,30,17,34])
for r in range(2, len(c) + 2):
    wc.cell(r, 2).number_format = "yyyy-mm-dd hh:mm"; wc.cell(r, 6).number_format = wc.cell(r, 7).number_format = "#,##0"
rawx = raw.drop(columns="raw_row")
for col in ("additional_context_on_job_title", "additional_context_on_income"):   # respondents' own words: not republished
    rawx[col] = rawx[col].where(rawx[col].isin(["", "NA"]), "(comment removed for privacy)")
sheet("Raw", rawx, [19] + [20] * 17)
wl = sheet("Change log", pd.DataFrame(log, columns=["No.","Rule","Column","Rows affected","Decision or assumption"]), [6,38,38,15,95])
for row in wl.iter_rows(min_row=2):
    for q in row: q.alignment = Alignment(wrap_text=True, vertical="top")
N = len(c) + 1; R = {k: f"Clean!${L(i)}$2:${L(i)}${N}" for i, k in enumerate(c.columns, 1)}
ok = f'({R["in_us_pay_stats"]}="Yes")'
def med(cell, cond=""): s[cell] = ArrayFormula(cell, f'=MEDIAN(IF({ok}{cond},{R["annual_salary"]}))'); s[cell].number_format = "$#,##0"
s["A1"] = "Salary survey clean-up (practice project)"; s["A1"].font = Font(name="Calibri", bold=True, size=16)
s["A2"] = "First 3,000 rows of the 2021 Ask a Manager salary survey, as shared by TidyTuesday. The mess is real; no errors were added."
s["A4"] = "Findings"; s["A4"].font = Font(name="Calibri", bold=True, size=13)
s["A5"] = f'="1. Country was typed "&B12&" ways. After clean-up there are "&C12&" countries or territories, and "&C13&" rows are the United States."'
s["A6"] = '="2. Typical (median) US pay in Computing or Tech is "&TEXT(B22,"$#,##0")&", against "&TEXT(B27,"$#,##0")&" in Higher Education."'
s["A7"] = '="3. Typical US pay is "&TEXT(B31,"$#,##0")&" with 2 - 4 years of experience and "&TEXT(B35,"$#,##0")&" with 21 - 30 years."'
for k, v in enumerate(["Check","Before","After"], 1): s.cell(9, k, v)
head(s, 9, 3)
RN = len(raw) + 1
rows = [("Rows", f"=COUNTA(Raw!$A$2:$A${RN})", f'=COUNT({R["raw_row"]})'),
 ("Repeat submissions", int(dup.sum()), 0),
 ("Different country values", raw.country.nunique(), f'=SUMPRODUCT(({R["country"]}<>"")/COUNTIF({R["country"]},{R["country"]}&""))'),
 ('Rows with country exactly "United States"', int(raw.country.eq("United States").sum()), f'=COUNTIF({R["country"]},"United States")'),
 ("Cells holding the text NA (kept columns)", int(raw[txt].apply(lambda s: s.str.lower().isin(NA[:2])).sum().sum()), f'=COUNTIF(Clean!$A$2:$R${N},"NA")+COUNTIF(Clean!$A$2:$R${N},"N/A")'),
 ("Dates stored as real dates", 0, f'=COUNT({R["submitted"]})'),
 ("Rows flagged for review", "not marked", f'=COUNTIF({R["review_flag"]},"?*")'),
 ("Rows used for US pay figures", "", f'=COUNTIF({R["in_us_pay_stats"]},"Yes")')]
for r, row in enumerate(rows, 10):
    for k, v in enumerate(row, 1):
        q = s.cell(r, k, v if v != "" else None)
        if k > 1: q.number_format = "#,##0"; q.alignment = Alignment(horizontal="right")
def table(r0, title, col, items):
    for k, v in enumerate([title, "Median US pay", "Rows"], 1): s.cell(r0, k, v)
    head(s, r0, 3)
    for r, i in enumerate(items, r0 + 1):
        s.cell(r, 1, i); med(f"B{r}", f"*({R[col]}=$A{r})")
        s.cell(r, 3, f'=COUNTIFS({R[col]},$A{r},{R["in_us_pay_stats"]},"Yes")').number_format = "#,##0"
u = c[c.in_us_pay_stats.eq("Yes")]
IND = list(u.industry.value_counts().head(7).index)
IND = list(u[u.industry.isin(IND)].groupby("industry").annual_salary.median().sort_values(ascending=False).index)
EXP = ["1 year or less","2 - 4 years","5 - 7 years","8 - 10 years","11 - 20 years","21 - 30 years","31 - 40 years","41 years or more"]
IR, ER = 19, 29
table(IR, "Industry (7 largest)", "industry", IND); table(ER, "Total experience", "experience_total", EXP)
def at(items, r0, v): return f"B{r0 + 1 + items.index(v)}"
a, b_ = at(IND, IR, "Computing or Tech"), at(IND, IR, "Education (Higher Education)")
s["A6"] = s["A6"].value.replace("B22", a).replace("B27", b_)
s["A7"] = s["A7"].value.replace("B31", at(EXP, ER, "2 - 4 years")).replace("B35", at(EXP, ER, "21 - 30 years"))
s["A39"] = "Limits: people chose to answer, so this does not represent all US workers. US pay figures use USD rows and leave out flagged very low or very high salaries. See Change log."
s["A39"].alignment = Alignment(wrap_text=True, vertical="top"); s.merge_cells("A39:C39"); s.row_dimensions[39].height = 62
s.column_dimensions["A"].width = 44; s.column_dimensions["B"].width = s.column_dimensions["C"].width = 16
s.sheet_view.showGridLines = False
for (r0, n, title, anchor, ty) in [(IR, 7, "Median US pay by industry (USD)", "E9", "bar"), (ER, 8, "Median US pay by experience (USD)", "E27", "col")]:
    h = BarChart(); h.type = ty; h.title = title; h.legend = None; h.gapWidth = 50; h.width, h.height = 21, 8.6
    h.add_data(Reference(s, min_col=2, min_row=r0 + 1, max_row=r0 + n)); h.set_categories(Reference(s, min_col=1, min_row=r0 + 1, max_row=r0 + n))
    h.series[0].graphicalProperties.solidFill = "1F4E78"; h.x_axis.delete = h.y_axis.delete = False; h.y_axis.majorGridlines = None
    h.y_axis.scaling.min = 0; h.y_axis.delete = True
    h.dataLabels = DataLabelList(); h.dataLabels.showVal = True
    for z in ("showSerName","showCatName","showLegendKey","showPercent"): setattr(h.dataLabels, z, False)
    if ty == "bar": h.x_axis.scaling.orientation = "maxMin"
    s.add_chart(h, anchor)
s.page_setup.orientation = "landscape"; s.page_setup.fitToHeight = 1; s.sheet_properties.pageSetUpPr.fitToPage = True
out = HERE / "data-cleaning-sample.xlsx"; wb.save(out)

# store calculated results so previews that do not recalculate still show numbers
if shutil.which("soffice"):
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["soffice", f"-env:UserInstallation=file://{td}/p", "--headless", "--convert-to", "xlsx", "--outdir", td, str(out)], check=True, capture_output=True)
        vals = load_workbook(Path(td) / out.name, data_only=True)["Summary"]
        def fill(m):
            v = vals[m[2]].value; at_ = re.sub(r' t="\w+"', "", m[1] + m[3])
            if v is None: return m[0]
            x = str(v).replace("&", "&amp;").replace("<", "&lt;")
            return f'<c{at_.replace("@", m[2])}{" t=" + chr(34) + "str" + chr(34) if isinstance(v, str) else ""}>{m[4]}<v>{x}</v></c>'
        tmp = Path(td) / "o.xlsx"
        with zipfile.ZipFile(out) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
            for n in zi.namelist():
                b = zi.read(n)
                if n == "xl/worksheets/sheet1.xml":
                    b = re.sub(r'<c( r=")([A-Z]+\d+)("[^>]*)>(<f[^>]*>[^<]*</f>)<v ?/?>(?:</v>)?</c>', lambda m: fill([m[0], m[1] + "@", m[2], m[3], m[4]]), b.decode()).encode()
                zo.writestr(n, b)
        shutil.copy(tmp, out)

# preview image
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
f = plt.figure(figsize=(16, 10), dpi=100, facecolor="white"); T = lambda x, y, t, z, **k: f.text(x, y, t, fontsize=z, **k)
T(.04, .935, "Salary survey clean-up", 30, weight="bold", color="#1F4E78"); T(.04, .895, "Practice project using 3,000 rows of real public survey data", 16, color="#444")
pick = []
for w in ["U.S>", "ISA", "England, UK.", "Canada, Ottawa, ontario", "Contracts"]:
    pick.append(raw.index[raw.country.eq(w)][0])
pick.append(d.index[lo][0])
cut = lambda v: v if len(v) <= 24 else v[:22] + ".."
A = [[raw.timestamp[i], cut(raw.country[i]), raw.annual_salary[i], raw.currency[i]] for i in pick]
B = [[f"{d.submitted[i]:%Y-%m-%d}", d.country[i] if pd.notna(d.country[i]) else "(left empty)", f"{d.annual_salary[i]:,.0f}", d.currency[i], d.review_flag[i].split(";")[0]] for i in pick]
for x, w, t, dat, hd, cw, col in [(.04,.39,"Before",A,["timestamp","country","annual_salary","currency"],[.31,.37,.19,.13],"#A23B2A"), (.455,.505,"After",B,["submitted","country","annual_salary","currency","review_flag"],[.16,.21,.18,.12,.33],"#1F4E78")]:
    T(x, .835, t, 19, weight="bold", color=col); ax = f.add_axes([x, .515, w, .305]); ax.axis("off")
    tb = ax.table(dat, colLabels=hd, colWidths=cw, cellLoc="left", bbox=[0, 0, 1, 1]); tb.auto_set_font_size(False); tb.set_fontsize(11.5)
    for (r, _), q in tb.get_celld().items():
        q.set_edgecolor("#D0D5DA"); q.PAD = .03
        if r == 0: q.set_facecolor(col); q.set_text_props(color="white", weight="bold")
m = u[u.industry.isin(IND)].groupby("industry").annual_salary.median().reindex(IND)
ax = f.add_axes([.27, .07, .40, .345]); q = ax.barh(IND, m, color="#1F4E78", height=.65); ax.invert_yaxis(); ax.bar_label(q, [f"${v:,.0f}" for v in m], padding=6, fontsize=13)
ax.set_xticks([]); ax.tick_params(length=0, labelsize=13); ax.spines[:].set_visible(False); ax.set_xlim(0, m.max() * 1.15)
T(.04, .44, "Median US pay by industry (USD)", 19, weight="bold", color="#1F4E78")
nf = int(c.review_flag.ne("").sum())
for k, (n, t) in enumerate([(f"{raw.country.nunique()} to {c.country.nunique()}", "country values"), (str(int(dup.sum())), "repeat submissions removed"), (str(nf), "rows flagged for review")]):
    T(.72, .37 - k * .12, n, 28, weight="bold", color="#1F4E78"); T(.72, .335 - k * .12, t, 15, color="#444")
f.savefig(HERE / "preview.png"); print(pd.DataFrame(log).iloc[:, 1:4].to_string())
