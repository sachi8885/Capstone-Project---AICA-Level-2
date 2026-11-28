"""Project Report Tool for bank finance.
Start: python app.py  (Windows: py app.py)
The first launch installs missing dependencies automatically. Internet access
is required if packages need to be downloaded.

Amounts are INR lakh except product prices (INR per unit). The workbook
contains the same calculation graph as the app, with cached formula values.
Add rows, change the forecast horizon or redate the opening FY in Streamlit.
"""
import calendar
import math
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from html import escape
from io import BytesIO

# Startup runs before any third-party imports so a fresh Python install can
# prepare an isolated environment. Existing Streamlit launches can fill in
# missing app dependencies in the environment that started the server.
import importlib
import importlib.metadata
from pathlib import Path
import re
import subprocess
import sys
import venv


DEPENDENCIES = {
    "streamlit": "1.50",
    "pandas": "2.0",
    "xlsxwriter": "3.1",
    "reportlab": "4.0",
}


def missing_dependencies():
    requirements = []
    for package, minimum in DEPENDENCIES.items():
        try:
            installed = importlib.metadata.version(package)
            release = tuple(int(part) for part in re.match(r"\d+(?:\.\d+)*", installed)[0].split("."))
            required = tuple(map(int, minimum.split(".")))
            if release >= required:
                continue
        except (importlib.metadata.PackageNotFoundError, TypeError):
            pass
        requirements.append(f"{package}>={minimum}")
    return requirements


def install_dependencies(python, requirements):
    print("Installing project report dependencies: " + ", ".join(requirements), flush=True)
    subprocess.run(
        [str(python), "-m", "pip", "install", "--disable-pip-version-check", *requirements],
        check=True,
    )


def bootstrap():
    requirements = missing_dependencies()
    streamlit = sys.modules.get("streamlit")
    if streamlit is not None:
        from streamlit.runtime.scriptrunner import get_script_run_ctx

        if get_script_run_ctx(suppress_warning=True) is not None:
            if any(package.startswith("streamlit>=") for package in requirements):
                streamlit.error("This server uses an older Streamlit release. Stop the server and start the app with `python app.py` to update it in a private environment.")
                streamlit.stop()
            if requirements:
                try:
                    with streamlit.spinner("Installing required Python libraries"):
                        install_dependencies(sys.executable, requirements)
                    importlib.invalidate_caches()
                except (OSError, subprocess.CalledProcessError):
                    streamlit.error("Dependency setup failed. Check the server console and internet connection, then restart with `python app.py` to use a private environment.")
                    streamlit.stop()
            return

    python = Path(sys.executable)
    app_file = Path(__file__).resolve()
    try:
        if requirements:
            version = f"py{sys.version_info.major}.{sys.version_info.minor}"
            environment = Path.home() / ".project-report-tool" / version
            relative_python = "Scripts/python.exe" if sys.platform == "win32" else "bin/python"
            python = environment / relative_python
            if not python.is_file():
                print("Creating a private Python environment for the Project Report Tool.", flush=True)
                venv.EnvBuilder(with_pip=True).create(environment)
            # Reuse a completed setup on later launches. If installation was
            # interrupted, this same probe triggers a retry.
            probe = (
                "import importlib.metadata as m; import re; "
                f"deps={DEPENDENCIES!r}; "
                "parts=lambda v: tuple(map(int,re.match(r'\\d+(?:\\.\\d+)*',v)[0].split('.'))); "
                "assert all(parts(m.version(k))>=parts(v) for k,v in deps.items()); "
                "import streamlit, pandas, xlsxwriter, reportlab"
            )
            if subprocess.run([str(python), "-c", probe], capture_output=True).returncode:
                install_dependencies(python, [f"{k}>={v}" for k, v in DEPENDENCIES.items()])
        sys.exit(subprocess.call([str(python), "-m", "streamlit", "run", str(app_file), *sys.argv[1:]]))
    except (OSError, subprocess.CalledProcessError) as exc:
        print(
            f"Automatic dependency setup failed: {exc}\n"
            "Check internet access and that your user account can create a Python virtual environment. "
            "Then run python app.py again.",
            file=sys.stderr,
        )
        sys.exit(1)


if __name__ == "__main__":
    bootstrap()


import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell
from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, LongTable, TableStyle, Spacer, PageBreak

L = 100_000
REPORTS = ["Detailed Project Report", "Brief Project Report", "Expansion or Modernisation Report",
           "Working Capital Assessment / CMA Data", "Techno-Economic Viability Report",
           "Scheme-Specific Project Report"]
NOTES = {
    "Proposal and repayment rationale": "Purpose, market evidence and projected source of repayment",
    "Borrower and registrations": "Formation date, registered and operating addresses, PAN, GSTIN and Udyam",
    "Promoters and management": "Ownership, contributions, source of funds, experience and responsibilities",
    "Existing operations and borrowing": "Historical trends, lender, sanctioned limits, repayment and charges",
    "Project scope and technical feasibility": "Premises, limiting capacity, processes, utilities, manpower and approvals",
    "Market and sales evidence": "Demand evidence and status, customers, prices, competition and concentration",
    "Funding, subsidy and GST basis": "Source confirmation, subsidy treatment, timing and GST assumptions",
    "Working capital basis": "Bank method, eligibility, ageing, peak and normal levels, existing limit and enhancement",
    "Security and guarantees": "Primary security, collateral, ownership, valuation, charges and guarantee scheme",
    "Risks and mitigation": "Execution, demand, pricing, supplier and collection risks",
    "Scheme and eligibility": "Scheme name, eligibility, contribution, subsidy and branch format",
    "Conclusion and facility request": "Facility purpose, tenor, repayment source and proposal conditions",
}
ANNEXURES = ["A. Borrower and promoters", "B. Existing operations", "C. Project cost",
             "D. Site and approvals", "E. Sales and working capital", "F. Financial projections",
             "G. Contribution and security"]
PRODUCT = dict(Segment="Project", Product="Safety glass", Capacity=2000., Practical=100., Utilisation=70.,
               Ramp=6, Loss=2., Price=1500., Material=780., Conversion=160., Growth=8.,
               OpeningUnits=0., OpeningStock=0., Evidence="Illustrative only")
COST = dict(Item="Plant and machinery", Reference="Illustrative quotation", Base=58., GST=10.44,
            ITC=10.44, Month=1, Recovery=3, Depreciation=15.)
FUND = dict(Source="Promoter capital", Type="Capital", Amount=20., Month=1, Status="Confirmed")
LOAN = dict(Facility="Proposed term loan", Scope="Project", Amount=45., Draw=1, Rate=10.,
            First=10, Tenor=60, Frequency=1, Method="Equal principal", Interest="Pay monthly")
OPEN = dict(PPE=0., RM=0., WIP=0., FG=0., Receivables=0., OtherCA=0., GST=0., Cash=0.,
            Capital=0., Reserves=0., Creditors=0., OtherCL=0., CC=0., OtherDebt=0.)
DEFAULT = dict(FY=2026, Years=7, Start=9, CC=25., ExistingCCLimit=0., CCRate=11., Margin=7., Tax=25.,
               StockMargin=25., DebtorMargin=25., StockEligible=100., DebtorEligible=90.,
               RMdays=20., WIPdays=3., WIPcompletion=50., FGdays=15., ARdays=35., APdays=25.,
               CreditSales=100., CreditPurchases=100., OtherCA=0., OtherCL=0., Fixed=2.15,
               ExistingFixed=0., Escalation=5., PriceGrowth=4., CostGrowth=4., ExistingDep=10.,
               FixedBefore=0., Drawings=0., Buffer=0., LenderCap=0., TurnoverBank=20.,
               VolumeShock=15., CostShock=5., ARShock=30., Delay=3,
               Extend=0, Method="Operating cycle", Deduction="After margin")
LABELS = dict(FY="Opening FY (April)", Years="Minimum forecast years", Start="Commercial start month (April = 1)",
              CC="Cash credit requested / total limit", ExistingCCLimit="Existing sanctioned cash credit limit", CCRate="Cash credit interest (%)",
              Margin="Initial working capital margin in project cost", Tax="Effective income tax (%)",
              StockMargin="Stock margin (%)", DebtorMargin="Receivable margin (%)",
              StockEligible="Eligible stock value (%)", DebtorEligible="Eligible receivable value (%)",
              RMdays="Raw material days", WIPdays="WIP days", WIPcompletion="WIP completion (%)",
              FGdays="Finished goods or trading stock days", ARdays="Collection days", APdays="Supplier credit days",
              CreditSales="Credit sales (%)", CreditPurchases="Credit purchases (%)",
              OtherCA="Other operating current assets", OtherCL="Other operating current liabilities",
              Fixed="Project fixed monthly overhead", ExistingFixed="Existing business monthly overhead",
              Escalation="Overhead escalation (%)", PriceGrowth="Price escalation (%)",
              CostGrowth="Variable cost escalation (%)", ExistingDep="Opening PPE depreciation (%)",
              FixedBefore="Project monthly pre-start cash overhead", Drawings="Monthly drawings / dividends",
              Buffer="Minimum operating cash balance", LenderCap="Other lender assessment cap (0 = none)",
              TurnoverBank="Bank finance under turnover method (%)", VolumeShock="Lower volume (%)",
              CostShock="Higher raw material / purchase cost (%)", ARShock="Extra collection days",
              Delay="Commissioning delay (months)")
HISTORY = dict(Period="FY 2025–26", Basis="Audited actual", Revenue=0., EBITDA=0., PAT=0.,
               NetWorth=0., Inventory=0., Receivables=0., Debt=0., Capex=0.)
SEASON = dict(Month="Apr", Volume=100., Fixed=100.)
MONTHS = "Apr May Jun Jul Aug Sep Oct Nov Dec Jan Feb Mar".split()


@dataclass(frozen=True)
class Expr:
    value: float
    formula: str

    def binary(self, other, symbol, operation):
        other = expr(other)
        return Expr(operation(self.value, other.value), f"({self.formula}{symbol}{other.formula})")

    def __add__(self, other):
        return self.binary(other, "+", lambda a, b: a+b)

    __radd__ = __add__

    def __sub__(self, other):
        return self.binary(other, "-", lambda a, b: a-b)

    def __rsub__(self, other):
        return expr(other)-self

    def __mul__(self, other):
        return self.binary(other, "*", lambda a, b: a*b)

    __rmul__ = __mul__

    def __truediv__(self, other):
        return self.binary(other, "/", lambda a, b: a/b)

    def __pow__(self, other):
        return self.binary(other, "^", lambda a, b: a**b)

    def ge(self, other):
        return self.binary(other, ">=", lambda a, b: a >= b)

    def gt(self, other):
        return self.binary(other, ">", lambda a, b: a > b)

    def eq(self, other):
        return self.binary(other, "=", lambda a, b: a == b)


def expr(value):
    return value if isinstance(value, Expr) else Expr(value, str(value))


def fx(name, operation, *args):
    args = [expr(a) for a in args]
    return Expr(operation(*(a.value for a in args)), f'{name}({",".join(a.formula for a in args)})')


def hi(*args):
    return fx("MAX", max, *args)


def lo(*args):
    return fx("MIN", min, *args)


def choose(condition, yes, no):
    return fx("IF", lambda c, y, n: y if c else n, condition, yes, no)


def mod(a, b):
    return fx("MOD", lambda x, y: x % y, a, b)


def safe(a, b):
    a, b = expr(a), expr(b)
    return Expr(a.value/b.value if b.value else 0., f"IFERROR({a.formula}/{b.formula},0)")


def ratio(numerator, denominator):
    """Undefined ratios stay visibly unavailable in both the app and Excel."""
    numerator, denominator = expr(numerator), expr(denominator)
    value = numerator.value/denominator.value if denominator.value > RATIO_EPS else "N/A"
    formula = f'IF(({denominator.formula})>{RATIO_EPS},({numerator.formula})/({denominator.formula}),"N/A")'
    return Expr(value, formula)


RATIO_EPS = 1e-9


def aggregate(name, cells):
    if not cells:
        return expr(0)
    if len(cells) > 80:
        return aggregate(name, [aggregate(name, cells[i:i+80]) for i in range(0, len(cells), 80)])
    fn = {"SUM": lambda *x: sum(x), "MAX": max, "MIN": min}[name]
    return fx(name, fn, *cells)


class Grid:
    def __init__(self):
        self.sheets = {}

    def header(self, name, labels):
        self.sheets[name] = [list(labels)]

    def row(self, name, *values):
        index = len(self.sheets[name])
        self.sheets[name].append(list(values))
        refs = []
        for col, value in enumerate(values):
            number = value.value if isinstance(value, Expr) else value
            ref = f"'{name}'!{xl_rowcol_to_cell(index, col, True, True)}"
            refs.append(Expr(number, ref) if isinstance(value, (Expr, float, int)) else number)
        return refs

    def frame(self, name):
        header, *rows = self.sheets[name]
        return pd.DataFrame([[c.value if isinstance(c, Expr) else c for c in row] for row in rows],
                            columns=header)


def month_date(fy, month):
    year, offset = divmod(month+3, 12)
    return date(fy+year, offset+1, 1)


def sum_col(rows, key):
    return aggregate("SUM", [r[key] for r in rows])


def input_rows(grid, sheet, data, schema):
    keys = list(schema)
    grid.header(sheet, keys)
    return [dict(zip(keys, grid.row(sheet, *(r[k] for k in keys)))) for r in data]


def build(profile, settings):
    g = Grid()
    g.header("Assumptions", ["Input", "Value", "Basis / units"])
    p = {k: g.row("Assumptions", k, v, LABELS.get(k, "Lender model policy"))[1] for k,v in settings.items()}
    opening = {k: g.row("Assumptions", "Opening "+k, v, "Latest reconciled balances / INR lakh")[1]
               for k,v in profile["opening"].items()}
    products = input_rows(g, "Products", profile["products"], PRODUCT)
    costs = input_rows(g, "Project Costs", profile["costs"], COST)
    funding = input_rows(g, "Funding Inputs", profile["funding"], FUND)
    loans = input_rows(g, "Debt Inputs", profile["loans"], LOAN)
    season = input_rows(g, "Seasonality", profile["season"], SEASON)
    input_rows(g, "Historical Results", profile["historical"], HISTORY)
    g.header("Borrower and Evidence", ["Section", "Details"])
    for key, value in profile["identity"].items():
        g.row("Borrower and Evidence", key, value)
    for key, value in profile["notes"].items():
        g.row("Borrower and Evidence", key, value)
    g.header("Milestones and Annexures", ["Item", "Date / status", "Dependency / evidence"])
    for r in profile["milestones"] + profile["annexures"]:
        g.row("Milestones and Annexures", r["Item"], r["Status"], r["Evidence"])

    g.header("Sources and Uses", ["Particulars", "INR lakh"])
    g.header("Project Cost Analysis", ["Item","Reference","Base","GST","ITC","Net cost","Payment month","Recovery lag"])
    cost_detail = []
    for r in costs:
        cost_detail.append(g.row("Project Cost Analysis",r["Item"],r["Reference"],r["Base"],r["GST"],r["ITC"],
                                 r["Base"]+r["GST"]-r["ITC"],r["Month"],r["Recovery"])[5])
    net_cost = aggregate("SUM",cost_detail)
    total_cost = g.row("Sources and Uses", "Total project cost", net_cost+p["Margin"])[1]
    promoter = aggregate("SUM", [r["Amount"] for r in funding if r["Type"] == "Capital" and r["Status"] == "Confirmed"])
    proposed = aggregate("SUM", [r["Amount"] for r in loans if r["Scope"] == "Project"])
    other = aggregate("SUM", [r["Amount"] for r in funding if r["Type"] != "Capital" and r["Status"] == "Confirmed"])
    for name, amount in [("Net project investment", net_cost), ("Initial WC margin", p["Margin"]),
                         ("Promoter capital", promoter), ("Proposed term loan", proposed),
                         ("Other confirmed sources", other), ("Total means of finance", promoter+proposed+other),
                         ("Funding surplus / (shortfall)", promoter+proposed+other-total_cost),
                         ("Cash credit limit requested separately", p["CC"]),
                         ("Existing sanctioned cash credit", p["ExistingCCLimit"]),
                         ("Change in cash credit limit requested", p["CC"]-p["ExistingCCLimit"]),
                         ("Total bank finance (term and CC)", proposed+p["CC"])]:
        g.row("Sources and Uses", name, amount)

    last = max([settings["Years"]*12, settings["Start"]+settings["Delay"]]
               + [r["First"]+(r["Tenor"]-1)*r["Frequency"] for r in profile["loans"]]
               + [r["Month"]+r["Recovery"] for r in profile["costs"]]
               + [r["Month"] for r in profile["funding"]])
    months = 12*math.ceil(last/12) if settings["Extend"] else settings["Years"]*12
    g.header("Projection Timeline",["Model month","Calendar month","Financial year","Base-case phase"])
    for index in range(months+12):
        period = month_date(settings["FY"], index)
        fy = settings["FY"]+index//12
        phase = ("Loan look-ahead" if index>=months else "Pre-operation" if index+1<settings["Start"]
                 else "Commercial operations")
        g.row("Projection Timeline",expr(index+1),period.strftime("%b %Y"),f"FY {fy}-{(fy+1)%100:02d}",phase)
    scenarios = [("Base", 0, 0, 0, 0), ("Lower volume", p["VolumeShock"]/100, 0, 0, 0),
                 ("Higher input cost", 0, p["CostShock"]/100, 0, 0),
                 ("Slower collection", 0, 0, p["ARShock"], 0),
                 ("Delayed start", 0, 0, 0, p["Delay"])]
    case_stats = []
    for i, (name, volume, material, collection, delay) in enumerate(scenarios):
        monthly, maturities = monthly_case(g, str(i+1), months, p, opening, products, costs, funding, loans,
                                           season, (volume, material, collection, delay))
        yearly = annual_case(g, str(i+1), monthly, settings["FY"], opening, maturities)
        debt_service = sum_col(yearly, "Debt service")
        applicable = [r["Debt service"].gt(RATIO_EPS) for r in yearly]
        min_dscr = aggregate("MIN", [choose(flag, r["DSCR"], 1e15) for flag,r in zip(applicable,yearly)])
        covered_cads = aggregate("SUM", [choose(flag,r["CADS"],0) for flag,r in zip(applicable,yearly)])
        case_stats.append([name, Expr(min_dscr.value if debt_service.value > RATIO_EPS else "N/A",
                                      f'IF({debt_service.formula}>{RATIO_EPS},{min_dscr.formula},"N/A")'),
                           ratio(covered_cads,debt_service),
                           aggregate("MAX", [r["CC"] for r in monthly]),
                           aggregate("MIN", [r["Cash"] for r in monthly]),
                           aggregate("MAX", [r["Funding gap"] for r in monthly]),
                           aggregate("MAX", [r["Assessed limit"] for r in monthly])])
    g.header("Sensitivity", ["Scenario", "Minimum DSCR", "Overall DSCR", "Peak CC", "Lowest cash",
                             "Peak funding gap", "Peak assessed limit"])
    for row in case_stats:
        g.row("Sensitivity", *row)
    make_statements(g)
    return g

def make_debt_schedule(g, debt, months, loans):
    by_loan = [expr(0)]*len(loans)
    schedule = []
    for index in range(months+12):
        m = expr(index+1)
        debt_rows = []
        for j, r in enumerate(loans):
            opening = r["Amount"] if r["Scope"] == "Existing" and index == 0 else by_loan[j]
            draw = choose(m.eq(r["Draw"]), r["Amount"], 0) if r["Scope"] == "Project" else expr(0)
            balance = opening+draw
            interest = balance*r["Rate"]/1200
            cap = choose(m.ge(r["First"]), 0, interest) if r["Interest"] == "Capitalise until first instalment" else expr(0)
            periodic = r["Rate"]*r["Frequency"]/1200
            elapsed = m-r["First"]
            installment_no = fx("INT", math.floor, elapsed/r["Frequency"])
            remaining = hi(1, r["Tenor"]-installment_no)
            # Principal is recalculated over remaining instalments after capitalisation.
            payment_principal = safe(balance, remaining)
            if r["Method"] == "Reducing balance EMI":
                payment_principal = choose(periodic.eq(0), payment_principal,
                                           safe(balance*periodic, 1-(1+periodic)**(0-remaining))-balance*periodic)
            due = m.ge(r["First"])*mod(elapsed, r["Frequency"]).eq(0)*r["Tenor"].ge(installment_no+1)
            principal = choose(due, lo(balance, hi(0, payment_principal)), 0)
            row = g.row(debt, m, r["Facility"], opening, draw, interest-cap, cap, principal, balance+cap-principal)
            by_loan[j] = row[-1]
            debt_rows.append(row)
        schedule.append(debt_rows)

    maturities = {}
    for year_end in range(0,months+1,12):
        due = []
        for j in range(len(loans)):
            outstanding = schedule[year_end-1][j][-1] if year_end else schedule[0][j][2]
            next_principal = aggregate("SUM", [row[j][6] for row in schedule[year_end:year_end+12]])
            # Exclude new borrowings drawn after the reporting date.
            due.append(lo(hi(0,outstanding),next_principal))
        maturities[year_end] = aggregate("SUM",due)
    return schedule, maturities


def monthly_case(g, tag, months, p, o, products, costs, funding, loans, season, shock):
    vol, material, collection, delay = shock
    start = p["Start"]+delay
    monthly, debt, production, assets = (f"{name} {tag}" for name in ("Monthly", "Loans", "Volumes", "Assets"))
    month_fields = """Month|Existing revenue|Project revenue|Revenue|Material|Conversion|Variable cost|Gross profit|Fixed cost|
Existing EBITDA|Project EBITDA|EBITDA|Depreciation|TL interest|CC interest|PBT|Tax|PAT|RM|WIP|FG|
Receivables|Other CA|Creditors|Other CL|Inventory|Operating gap|Assessed limit|Drawing power|Drawable CC|
CC|CC movement|Loan draw|Principal|Capitalised interest|Term debt|Capex paid|ITC recovered|GST asset|
Capital introduced|Other debt draw|Drawings|Operating cash flow|Investing cash flow|Financing cash flow|
Cash|Funding gap|PPE|CWIP|Capital|Reserves|Other debt|Assets|Liabilities and equity|BS check|
CADS|Debt service|Break-even sales|Production balance check|Cash check|Noncash expensed interest|Credit sales|Existing PPE|Capitalised PPE|Capitalised CWIP""".replace("\n", "").split("|")
    g.header(monthly, month_fields)
    g.header(debt, ["Month", "Facility", "Opening", "Draw", "Cash interest", "Capitalised interest",
                    "Principal", "Closing"])
    g.header(production, ["Month", "Product", "Segment", "Installed capacity", "Practical capacity", "Utilisation",
                          "Opening saleable stock", "Gross units", "Loss units", "Purchased / saleable units",
                          "Units sold", "Closing units", "Net price", "Sales INR lakh", "Material COGS",
                          "Conversion COGS", "Closing stock INR lakh", "Unit check", "Material stock value", "Conversion stock value"])
    g.header(assets, ["Month", "Asset / cost item", "Base", "Gross payment", "Input tax credit",
                      "ITC recovery", "Opening WDV", "Commissioned", "Depreciation", "Closing WDV", "CWIP"])
    debt_schedule, maturities = make_debt_schedule(g,debt,months,loans)
    by_product = [r["OpeningUnits"] for r in products]
    by_asset = [expr(0)]*len(costs)
    existing_ppe = o["PPE"]
    capitalised_ppe = expr(0)
    capitalised_cwip = expr(0)
    prior = {"RM": o["RM"], "WIP": o["WIP"], "FG": o["FG"], "Receivables": o["Receivables"],
             "Other CA": o["OtherCA"], "Creditors": o["Creditors"], "Other CL": o["OtherCL"],
             "CC": o["CC"], "Cash": o["Cash"], "GST asset": o["GST"], "Capital": o["Capital"],
             "Reserves": o["Reserves"], "Other debt": o["OtherDebt"]}
    rows = []
    valuations = [(r["OpeningStock"],expr(0)) for r in products]
    for index in range(months):
        year, slot = divmod(index, 12)
        m = expr(index+1)
        calculated = {}
        def bind(key, value):
            calculated[key] = value
            address = xl_rowcol_to_cell(index+1, month_fields.index(key), True, True)
            return Expr(value.value, f"'{monthly}'!{address}")
        days = calendar.monthrange(*month_date(int(p["FY"].value), index).timetuple()[:2])[1]
        active = m.ge(start)
        escalated = (1+p["Escalation"]/100)**year
        prices = (1+p["PriceGrowth"]/100)**year
        input_cost = (1+p["CostGrowth"]/100)**year
        fixed = p["ExistingFixed"]*escalated*season[slot]["Fixed"]/100
        project_fixed = choose(active, p["Fixed"]*escalated*season[slot]["Fixed"]/100, p["FixedBefore"])
        debt_rows = debt_schedule[index]
        def debt_total(col):
            return aggregate("SUM", [row[col] for row in debt_rows])
        project_cap = aggregate("SUM", [row[5] for row,r in zip(debt_rows,loans) if r["Scope"]=="Project"])
        existing_cap = debt_total(5)-project_cap
        cap_available = capitalised_cwip+project_cap
        cap_wdv = capitalised_ppe+choose(active, cap_available, 0)
        # Existing-debt capitalised interest is charged to P&L and added back in operating cash flow.
        cap_dep = cap_wdv*p["ExistingDep"]/1200
        capitalised_ppe = cap_wdv-cap_dep
        capitalised_cwip = choose(active, 0, cap_available)
        asset_rows = []
        for j, r in enumerate(costs):
            net = r["Base"]+r["GST"]-r["ITC"]
            payment = m.eq(r["Month"])
            commission = m.eq(hi(start, r["Month"]))
            wdv = by_asset[j]+choose(commission, net, 0)
            dep = wdv*r["Depreciation"]/1200
            asset_row = g.row(assets, m, r["Item"], choose(payment, r["Base"], 0),
                              choose(payment, r["Base"]+r["GST"], 0), choose(payment, r["ITC"], 0),
                              choose(m.eq(r["Month"]+r["Recovery"]), r["ITC"], 0), by_asset[j],
                              choose(commission, net, 0), dep, wdv-dep,
                              choose(m.ge(r["Month"])*(1-m.ge(hi(start,r["Month"]))), net, 0))
            by_asset[j] = asset_row[9]
            asset_rows.append(asset_row)
        def asset_total(col):
            return aggregate("SUM", [row[col] for row in asset_rows])
        product_rows = []
        is_manufacturing = profile_activity_is_manufacturing(g)
        is_service = profile_activity_is_service(g)
        for j, r in enumerate(products):
            project = r["Segment"] == "Project"
            age = m-start+1 if project else m
            enabled = active if project else expr(1)
            ramp = choose(enabled, lo(1, hi(0, age)/hi(1,r["Ramp"])), 0)
            practical = r["Capacity"]*r["Practical"]/100
            utilisation = lo(1, r["Utilisation"]/100*season[slot]["Volume"]/100*ramp*(1+r["Growth"]/100)**year)
            gross = practical*utilisation*(1-vol if project else 1)
            loss = gross*r["Loss"]/100
            good = gross-loss
            opening_units = by_product[j]
            stock = good*lo(1,p["FGdays"]/days) if not is_service else expr(0)
            # Monthly target stock is built from saleable output, with surplus opening units available for sale.
            sold = opening_units+good-stock
            rate = r["Price"]*prices
            mat_rate = r["Material"]*input_cost*(1+material)
            conversion_rate = r["Conversion"]*input_cost
            # Inventory uses weighted average carrying cost. Separate material and conversion pools
            # keep P&L, physical movement and valuation tied even when input prices change.
            previous_mat, previous_conv = valuations[j]
            mat_available = previous_mat + gross*mat_rate/L
            conv_available = previous_conv + gross*conversion_rate/L
            stock_fraction = safe(stock, opening_units+good)
            mat_stock = mat_available*stock_fraction
            conv_stock = conv_available*stock_fraction
            product_row = g.row(production, m, r["Product"], r["Segment"], r["Capacity"], practical, utilisation,
                                opening_units, gross, loss, good, sold, stock, rate, sold*rate/L,
                                mat_available-mat_stock, conv_available-conv_stock, mat_stock+conv_stock,
                                opening_units+good-sold-stock, mat_stock, conv_stock)
            by_product[j] = product_row[11]
            valuations[j] = tuple(product_row[18:20])
            product_rows.append((project, product_row))
        def product_total(col, segment=None):
            return aggregate("SUM", [r[col] for project,r in product_rows if segment is None or segment == project])
        existing_revenue = product_total(13, False)
        project_revenue = product_total(13, True)
        revenue = bind("Revenue",existing_revenue+project_revenue)
        material_cost, conv_cost = product_total(14), product_total(15)
        material_cost = bind("Material",material_cost)
        conv_cost = bind("Conversion",conv_cost)
        variable = bind("Variable cost",material_cost+conv_cost)
        existing_ebitda = existing_revenue-product_total(14,False)-product_total(15,False)-fixed
        project_ebitda = project_revenue-product_total(14,True)-product_total(15,True)-project_fixed
        existing_ebitda = bind("Existing EBITDA",existing_ebitda)
        project_ebitda = bind("Project EBITDA",project_ebitda)
        ebitda = bind("EBITDA",existing_ebitda+project_ebitda)
        existing_dep = existing_ppe*p["ExistingDep"]/1200
        existing_ppe -= existing_dep
        depreciation = bind("Depreciation",existing_dep+asset_total(8)+cap_dep)
        rm = material_cost*p["RMdays"]/days if is_manufacturing else expr(0)
        wip = variable*p["WIPdays"]/days*p["WIPcompletion"]/100 if is_manufacturing else expr(0)
        fg = product_total(16)
        rm = bind("RM",rm)
        wip = bind("WIP",wip)
        fg = bind("FG",fg)
        receivables = bind("Receivables",revenue*p["CreditSales"]/100*(p["ARdays"]+collection)/days)
        purchases = hi(0, material_cost+rm-prior["RM"]+wip-prior["WIP"]+fg-prior["FG"])
        creditors = bind("Creditors",purchases*p["CreditPurchases"]/100*p["APdays"]/days)
        business_live = hi(int(profile_activity_has_existing(g)), active)
        other_ca = p["OtherCA"]*business_live
        other_cl = p["OtherCL"]*business_live
        inventory = bind("Inventory",rm+wip+fg)
        gap = bind("Operating gap",inventory+receivables+other_ca-creditors-other_cl)
        raw_limit = revenue*12*p["TurnoverBank"]/100 if p["Method"]=="Turnover" else hi(0,gap-p["Margin"])
        assessed = lo(raw_limit,choose(p["LenderCap"].ge(0.000001),p["LenderCap"],raw_limit))
        eligible_stock = inventory*p["StockEligible"]/100
        eligible_ar = receivables*p["DebtorEligible"]/100
        debtor_dp = eligible_ar*(1-p["DebtorMargin"]/100)
        if p["Deduction"] == "Before stock margin":
            dp = hi(0,eligible_stock-creditors)*(1-p["StockMargin"]/100)+debtor_dp
        else:
            dp = hi(0,eligible_stock*(1-p["StockMargin"]/100)+debtor_dp-creditors)
        assessed = bind("Assessed limit",assessed)
        dp = bind("Drawing power",dp)
        drawable = bind("Drawable CC",lo(dp,assessed,p["CC"]))
        cc_interest = prior["CC"]*p["CCRate"]/1200
        tl_interest = debt_total(4)
        pbt = bind("PBT",ebitda-depreciation-tl_interest-cc_interest-existing_cap)
        if not slot:
            ytd_pbt, ytd_tax = expr(0), expr(0)
        tax = hi(0,ytd_pbt+pbt)*p["Tax"]/100-ytd_tax
        tax = bind("Tax",tax)
        pat = bind("PAT",pbt-tax)
        gst = prior["GST asset"]+asset_total(4)-asset_total(5)
        capital = aggregate("SUM", [r["Amount"]*m.eq(r["Month"]) for r in funding
                                    if r["Type"] in ("Capital","Subsidy") and r["Status"]=="Confirmed"])
        other_debt = aggregate("SUM", [r["Amount"]*m.eq(r["Month"]) for r in funding
                                       if r["Type"]=="Unsecured loan" and r["Status"]=="Confirmed"])
        cfo = pat+depreciation+existing_cap-(inventory-prior["RM"]-prior["WIP"]-prior["FG"])-(
            receivables-prior["Receivables"])-(other_ca-prior["Other CA"])+(creditors-prior["Creditors"])+(
            other_cl-prior["Other CL"])
        cfo = bind("Operating cash flow",cfo)
        cfi = bind("Investing cash flow",asset_total(5)-asset_total(3))
        drawings = p["Drawings"]*business_live
        cff_before_cc = capital+other_debt+debt_total(3)-debt_total(6)-drawings
        before_cc = prior["Cash"]+cfo+cfi+cff_before_cc
        cc = bind("CC",lo(drawable, hi(0, prior["CC"]+p["Buffer"]-before_cc)))
        cff = bind("Financing cash flow",cff_before_cc+cc-prior["CC"])
        cash = bind("Cash",prior["Cash"]+cfo+cfi+cff)
        ppe = existing_ppe+asset_total(9)+capitalised_ppe
        cwip = asset_total(10)+capitalised_cwip
        balances = ppe+cwip+inventory+receivables+other_ca+gst+cash
        capital_balance = prior["Capital"]+capital
        reserves = prior["Reserves"]+pat-drawings
        other_debt_balance = prior["Other debt"]+other_debt
        liabilities = capital_balance+reserves+other_debt_balance+creditors+other_cl+cc+debt_total(7)
        debt_service = tl_interest+debt_total(6)
        break_even = choose(revenue.ge(variable+0.000001), safe(fixed+project_fixed+depreciation, safe(revenue-variable,revenue)),0)
        vals = [m, existing_revenue, project_revenue, revenue, material_cost, conv_cost, variable, revenue-variable, fixed+project_fixed,
                existing_ebitda, project_ebitda, ebitda, depreciation, tl_interest, cc_interest, pbt, tax, pat, rm,
                wip, fg, receivables, other_ca, creditors, other_cl, inventory, gap, assessed, dp, drawable, cc,
                cc-prior["CC"], debt_total(3), debt_total(6), debt_total(5), debt_total(7), asset_total(3),
                asset_total(5), gst, capital, other_debt, drawings, cfo, cfi, cff, cash, hi(0,p["Buffer"]-cash),
                ppe,cwip,capital_balance,reserves,other_debt_balance,balances,liabilities,balances-liabilities,
                pat+depreciation+existing_cap+tl_interest,debt_service,break_even,product_total(17),cash-prior["Cash"]-cfo-cfi-cff,existing_cap,revenue*p["CreditSales"]/100,existing_ppe,capitalised_ppe,capitalised_cwip]
        row = dict(zip(month_fields,g.row(monthly,*(calculated.get(k,v) for k,v in zip(month_fields,vals)))))
        ytd_pbt += row["PBT"]
        ytd_tax += row["Tax"]
        existing_ppe, capitalised_ppe, capitalised_cwip = (row[k] for k in ("Existing PPE","Capitalised PPE","Capitalised CWIP"))
        prior = row
        rows.append(row)
    return rows, maturities


def profile_activity_is_manufacturing(g):
    return any(k=="Industry" and v=="Manufacturing" for k,v in g.sheets["Borrower and Evidence"][1:])


def profile_activity_is_service(g):
    return any(k=="Industry" and v=="Services" for k,v in g.sheets["Borrower and Evidence"][1:])


def profile_activity_has_existing(g):
    return any(row[0]=="Existing" for row in g.sheets["Products"][1:])


FLOWS = ["Existing revenue", "Project revenue", "Revenue", "Material", "Conversion", "Variable cost", "Gross profit", "Fixed cost",
         "Existing EBITDA", "Project EBITDA", "EBITDA", "Depreciation", "TL interest", "CC interest", "PBT",
         "Tax", "PAT", "CC movement", "Loan draw", "Principal", "Capitalised interest", "Capex paid",
         "ITC recovered", "Capital introduced", "Other debt draw", "Drawings", "Operating cash flow",
         "Investing cash flow", "Financing cash flow", "Noncash expensed interest", "CADS", "Debt service"]
BALANCES = ["PPE", "CWIP", "RM", "WIP", "FG", "Inventory", "Receivables", "Other CA", "GST asset", "Cash",
            "Assets", "Capital", "Reserves", "Term debt", "Other debt", "Creditors", "Other CL", "CC",
            "Liabilities and equity", "BS check", "Operating gap", "Assessed limit", "Drawing power", "Drawable CC"]
PEAKS = {"Peak CC":"CC","Peak operating gap":"Operating gap","Peak assessed limit":"Assessed limit",
         "Peak funding gap":"Funding gap"}


RATIO_GUIDE = {
    "Current ratio": ("x","Current assets ÷ current liabilities including term principal due within 12 months."),
    "Quick ratio": ("x","Cash and trade receivables ÷ current liabilities. Inventory, GST credits and other current assets are excluded."),
    "Debt / equity": ("x","Closing funded debt (term loan, cash credit and other debt) ÷ closing net worth."),
    "TOL / TNW": ("x","Funded debt and operating liabilities ÷ modelled tangible net worth. Intangible and group-investment adjustments are outside the model."),
    "Total debt / EBITDA": ("x","Closing funded debt ÷ annual EBITDA."),
    "Interest coverage": ("x","EBIT ÷ finance costs charged to profit and loss."),
    "Gross margin": ("%","Gross profit ÷ revenue."),
    "EBITDA margin": ("%","EBITDA ÷ revenue."),
    "Net profit margin": ("%","Profit after tax ÷ revenue."),
    "ROCE": ("%","EBIT ÷ average capital employed. Capital employed equals assets less current liabilities."),
    "ROE": ("%","Profit after tax ÷ average net worth."),
    "Inventory turnover": ("x","Variable cost of sales ÷ average inventory."),
    "Receivables turnover": ("x","Credit sales ÷ average trade receivables."),
    "DSCR": ("x","Cash accrual available for term debt service ÷ cash term debt service (existing and proposed)."),
}
RATIO_DISCLOSURES = ["Current assets","Quick assets","Current term maturities","Other current liabilities incl CC",
                     "Current liabilities","Net worth","Funded debt","Total outside liabilities","Average capital employed",
                     "Average net worth","Average inventory","Average trade receivables","Credit sales","EBIT","Finance costs"]
DSCR_RUN = ["PAT","Depreciation","Noncash expensed interest","TL interest","CADS","Principal","Debt service","DSCR"]


def annual_case(g, tag, monthly, fy, opening, maturities):
    name = "Annual "+tag
    keys = (["Financial year"]+FLOWS+BALANCES+list(PEAKS)+["Lowest cash","Break-even sales","Cash check"]
            +RATIO_DISCLOSURES+list(RATIO_GUIDE))
    g.header(name, keys)
    rows = []
    opening_assets = sum(opening[k] for k in ("PPE","RM","WIP","FG","Receivables","OtherCA","GST","Cash"))
    opening_current_liab = opening["Creditors"]+opening["OtherCL"]+opening["CC"]+maturities[0]
    previous = {
        "Capital employed": opening_assets-opening_current_liab,
        "Net worth": opening["Capital"]+opening["Reserves"],
        "Inventory": opening["RM"]+opening["WIP"]+opening["FG"],
        "Receivables": opening["Receivables"],
    }
    for offset in range(0,len(monthly),12):
        block = monthly[offset:offset+12]
        row_number = offset//12+1
        label = f"FY {fy+offset//12}-{str(fy+offset//12+1)[-2:]}"
        formulas = {}
        values = {}

        def set_value(key, expression):
            formulas[key] = expression
            address = xl_rowcol_to_cell(row_number, keys.index(key), True, True)
            values[key] = Expr(expression.value, f"'{name}'!{address}")

        for key in FLOWS:
            if key not in {"CADS","Debt service"}:
                set_value(key,sum_col(block,key))
        for key in BALANCES:
            set_value(key,block[-1][key])
        for key, monthly_key in PEAKS.items():
            set_value(key,aggregate("MAX",[r[monthly_key] for r in block]))
        set_value("Lowest cash",aggregate("MIN",[r["Cash"] for r in block]))
        set_value("Cash check",sum_col(block,"Cash check"))
        v = values
        set_value("CADS",v["PAT"]+v["Depreciation"]+v["Noncash expensed interest"]+v["TL interest"])
        set_value("Debt service",v["Principal"]+v["TL interest"])
        contribution = safe(v["Revenue"]-v["Variable cost"],v["Revenue"])
        set_value("Break-even sales",choose(contribution.ge(0.000001),safe(v["Fixed cost"]+v["Depreciation"],contribution),0))

        set_value("Current assets",v["Inventory"]+v["Receivables"]+v["Other CA"]+v["GST asset"]+hi(0,v["Cash"]))
        set_value("Quick assets",v["Receivables"]+hi(0,v["Cash"]))
        set_value("Current term maturities",maturities[offset+12])
        set_value("Other current liabilities incl CC",v["Creditors"]+v["Other CL"]+v["CC"]+hi(0,0-v["Cash"]))
        set_value("Current liabilities",v["Other current liabilities incl CC"]+v["Current term maturities"])
        set_value("Net worth",v["Capital"]+v["Reserves"])
        set_value("Funded debt",v["Term debt"]+v["Other debt"]+v["CC"])
        set_value("Total outside liabilities",v["Funded debt"]+v["Creditors"]+v["Other CL"])
        capital_employed = v["Assets"]+hi(0,0-v["Cash"])-v["Current liabilities"]
        set_value("Average capital employed",(previous["Capital employed"]+capital_employed)/2)
        set_value("Average net worth",(previous["Net worth"]+v["Net worth"])/2)
        set_value("Average inventory",(previous["Inventory"]+v["Inventory"])/2)
        set_value("Average trade receivables",(previous["Receivables"]+v["Receivables"])/2)
        set_value("Credit sales",sum_col(block,"Credit sales"))
        set_value("EBIT",v["EBITDA"]-v["Depreciation"])
        set_value("Finance costs",v["TL interest"]+v["CC interest"]+v["Noncash expensed interest"])

        for key,numerator,denominator in [
            ("Current ratio","Current assets","Current liabilities"),
            ("Quick ratio","Quick assets","Current liabilities"),
            ("Debt / equity","Funded debt","Net worth"),
            ("TOL / TNW","Total outside liabilities","Net worth"),
            ("Total debt / EBITDA","Funded debt","EBITDA"),
            ("Interest coverage","EBIT","Finance costs"),
            ("Gross margin","Gross profit","Revenue"),
            ("EBITDA margin","EBITDA","Revenue"),
            ("Net profit margin","PAT","Revenue"),
            ("ROCE","EBIT","Average capital employed"),
            ("ROE","PAT","Average net worth"),
            ("Inventory turnover","Variable cost","Average inventory"),
            ("Receivables turnover","Credit sales","Average trade receivables"),
            ("DSCR","CADS","Debt service"),
        ]:
            set_value(key,ratio(v[numerator],v[denominator]))
        rows.append(dict(zip(keys,g.row(name,label,*(formulas[k] for k in keys[1:])))))
        previous = {"Capital employed":capital_employed,"Net worth":v["Net worth"],"Inventory":v["Inventory"],
                    "Receivables":v["Receivables"]}
    return rows


def make_statements(g):
    source = g.sheets["Annual 1"]
    annual = {}
    dates = [row[0] for row in source[1:]]
    for col, key in enumerate(source[0][1:],1):
        annual[key] = [Expr(row[col].value,f"'Annual 1'!{xl_rowcol_to_cell(i,col,True,True)}")
                       for i,row in enumerate(source[1:],1)]
    sections = {
        "Profit and Loss": FLOWS[:FLOWS.index("PAT")+1],
        "Balance Sheet": BALANCES[:20]+["Current assets","Current term maturities","Current liabilities","Net worth"],
        "Cash Flow": ["PAT","Depreciation","Operating cash flow","Capex paid","ITC recovered","Investing cash flow",
                      "Capital introduced","Other debt draw","Loan draw","Principal","CC movement","Drawings",
                      "Financing cash flow","Cash","Cash check"],
        "CMA and Drawing Power": ["Revenue","RM","WIP","FG","Inventory","Receivables","Other CA","Creditors","Other CL",
                                  "Operating gap","Assessed limit","Drawing power","Drawable CC","CC","Peak CC",
                                  "Peak operating gap","Peak assessed limit","Current ratio"],
        "Debt and Viability": ["Loan draw","Principal","TL interest","Capitalised interest","Term debt","CADS","Debt service",
                               "DSCR","Break-even sales","Debt / equity","Lowest cash","Peak funding gap"],
        "Financial Ratios": list(RATIO_GUIDE),
        "Ratio Components": RATIO_DISCLOSURES,
        "DSCR Working": DSCR_RUN,
    }
    for name, items in sections.items():
        g.header(name,["Particulars",*dates])
        for key in items:
            g.row(name,key,*annual[key])

    g.header("Ratio Definitions", ["Metric","Unit","Computation basis"])
    for label,(unit,basis) in RATIO_GUIDE.items():
        g.row("Ratio Definitions",label,unit,basis)
    g.row("Ratio Definitions","Minimum DSCR","x","Minimum of annual DSCR in financial years with cash term debt service.")
    g.row("Ratio Definitions","Overall DSCR","x","Sum of CADS in debt-service years ÷ total cash term debt service in those years.")
    # Link the base-case aggregate metrics to the same formula cells used in sensitivity.
    base_sensitivity = g.sheets["Sensitivity"][1]
    g.header("DSCR Summary",["Measure","Value"])
    for col,key in [(1,"Minimum DSCR"),(2,"Overall DSCR")]:
        g.row("DSCR Summary",key,Expr(base_sensitivity[col].value,f"'Sensitivity'!{xl_rowcol_to_cell(1,col,True,True)}"))


MONEY = '#,##0.00;[Red](#,##0.00);0.00'
PERCENT_POINTS = '0.0"%"'
PERCENT_FRACTIONS = '0.0%'
PCT_KEYS = {"CCRate","Tax","StockMargin","DebtorMargin","StockEligible","DebtorEligible","WIPcompletion",
            "CreditSales","CreditPurchases","Escalation","PriceGrowth","CostGrowth","ExistingDep","TurnoverBank",
            "VolumeShock","CostShock"}
PCT_HEADERS = {"Practical","Loss","Growth","Depreciation","Rate","Volume","Fixed"}
INDEX_KEYS = {"FY","Years","Start","Delay","Extend"}
METHOD_NOTE = (
    "Amounts are in INR lakh unless indicated. Projections use April–March periods, monthly operating cycle "
    "balances, annual WDV rates applied monthly, and annual effective tax on positive cumulative FY income "
    "without loss carry-forward or deferred tax. Monthly cash follows movements in working capital. GST ITC "
    "on capex is modelled as a cash benefit at the stated lag. Confirm monetisation timing independently. "
    "Confirmed subsidy is modelled as a capital reserve contribution on receipt. Unsecured funding is "
    "modelled as interest-free with no amortisation unless entered as a separate debt facility. "
    "Term interest is computed on opening balance plus current draw, before principal. EMI uses reducing "
    "balance principal with interest settled monthly. First instalment and funding dates remain fixed "
    "in commissioning sensitivity. Operating cycle funding is bounded by assessment, drawing power and "
    "requested limit. Break-even uses overhead plus depreciation and excludes finance costs. "
    "DSCR uses PAT plus depreciation, expensed noncash term interest and cash term interest, divided by "
    "scheduled principal plus cash interest on existing and proposed term debt. Cash credit interest stays "
    "deducted in PAT. Overall DSCR uses aggregate accrual and debt service for projected years with term debt service. "
    "The loan schedule includes 12 additional months to compute the last projected year's current term "
    "maturities. Ratio values display N/A when the denominator is zero or negative. Negative cash indicates "
    "an unfunded requirement. For liquidity ratios it is treated as an additional current funding requirement. "
    "Narrative evidence and eligibility parameters require borrower and lender confirmation."
)


def ratio_unit(label):
    if label in {"Overall DSCR","Minimum DSCR"}:
        return "x"
    return RATIO_GUIDE.get(label,("", ""))[0]


def ratio_text(value, unit):
    if isinstance(value,str):
        return value
    return f"{value:.1%}" if unit == "%" else f"{value:,.2f}x"


def cell_format(sheet, header, row, col):
    metric = row[0] if col and sheet in {"Financial Ratios","Debt and Viability","DSCR Working","DSCR Summary",
                                        "CMA and Drawing Power"} else header
    unit = ratio_unit(metric)
    if unit:
        return "fraction" if unit == "%" else "multiple"
    if sheet == "Assumptions" and col == 1:
        return "points" if row[0] in PCT_KEYS else "integer" if row[0] in INDEX_KEYS else "money"
    if sheet == "Products" and header == "Utilisation":
        return "points"
    if sheet.startswith("Volumes ") and header == "Utilisation":
        return "fraction"
    if sheet in {"Products","Project Costs","Debt Inputs","Seasonality"} and header in PCT_HEADERS:
        return "points"
    if header in {"Month","Model month","Draw","First","Tenor","Frequency","Ramp","Recovery"}:
        return "integer"
    return "money"


def workbook(g):
    out = BytesIO()
    with xlsxwriter.Workbook(out, {"in_memory": True, "strings_to_formulas":False, "strings_to_urls":False}) as wb:
        head = wb.add_format({"bg_color":"#13344C","font_color":"#FFFFFF","bold":True,"text_wrap":True,
                              "valign":"vcenter"})
        formats = {k:wb.add_format({"num_format":v}) for k,v in
                   {"money":MONEY,"points":PERCENT_POINTS,"fraction":PERCENT_FRACTIONS,
                    "integer":"0","multiple":'#,##0.00"x"'}.items()}
        inputs = {k:wb.add_format({"num_format":v.num_format,"font_color":"#0058A3","bg_color":"#EEF7FC"})
                  for k,v in formats.items()}
        meta = wb.add_worksheet("Read Me")
        meta.set_column(0,0,110)
        meta.write(0,0,"Project Report Tool  |  Workbook guide",head)
        meta.write(1,0,METHOD_NOTE,wb.add_format({"text_wrap":True,"valign":"top"}))
        meta.set_row(1,215)
        meta.write(3,0,"Blue numeric cells are editable. Rebuild in the app for structural changes and matching PDFs.")
        meta.write(4,0,"All five scenario schedules use the same formulas as the Streamlit calculations.")
        meta.write(5,0,"Set start dates and the projection period in the app, then regenerate the workbook and PDF.")
        order = ["Sources and Uses","Projection Timeline","Profit and Loss","Balance Sheet","Cash Flow","CMA and Drawing Power",
                 "Financial Ratios","DSCR Working","DSCR Summary","Debt and Viability","Sensitivity"]
        for name in order + [name for name in g.sheets if name not in order]:
            headers,*rows = g.sheets[name]
            ws = wb.add_worksheet(name)
            ws.freeze_panes(1,1)
            ws.hide_gridlines(2)
            ws.set_row(0,32)
            for c, label in enumerate(headers):
                width = 28 if c==0 else max(14,min(24,len(label)+2))
                if name in {"Borrower and Evidence","Milestones and Annexures"}:
                    width = 42 if c==0 else 70
                elif name == "Ratio Definitions" and c==2:
                    width = 118
                ws.set_column(c,c,width)
                ws.write_string(0,c,label,head)
            for i,row in enumerate(rows,1):
                for j,value in enumerate(row):
                    kind = cell_format(name,headers[j],row,j)
                    if isinstance(value,Expr):
                        ws.write_formula(i,j,"="+value.formula,formats[kind],value.value)
                    elif isinstance(value,(int,float)):
                        ws.write_number(i,j,value,inputs[kind])
                    else:
                        ws.write_string(i,j,str(value)[:32767])
            if rows:
                ws.autofilter(0,0,len(rows),len(headers)-1)
            ws.set_landscape()
            ws.fit_to_pages(1,0)
            ws.repeat_rows(0)
            if name in {"Annual 1","Monthly 1"}:
                col = headers.index("BS check")
                flag = wb.add_format({"bg_color":"#FDE4E2","font_color":"#A12018"})
                for op, limit in [(">",0.00001),("<",-0.00001)]:
                    ws.conditional_format(1,col,len(rows),col,{"type":"cell","criteria":op,"value":limit,"format":flag})
    return out.getvalue()


def pdf_report(g, profile, settings, kind, checks):
    out = BytesIO()
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle("TableText",fontName="Helvetica",fontSize=8,leading=10,wordWrap="CJK"))
    styles.add(ParagraphStyle("TableNumber",parent=styles["TableText"],alignment=TA_RIGHT))
    styles.add(ParagraphStyle("TableHead",parent=styles["TableText"],textColor=colors.white,fontName="Helvetica-Bold"))
    for key in ("Title","Heading1","Heading2"):
        styles[key].textColor = colors.HexColor("#13344C")
    story = []

    def para(t, style="BodyText"):
        text = str(t).replace("₹","INR ").replace("×"," x ")
        return Paragraph(escape(text).replace("\n","<br/>"),styles[style])

    def section(t):
        story.extend([Spacer(1,9),para(t,"Heading2")])

    def table(headers, rows, widths=None):
        width = landscape(A4)[0]-72
        width_list = widths or [width/len(headers)]*len(headers)
        items = [[para(h,"TableHead") for h in headers]]
        for row in rows:
            items.append([para(f"{v:,.2f}" if isinstance(v,float) else v,
                               "TableNumber" if isinstance(v,(int,float)) else "TableText") for v in row])
        t = LongTable(items,colWidths=width_list,repeatRows=1,hAlign="LEFT")
        t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#13344C")),
                              ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#EDF4F8")]),
                              ("VALIGN",(0,0),(-1,-1),"TOP"),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
        story.extend([t,Spacer(1,6)])

    def sheet(name, columns=None):
        df = g.frame(name)
        if columns:
            df = df[columns]
        if name in {"Monthly 1","Loans 1"}:
            df = df.assign(Month=df["Month"].map(
                lambda month: month_date(settings["FY"],int(month)-1).strftime("%b %Y")))
        if df.empty:
            story.append(para("No entries supplied."))
            return
        df = formatted_ratios(df)
        if df.shape[1]>8:
            for left in range(1,df.shape[1],7):
                part=df.iloc[:,[0,*range(left,min(left+7,df.shape[1]))]]
                table(part.columns,part.itertuples(index=False,name=None))
        else:
            if name == "Debt Inputs":
                df["Rate"] = df["Rate"].map(lambda v: f"{v:,.1f}%")
            table(df.columns,df.itertuples(index=False,name=None))

    identity = profile["identity"]
    full = kind not in (REPORTS[1],REPORTS[3])
    story.extend([para(kind,"Title"),para(identity["Borrower"] or "Borrower name pending","Heading1"),
                  para(f'{identity["Proposal"]}  /  {identity["Industry"]}  /  {identity["Location"]}'),
                  para(f'Prepared for {identity["Bank and branch"] or "Bank and branch pending"}  |  {identity["Report date"]}'),
                  para(f'Commercial start {month_date(settings["FY"],settings["Start"]-1):%B %Y}  |  INR lakh')])
    section("Executive summary and facility request")
    sheet("Sources and Uses")
    notes = profile["notes"]
    story.append(para(notes["Proposal and repayment rationale"] or "Proposal narrative awaiting input."))
    if full:
        section("Borrower and project details")
        table(["Particulars","Details"],list(identity.items()))
        for key in NOTES:
            if notes[key]:
                section(key)
                story.append(para(notes[key]))
        section("Implementation schedule")
        table(["Milestone","Target date","Dependency / evidence"],[list(r.values()) for r in profile["milestones"]])
        section("Historical and current estimates")
        sheet("Historical Results")
        section("Project cost and GST treatment")
        sheet("Project Cost Analysis")
        section("Promoter contribution and other funds")
        sheet("Funding Inputs")
        section("Term loan terms and existing facilities")
        sheet("Debt Inputs")
        section("Product-wise operating assumptions")
        sheet("Products")
    if kind == REPORTS[2]:
        section("Existing and incremental operating performance")
        sheet("Annual 1",["Financial year","Existing revenue","Project revenue","Revenue",
                          "Existing EBITDA","Project EBITDA","EBITDA"])
    if kind == REPORTS[4]:
        section("Viability appraisal")
        table(["Area","Evidence and appraisal basis"],
              [(k,notes[k] or "Evidence awaiting input") for k in ("Project scope and technical feasibility",
               "Market and sales evidence","Risks and mitigation")])
    if kind == REPORTS[5]:
        section("Scheme eligibility, contribution and subsidy")
        story.append(para(notes["Scheme and eligibility"] or "Scheme details awaiting lender confirmation."))
    if kind == REPORTS[3]:
        section("Historical results and current estimates")
        sheet("Historical Results")
        story.append(para(notes["Working capital basis"] or "Working capital basis awaiting lender confirmation."))
    schedules = ("CMA and Drawing Power", "Profit and Loss", "Balance Sheet", "Cash Flow",
                 "Financial Ratios","DSCR Working","Debt and Viability") if kind != REPORTS[1] else (
                     "Profit and Loss","Financial Ratios","DSCR Working")
    for schedule in schedules:
        story.append(PageBreak())
        section(schedule)
        sheet(schedule)
        if schedule == "DSCR Working":
            sheet("DSCR Summary")
    if full or kind == REPORTS[3]:
        story.append(PageBreak())
        section("Sensitivity and liquidity")
        sheet("Sensitivity")
        section("Month-wise cash flow and funding")
        sheet("Monthly 1",["Month","Capex paid","Capital introduced","Loan draw","Principal","CC","Cash","Funding gap"])
        section("Month-wise term loan repayment")
        story.append(para("The final 12 months are a loan-only look-ahead for current term maturities."))
        sheet("Loans 1")
        section("Annexure register")
        table(["Annexure","Status","Evidence / reference"],[list(r.values()) for r in profile["annexures"]])
    section("Final review")
    table(["Reconciliation","Result"],[(k,v) for k,v in checks])
    section("Projection basis")
    story.append(para(METHOD_NOTE))
    story.append(para("Appraisal references: SBI’s Know Your Lender, Grow Your Business checklist and "
                      "SIDBI’s Environmental and Social Risk Management Framework, Annexure IV. "
                      "Use the branch’s prescribed statements and eligibility basis where applicable."))


    def footer(canvas, doc):
        canvas.setFillColor(colors.HexColor("#35566C"))
        canvas.setFont("Helvetica",8)
        canvas.drawString(36,24,f"{identity['Borrower'][:80]}  |  {kind}")
        canvas.drawRightString(landscape(A4)[0]-36,24,f"Page {doc.page}")

    SimpleDocTemplate(out,pagesize=landscape(A4),leftMargin=36,rightMargin=36,topMargin=32,bottomMargin=36,
                      title=kind,author="Project Report Tool").build(story,onFirstPage=footer,onLaterPages=footer)
    return out.getvalue()


def review(g, settings):
    base = g.frame("Monthly 1")
    sources = g.frame("Sources and Uses").set_index("Particulars")["INR lakh"]
    debts = g.frame("Loans 1")
    debt_diff = (debts["Opening"]+debts["Draw"]+debts["Capitalised interest"]-debts["Principal"]-debts["Closing"]).abs().max()
    def status(value):
        return "Reconciled" if abs(value)<0.00001 else f"Difference {value:,.2f}"
    return [
        ("Project cost and confirmed means of finance",status(sources["Funding surplus / (shortfall)"])),
        ("Physical product quantities",status(base["Production balance check"].abs().max())),
        ("Loan closing balances",status(debt_diff if not debts.empty else 0)),
        ("Balance sheet",status(base["BS check"].abs().max())),
        ("Cash flow and balance sheet cash",status(base["Cash check"].abs().max())),
        ("Cash credit usage versus requested limit",status(max(0,base["CC"].max()-settings["CC"]))),
        ("Peak additional cash required",f'{base["Funding gap"].max():,.2f}'),
        ("Term balance at end of projections",f'{base["Term debt"].iloc[-1]:,.2f}'),
        ("PDF / workbook amounts","Generated from the same calculation model"),
    ]


# Shared input controls and model validation

def profile_defaults():
    return {
        "identity": {"Borrower":"","Constitution":"Proprietorship","Industry":"Manufacturing",
                     "Proposal":"Establishment","Location":"","Bank and branch":"",
                     "Report date":datetime.now(timezone(timedelta(hours=5,minutes=30))).date().isoformat(),"Prepared by":""},
        "notes": dict.fromkeys(NOTES,""),
        "products": [PRODUCT.copy()],
        "costs": [COST.copy()],
        "funding": [FUND.copy()],
        "loans": [LOAN.copy()],
        "opening": OPEN.copy(),
        "season": [dict(SEASON,Month=m) for m in MONTHS],
        "historical": [],
        "milestones": [{"Item":m,"Status":"","Evidence":""} for m in
                       ["Premises ready","Promoter funds brought in","Machinery ordered",
                        "Delivery and installation","Approvals and power","Trial production","Commercial operations"]],
        "annexures": [{"Item":m,"Status":"","Evidence":""} for m in ANNEXURES],
    }


def editor(st, records, schema, key, selects=None, fixed=False, signed=()):
    config = {}
    selects = selects or {}
    for col, default in schema.items():
        if col in selects:
            config[col] = st.column_config.SelectboxColumn(col,options=selects[col],required=True,default=default)
        elif isinstance(default,(int,float)):
            integer = isinstance(default,int)
            point = col in PCT_HEADERS or col=="Utilisation"
            pct_max = 100. if col in {"Practical","Utilisation","Loss","Depreciation","Rate"} else None
            config[col] = st.column_config.NumberColumn(
                col, min_value=None if col in signed else (0 if integer else 0.0), max_value=pct_max,
                required=True, default=default, step=1 if integer else 0.01,
                format="%d" if integer else "%.1f%%" if point else "%.2f")
        else:
            config[col] = st.column_config.TextColumn(col,max_chars=2000)
    raw = st.data_editor(pd.DataFrame(records,columns=list(schema)),key=key,hide_index=True,
                         column_config=config,num_rows="fixed" if fixed else "dynamic",width="stretch")
    rows = []
    for row in raw.to_dict("records"):
        cleaned = {}
        for k,v in schema.items():
            item = row[k]
            if pd.isna(item):
                item = v if isinstance(v,(int,float)) or k in selects else ""
            cleaned[k] = (type(v)(item) if isinstance(v,(int,float)) else str(item).strip())
        rows.append(cleaned)
    return rows


def validation(profile, model):
    errors = []
    if len(profile["products"])>25 or len(profile["costs"])>30 or len(profile["funding"])>30 or len(profile["loans"])>12:
        errors.append("Use at most 25 products, 30 cost items, 30 funding lines and 12 loan tranches per project.")
    for name in ("products","costs","funding","loans","season"):
        for r in profile[name]:
            for v in r.values():
                if isinstance(v,(int,float)) and (not math.isfinite(v) or abs(v)>1e9):
                    errors.append(f"{name.title()} contains an invalid or excessive numeric value.")
    for r in profile["products"]:
        if not r["Product"] or r["Ramp"]<1:
            errors.append("Each product needs a name and at least one ramp month.")
    for r in profile["costs"]:
        if not r["Item"] or r["ITC"]>r["GST"] or not 1<=r["Month"]<=240 or r["Recovery"]>60:
            errors.append("Each cost needs a name, payment month 1–240, recovery lag up to 60 months, and ITC within GST.")
    for r in profile["funding"]:
        if not r["Source"] or not 1<=r["Month"]<=240:
            errors.append("Each funding line needs a source name and receipt month 1–240.")
    for r in profile["loans"]:
        if (not r["Facility"] or r["First"]<1 or r["Frequency"] not in (1,2,3,6,12)
                or not 1<=r["Tenor"]<=240 or r["First"]+(r["Tenor"]-1)*r["Frequency"]>300
                or (r["Scope"]=="Project" and not 1<=r["Draw"]<=r["First"])):
            errors.append("Loan needs a name, valid draw and first instalment, frequency 1/2/3/6/12, and final instalment within 300 months.")
    if model["Start"]>model["Years"]*12 and not model["Extend"]:
        errors.append("Commercial operations start after the selected projection period.")
    if abs(sum(r["OpeningStock"] for r in profile["products"])-profile["opening"]["FG"])>=0.00001:
        errors.append("Product opening stock values must equal opening finished goods / trading stock in the Balance Sheet.")
    if any(r["OpeningStock"] and not r["OpeningUnits"] for r in profile["products"]):
        errors.append("Every valued opening product stock requires an opening quantity.")
    return list(dict.fromkeys(errors))


def formatted_ratios(df):
    view = df.copy()
    if "Particulars" in view:
        units = view["Particulars"].map(ratio_unit)
        if units.any():
            for name in view.columns[1:]:
                view[name] = [ratio_text(value,unit) if unit else f"{value:,.2f}" if isinstance(value,float) else value
                              for value,unit in zip(view[name],units)]
    else:
        for name in view.columns:
            if ratio_unit(name):
                view[name] = view[name].map(lambda value: ratio_text(value,ratio_unit(name)))
    if list(view.columns)==["Measure","Value"] and all(view["Measure"].map(ratio_unit)):
        view["Value"] = [ratio_text(value,ratio_unit(label)) for label,value in view.itertuples(index=False,name=None)]
    return view


def display(st, df):
    if df.empty:
        st.info("No records entered.")
        return
    df = formatted_ratios(df)
    formats = {col:("{:,.0f}" if col in {"Month","Model month"} else "{:,.2f}")
               for col in df.select_dtypes(include="number").columns}
    st.dataframe(df.style.format(formats,na_rep=""),hide_index=True,width="stretch")


# Tab 1 — Project start and financial year

CALENDAR_MONTHS = tuple(calendar.month_name[1:])


def start_assumptions(year, month, opening_fy):
    """Translate a calendar start date to the April-based model timeline."""
    start = (year-opening_fy)*12+month-3
    if not 1<=start<=240:
        raise ValueError("Choose a forecast opening year within 20 financial years of the selected start date.")
    return {"FY":opening_fy,"Start":start}


def stage_dates(st):
    st.subheader("Project start date")
    st.caption("Projected sales from the new project begin in the selected month. The financial forecast follows April–March years.")
    saved = st.session_state.get("start_dates",st.session_state.get("assumptions",DEFAULT))
    current_start = month_date(saved["FY"],saved["Start"]-1)
    with st.form("start_date_inputs"):
        left,right = st.columns(2)
        year = left.number_input("Starting calendar year",2000,2100,current_start.year)
        name = right.selectbox("Starting calendar month",CALENDAR_MONTHS,index=current_start.month-1)
        month = CALENDAR_MONTHS.index(name)+1
        with st.expander("Earlier forecast opening year"):
            override = st.number_input("Opening financial year (0 = automatic)",0,2100,
                                       saved["FY"] if saved["FY"] < current_start.year-int(current_start.month<4) else 0)
            st.caption("Use an earlier April when capital expenditure, promoter funding or loan drawdowns precede the starting financial year.")
        submit = st.form_submit_button("Save start date",type="primary")
    if submit:
        project_fy = int(year)-int(month<4)
        try:
            if override and not 1999<=override<=project_fy:
                raise ValueError("The opening financial year must be 1999 or later and cannot follow the starting financial year.")
            dates = start_assumptions(int(year),month,int(override) or project_fy)
        except ValueError as exc:
            st.error(str(exc))
        else:
            st.session_state["start_dates"] = dates
            if any(saved[key]!=dates[key] for key in dates):
                st.session_state.pop("model",None)
                st.session_state.pop("exports",None)
            saved = dates
            st.success("Start date saved.")
    commercial = month_date(saved["FY"],saved["Start"]-1)
    st.write(f'**Commercial start** {commercial:%B %Y}  ·  '
             f'**Forecast opening** April {saved["FY"]}  ·  **Operating start** model month {saved["Start"]}')


# Tab 2 — Borrower, project and funding inputs

def stage_one(st):
    initial = profile_defaults()
    st.subheader("Borrower and project")
    st.caption("Use INR lakh for financial amounts. Product selling prices and unit costs are in INR.")
    dates = st.session_state.get("start_dates",st.session_state.get("assumptions",DEFAULT))
    st.caption(f'Month 1 for scheduled cash flows is April {dates["FY"]}, as set in Start Date.')
    with st.form("project_inputs"):
        identity = {}
        left,right = st.columns(2)
        fields = {
            "Constitution":["Proprietorship","Partnership","LLP","Private limited company","Public limited company",
                            "Co-operative society","Trust / society","Other"],
            "Industry":["Manufacturing","Trading","Services"],
            "Proposal":["Establishment","Expansion","Modernisation","Working capital renewal / enhancement"],
        }
        for i, (k,v) in enumerate(initial["identity"].items()):
            with (left if i%2==0 else right):
                if k in fields:
                    identity[k] = st.selectbox(k,fields[k])
                elif k=="Report date":
                    identity[k] = st.date_input(k,date.fromisoformat(v)).isoformat()
                else:
                    identity[k] = st.text_input(k,v,max_chars=160)
        initial["identity"] = identity
        with st.expander("DPR narrative and supporting evidence"):
            for k, hint in NOTES.items():
                initial["notes"][k] = st.text_area(k,placeholder=hint,max_chars=4000)
        with st.expander("Products, capacity, pricing and cost",expanded=True):
            st.caption("Capacity is per month. Practical, utilisation, loss and growth are percentages. Ramp is measured in months. OpeningStock is the carrying value in INR lakh. Table entries start with an illustrative example.")
            initial["products"] = editor(st,initial["products"],PRODUCT,"products",{"Segment":["Project","Existing"]})
        with st.expander("Project cost, capital and borrowing",expanded=True):
            st.caption("Month 1 is April of the opening FY. Recovery is the number of months after payment. Tenor is the number of instalments.")
            initial["costs"] = editor(st,initial["costs"],COST,"costs")
            initial["funding"] = editor(st,initial["funding"],FUND,"funding",
                                        {"Type":["Capital","Subsidy","Unsecured loan"],"Status":["Confirmed","Expected"]})
            initial["loans"] = editor(st,initial["loans"],LOAN,"loans",
                                      {"Scope":["Project","Existing"],"Method":["Equal principal","Reducing balance EMI"],
                                       "Interest":["Pay monthly","Capitalise until first instalment"]})
            st.caption("Existing loan amounts are the opening term debt. Enter existing cash credit and non-amortising debt below.")
        with st.expander("Opening balances and historical financials"):
            opening_grid = st.columns(4)
            for i,k in enumerate(OPEN):
                with opening_grid[i%4]:
                    initial["opening"][k] = st.number_input(k,value=0.,step=0.01,format="%.2f",key=f"opening_{k}")
            initial["historical"] = editor(st,initial["historical"],HISTORY,"historical",
                                           {"Basis":["Audited actual","Provisional actual","Current-year estimate","Projection"]},
                                           signed=("EBITDA","PAT","NetWorth"))
        with st.expander("Milestones and annexure register"):
            schema = {"Item":"","Status":"","Evidence":""}
            initial["milestones"] = editor(st,initial["milestones"],schema,"milestones",fixed=True)
            initial["annexures"] = editor(st,initial["annexures"],schema,"annexures",fixed=True)
        with st.expander("Monthly seasonality"):
            st.caption("Use 100% for a normal month. Volume multipliers remain subject to practical capacity.")
            initial["season"] = editor(st,initial["season"],SEASON,"season",fixed=True)
        committed = st.form_submit_button("Save project inputs",type="primary")
    if committed:
        errors = validation(initial,dict(st.session_state.get("assumptions",DEFAULT),FY=dates["FY"],Start=dates["Start"],Extend=1))
        if errors:
            for error in errors:
                st.error(error)
        else:
            st.session_state["project"] = initial
            st.session_state.pop("model",None)
            st.session_state.pop("exports",None)
            st.success("Project inputs saved. Continue to Projections and CMA.")
    if "project" in st.session_state:
        label = st.session_state["project"]["identity"]["Borrower"] or "Unnamed project"
        st.caption(f"Saved borrower · {label}")


# Tab 3 — Forecast model and CMA review

def stage_two(st):
    st.subheader("Projection period and lender assumptions")
    dates = st.session_state.get("start_dates",st.session_state.get("assumptions",DEFAULT))
    start = month_date(dates["FY"],dates["Start"]-1)
    st.caption(f'Commercial start {start:%B %Y}  ·  Forecast opening April {dates["FY"]}. Edit these in Start Date.')
    with st.form("forecast_inputs"):
        values = dict(DEFAULT,FY=dates["FY"],Start=dates["Start"])
        left,right = st.columns(2)
        with left:
            horizon = st.selectbox("Projection period",["3 years","5 years","7 years","Custom"],index=2)
            custom = st.number_input("Custom number of years",1,25,7)
            values["Years"] = int(custom if horizon=="Custom" else horizon.split()[0])
        with right:
            values["Extend"] = int(st.checkbox("Extend through final scheduled loan and project cash milestone",value=False))
        for title, keys in {
            "Operating costs and tax":["Tax","Fixed","ExistingFixed","FixedBefore","Escalation","PriceGrowth","CostGrowth",
                                       "ExistingDep","Drawings","Buffer"],
            "Operating cycle and lender assessment":["CC","ExistingCCLimit","CCRate","Margin","StockMargin","DebtorMargin","StockEligible",
                "DebtorEligible","RMdays","WIPdays","WIPcompletion","FGdays","ARdays","APdays","CreditSales",
                "CreditPurchases","OtherCA","OtherCL","LenderCap","TurnoverBank"],
            "Sensitivity cases":["VolumeShock","CostShock","ARShock","Delay"],
        }.items():
            with st.expander(title,expanded=title.startswith("Operating cycle")):
                cols = st.columns(3)
                for i,k in enumerate(keys):
                    integer = k=="Delay"
                    maximum = 60 if integer else 100. if k in PCT_KEYS else 1e7
                    with cols[i%3]:
                        values[k] = st.number_input(LABELS[k],min_value=0 if integer else 0.,
                                                    max_value=maximum,value=DEFAULT[k],step=1 if integer else 0.1,
                                                    format="%d" if integer else "%.1f" if k in PCT_KEYS else "%.2f")
                if title.startswith("Operating cycle"):
                    values["Method"] = st.selectbox("Working capital assessment method",["Operating cycle","Turnover"])
                    values["Deduction"] = st.selectbox("Deduct creditors in drawing power",["After margin","Before stock margin"])
        run = st.form_submit_button("Calculate projections",type="primary")
    if run:
        project = st.session_state.get("project")
        if project is None:
            st.info("Save the project inputs in Tab 2 first.")
        else:
            errors = validation(project,values)
            if errors:
                for error in errors:
                    st.error(error)
            else:
                with st.spinner("Calculating monthly forecasts and sensitivities"):
                    g = build(project,values)
                    st.session_state["assumptions"] = values
                    st.session_state["model"] = g
                    st.session_state.pop("exports",None)
    g = st.session_state.get("model")
    if g is None:
        return
    data = g.frame("Annual 1")
    sensitivity = g.frame("Sensitivity").iloc[0]
    a,b,c,d,e = st.columns(5)
    a.metric("Projected financial years",str(len(data)))
    b.metric("Overall DSCR",ratio_text(sensitivity["Overall DSCR"],"x"))
    c.metric("Peak CC draw",f'₹{sensitivity["Peak CC"]:,.2f} lakh')
    d.metric("Peak cash shortfall",f'₹{sensitivity["Peak funding gap"]:,.2f} lakh')
    e.metric("Minimum DSCR",ratio_text(sensitivity["Minimum DSCR"],"x"))
    st.line_chart(data.set_index("Financial year")[["Revenue","EBITDA","PAT"]],height=265)
    schedule = st.selectbox("Review schedule",["Financial Ratios","DSCR Working","DSCR Summary","Ratio Components",
                              "Ratio Definitions","Projection Timeline","Sources and Uses","Profit and Loss","Balance Sheet","Cash Flow",
                              "CMA and Drawing Power","Debt and Viability","Sensitivity","Project Cost Analysis","Monthly 1","Loans 1",
                              "Volumes 1","Assets 1","Historical Results"])
    display(st,g.frame(schedule))
    with st.expander("Model checks and projection basis"):
        display(st,pd.DataFrame(review(g,st.session_state["assumptions"]),columns=["Check","Result"]))
        st.caption(METHOD_NOTE)


# Tab 4 — Report generation

def stage_three(st):
    st.subheader("Bank submission documents")
    g = st.session_state.get("model")
    if g is None:
        st.info("Calculate the projections in Tab 3 before generating reports.")
    else:
        kind = st.selectbox("PDF report format",REPORTS)
        project = st.session_state["project"]
        settings = st.session_state["assumptions"]
        checks = review(g,settings)
        available = st.session_state.get("exports")
        if st.button("Prepare PDF and Excel",type="primary"):
            with st.spinner("Preparing bank submission files"):
                try:
                    available = (kind,pdf_report(g,project,settings,kind,checks),workbook(g))
                    st.session_state["exports"] = available
                except Exception as exc:
                    st.error(f"Report generation failed. {str(exc)[:220]}")
        if available and available[0]==kind:
            left,right = st.columns(2)
            left.download_button("Download PDF",available[1],file_name=kind.replace(" / "," ").replace(" ","_")+".pdf",
                                 mime="application/pdf")
            right.download_button("Download formula-linked Excel",available[2],file_name="Project_Report_Projections.xlsx",
                                  mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        display(st,pd.DataFrame(checks,columns=["Reconciliation","Result"]))


def main():
    import streamlit as st

    st.set_page_config(page_title="Project Report Tool",page_icon="📊",layout="wide")
    st.title("Project Report Tool")
    st.caption("Bank finance · Detailed project reports · CMA projections")
    dates,first,second,third = st.tabs(["1. Start Date","2. Project Inputs","3. Projections & CMA",
                                       "4. Reports"])
    with dates:
        stage_dates(st)
    with first:
        stage_one(st)
    with second:
        stage_two(st)
    with third:
        stage_three(st)


if __name__=="__main__":
    main()
