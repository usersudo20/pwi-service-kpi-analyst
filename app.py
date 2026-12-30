"""HP PageWide Industrial service performance dashboard."""
import os
import math
import time
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import NotRequired, TypedDict

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook

BOOK = Path(__file__).with_name("PWI Service KPIs.xlsx")


class KpiInfo(TypedDict):
    title: str
    definition: str
    sheet: str
    header: int
    columns: list[str]
    source: list[str]
    target: str
    summary: str
    checks: dict[str, str]
    formula: str
    cap: NotRequired[str]


KPI_INFO: dict[str, KpiInfo] = {
    "Service revenue growth": {
        "title": "Service revenue growth",
        "definition": "How much total service revenue (contracts plus add-ons) grew versus the previous year",
        "sheet": "1 Revenue Growth", "header": 30,
        "columns": ["Contract Revenue ($)", "Add-on Revenue ($)", "Total Service Revenue ($)"],
        "source": ["Total Service Revenue ($)"],
        "target": "B4", "summary": "E5", "checks": {"FY26": "D14"},
        "formula": "(`Total Service Revenue ($)` sum for {year} − prior-year sum) ÷ prior-year sum. `Total Service Revenue ($)` = `Contract Revenue ($)` + `Add-on Revenue ($)`.",
    },
    "Gross margin": {
        "title": "Gross margin %",
        "definition": "Share of each service dollar left after paying to deliver the service",
        "sheet": "2 Gross Margin", "header": 30,
        "columns": ["Service Revenue ($)", "Parts Cost ($)", "Field Labor Cost ($)", "Remote Support Cost ($)", "Cost to Serve ($)"],
        "source": ["Service Revenue ($)", "Cost to Serve ($)"],
        "target": "B4", "summary": "E6", "checks": {"FY26": "C14"},
        "formula": "1 − SUM `Cost to Serve ($)` ÷ SUM `Service Revenue ($)`. `Cost to Serve ($)` = `Parts Cost ($)` + `Field Labor Cost ($)` + `Remote Support Cost ($)`.",
    },
    "Customer retention": {
        "title": "Customer retention",
        "definition": "Share of service customers at the start of the year still customers at the end",
        "sheet": "3 Retention", "header": 30,
        "columns": ["Customers at Start", "Customers Lost", "New Customers", "Customers at End"],
        "source": ["Customers at Start", "Customers Lost"],
        "target": "B4", "summary": "E7", "checks": {"FY26": "C14"},
        "formula": "1 − SUM `Customers Lost` ÷ SUM `Customers at Start` in {first}.",
    },
    "Attach rate": {
        "title": "Contract attachment rate",
        "definition": "Share of installed presses covered by a service contract",
        "sheet": "4 Attach and Renewal", "header": 30,
        "columns": ["Installed Base (presses)", "Contracted Presses"],
        "source": ["Installed Base (presses)", "Contracted Presses"],
        "target": "B4", "summary": "E8", "checks": {"FY26": "C14"},
        "formula": "SUM `Contracted Presses` ÷ SUM `Installed Base (presses)` in {last}.",
    },
    "Renewal rate": {
        "title": "Contract renewal rate",
        "definition": "Share of expiring service contracts that renewed",
        "sheet": "4 Attach and Renewal", "header": 30,
        "columns": ["Contracts Due for Renewal", "Contracts Renewed"],
        "source": ["Contracts Due for Renewal", "Contracts Renewed"],
        "target": "D4", "summary": "E9", "checks": {"FY26": "E14"},
        "formula": "SUM `Contracts Renewed` ÷ SUM `Contracts Due for Renewal`.",
    },
    "Portfolio adoption": {
        "title": "Portfolio adoption",
        "definition": "How widely contracted customers buy the 6 add-on services",
        "sheet": "5 Portfolio Adoption", "header": 42,
        "columns": ["Add-on Service", "Contracted Presses", "Presses Using Service"],
        "source": ["Contracted Presses", "Presses Using Service"],
        "target": "B4", "summary": "E10", "checks": {"FY26": "C14"},
        "formula": "SUM `Presses Using Service` ÷ SUM `Contracted Presses` in {last}. Each press appears once per `Add-on Service`, so the denominator is contracted presses × 6.",
    },
    "Forecast accuracy": {
        "title": "Forecast accuracy",
        "definition": "How close the revenue forecast was to actual revenue",
        "sheet": "6 Forecast Accuracy", "header": 30,
        "columns": ["Forecast Revenue ($)", "Actual Revenue ($)", "Error ($)", "Absolute Error ($)"],
        "source": ["Forecast Revenue ($)", "Actual Revenue ($)", "Absolute Error ($)"],
        "target": "B4", "summary": "E11", "checks": {"FY26": "C14", "FY26 bias": "D14", "Q4-26 bias": "E14"},
        "formula": "1 − SUM `Absolute Error ($)` ÷ SUM `Actual Revenue ($)`. `Error ($)` = `Forecast Revenue ($)` − `Actual Revenue ($)`. `Absolute Error ($)` = ABS(`Error ($)`). Bias = SUM `Error ($)` ÷ SUM `Actual Revenue ($)`. Positive bias means overforecasting.",
    },
    "Pricing compliance": {
        "title": "Pricing compliance",
        "definition": "Share of service deals priced within the discount policy",
        "sheet": "7 Pricing Compliance", "header": 30,
        "columns": ["Deals Quoted", "Deals Within Policy", "Exceptions", "Exceptions With Give-Get", "Exceptions Without Give-Get", "Average Discount %"],
        "source": ["Deals Quoted", "Deals Within Policy"],
        "target": "B4", "summary": "E12", "checks": {"FY26": "C14"},
        "cap": "D4",
        "formula": "SUM `Deals Within Policy` ÷ SUM `Deals Quoted`. `Exceptions` = `Deals Quoted` − `Deals Within Policy`. An exception exceeds the {cap} discount cap in `{cap_cell}`.",
    },
    "Launch success": {
        "title": "New service launch success",
        "definition": "Share of new services that hit 12-month adoption and revenue targets",
        "sheet": "8 Launch Success", "header": 7,
        "columns": ["Service Launched", "Product Line", "Launch Quarter", "Target Adoption (presses, 12 mo)", "Actual Adoption", "Target Revenue ($, 12 mo)", "Actual Revenue ($)", "Adoption vs Target", "Revenue vs Target", "Launch Score", "Result"],
        "source": ["Launch Score", "Result"],
        "target": "B4", "summary": "E13", "checks": {"FY26": "B18", "FY25": "B17", "Overall": "B15"},
        "formula": "Count of `Result` = “Success” ÷ number of launches. `Adoption vs Target` = `Actual Adoption` ÷ `Target Adoption (presses, 12 mo)`. `Revenue vs Target` = `Actual Revenue ($)` ÷ `Target Revenue ($, 12 mo)`. `Launch Score` = AVERAGE(`Adoption vs Target`, `Revenue vs Target`). `Result` is Success at ≥100%, At risk at ≥80% and Missed below 80%.",
    },
}


@st.cache_data(max_entries=2)
def workbook_references(path, modified):
    """Read the Excel targets and independent, cached reconciliation values."""
    book = load_workbook(path, read_only=True, data_only=True)
    targets, checks, caps = {}, {}, {}
    try:
        summary = book["KPI Summary"]
        for name, info in KPI_INFO.items():
            sheet = book[info["sheet"]]
            targets[name] = sheet[info["target"]].value
            checks[name] = {label: sheet[cell].value for label, cell in info["checks"].items()}
            checks[name]["Summary"] = summary[info["summary"]].value
            if "cap" in info:
                caps[name] = sheet[info["cap"]].value
    finally:
        book.close()
    return targets, checks, caps


TARGETS, CHECKS, CAPS = workbook_references(BOOK, BOOK.stat().st_mtime_ns) if BOOK.exists() else ({}, {}, {})

PRODUCTS = ["T400 HD", "T485 HD", "T490 HD", "T4250 HDR", "Advantage 2200", "T1195i"]
QUARTERS = ["Q1", "Q2", "Q3", "Q4"]
KEYS = ["Quarter", "Fiscal Year", "Product"]
COSTS = ["Parts Cost ($)", "Field Labor Cost ($)", "Remote Support Cost ($)"]
BLUE, TEAL = "#1675BC", "#00867C"
PALETTE = [BLUE, TEAL, "#8256C7", "#D88124", "#438FAB", "#C85575"]
NAN = float("nan")


def raw_table(sheet, launch=False):
    rows = iter(sheet.values)
    prefix = ["Service Launched", "Product Line", "Launch Quarter"] if launch else KEYS
    header = next(row for row in rows if list(row[:3]) == prefix)
    records = []
    for row in rows:
        if not row[0]:
            break
        records.append(row)
    return pd.DataFrame(records, columns=header)


def launch_score(df):
    adoption = df["Actual Adoption"] / df["Target Adoption (presses, 12 mo)"]
    revenue = df["Actual Revenue ($)"] / df["Target Revenue ($, 12 mo)"]
    return (adoption + revenue) / 2


@st.cache_data(max_entries=2)
def load_data(path, modified):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        tables = {int(s.title[0]): raw_table(s, s.title.startswith("8"))
                  for s in book if s.title[0] in "12345678"}
    finally:
        book.close()

    # Retain only raw measures. One row per product and quarter after merging.
    columns = {
        1: ["Contract Revenue ($)", "Add-on Revenue ($)"],
        2: COSTS,
        3: ["Customers at Start", "Customers Lost"],
        4: ["Installed Base (presses)", "Contracted Presses",
            "Contracts Due for Renewal", "Contracts Renewed"],
        6: ["Forecast Revenue ($)", "Actual Revenue ($)"],
        7: ["Deals Quoted", "Deals Within Policy", "Exceptions Without Give-Get"],
    }
    data = tables[1][KEYS + columns[1]].copy()
    for number in (2, 3, 4, 6, 7):
        data = data.merge(tables[number][KEYS + columns[number]], on=KEYS, validate="1:1")
    data["Revenue"] = data[columns[1]].sum(axis=1)
    data["Cost"] = data[COSTS].sum(axis=1)
    data["Error"] = data["Forecast Revenue ($)"] - data["Actual Revenue ($)"]
    services = tables[5].pivot(index=KEYS, columns="Add-on Service", values="Presses Using Service")
    if services.shape != (48, 6) or services.isna().any().any() or len(data) != 48:
        raise ValueError("Expected six products, eight quarters and six services.")
    data = data.merge(services, on=KEYS, validate="1:1")
    data["Users"] = data[services.columns].sum(axis=1)
    launches = tables[8].iloc[:, :7].rename(columns={"Product Line": "Product",
                                                     "Launch Quarter": "Quarter"})
    launches["Score"] = launch_score(launches)
    counts = launches.assign(Success=launches.Score >= 1).groupby(
        ["Quarter", "Product"]).Success.agg(["sum", "size"])
    data = data.merge(counts, on=["Quarter", "Product"], how="left").fillna(
        {"sum": 0, "size": 0}).rename(columns={"sum": "Wins", "size": "Launches"})
    data["Q"] = data.Quarter.str[:2]
    prior = data[["Product", "Q", "Fiscal Year", "Revenue"]].copy()
    prior["Fiscal Year"] = "FY" + (prior["Fiscal Year"].str[2:].astype(int) + 1).astype(str)
    data = data.merge(prior.rename(columns={"Revenue": "Prior"}), on=["Product", "Q", "Fiscal Year"],
                      how="left", validate="1:1")
    return data, list(services.columns), launches


def ratio(n, d):
    return n / d if d else NAN


def growth(d):
    prior = d.Prior.sum()
    return ratio(d.Revenue.sum() - prior, prior)


def margin(d):
    return ratio(d.Revenue.sum() - d.Cost.sum(), d.Revenue.sum())


def retention(d):
    opening = d.loc[d.Q == d.Q.min(), "Customers at Start"].sum()
    return 1 - ratio(d["Customers Lost"].sum(), opening)


def closing(d):
    return d[d.Q == d.Q.max()]


def attach(d):
    end = closing(d)
    return ratio(end["Contracted Presses"].sum(), end["Installed Base (presses)"].sum())


def renewal(d):
    return ratio(d["Contracts Renewed"].sum(), d["Contracts Due for Renewal"].sum())


def adoption(d):
    end = closing(d)
    return ratio(end.Users.sum(), end["Contracted Presses"].sum() * 6)


def accuracy(d):
    return 1 - ratio(d.Error.abs().sum(), d["Actual Revenue ($)"].sum())


def bias(d):
    return ratio(d.Error.sum(), d["Actual Revenue ($)"].sum())


def compliance(d):
    return ratio(d["Deals Within Policy"].sum(), d["Deals Quoted"].sum())


def launch_success(d):
    return ratio(d.Wins.sum(), d.Launches.sum())


def metrics(d):
    return {"Service revenue growth": growth(d), "Gross margin": margin(d),
            "Customer retention": retention(d), "Attach rate": attach(d),
            "Renewal rate": renewal(d), "Portfolio adoption": adoption(d),
            "Forecast accuracy": accuracy(d), "Pricing compliance": compliance(d),
            "Launch success": launch_success(d), "Forecast bias": bias(d)}


def breakdown(d, key="Product"):
    return pd.DataFrame.from_dict({name: metrics(rows) for name, rows in d.groupby(key)},
                                  orient="index").rename_axis(key)


def pct(value):
    return f"{value:.1%}" if pd.notna(value) else "N/A"


def delta(value, ref):
    return f"{100 * (value - ref):+.1f} pp" if pd.notna(value - ref) else "N/A"


def scorecard(current, previous, products, yoy, year, revenue, prior_revenue):
    prior_year = "FY25" if year == "FY26" else "FY24"
    with st.grid(3, min_column_width=260):
        for name, target in TARGETS.items():
            value, last = current[name], previous[name]
            ref = last if yoy else target
            valid = products[name].dropna()
            weakest = f"{valid.idxmin()} · {pct(valid.min())}" if len(valid) else "N/A"
            with st.container(border=True, gap="xxsmall"):
                st.markdown(f"**{name}**")
                with st.container(horizontal=True, vertical_alignment="center"):
                    st.subheader(pct(value), anchor=False)
                    if pd.isna(value - ref):
                        st.badge("No comparison", color="gray")
                    else:
                        meets = value >= ref
                        st.badge(delta(value, ref) + (" YoY" if yoy else " vs target"),
                                 color="green" if meets else "red",
                                 icon=":material/check_circle:" if meets else ":material/arrow_downward:")
                if name == "Service revenue growth" and prior_revenue:
                    change = (revenue - prior_revenue) / 1e6
                    st.caption(f"Target {target:.0%}  ·  {prior_year} USD {prior_revenue/1e6:.2f}M  ·  Δ {change:+.2f}M")
                else:
                    st.caption(f"Target {target:.0%}  ·  {prior_year} {pct(last)}  ·  Δ {delta(value, last)}")
                st.caption(f"Lowest  **{weakest}**")
    st.caption("pp = percentage points. N/A indicates missing history, no launches or no eligible volume.")


def chart(fig, caption, key, percent=False):
    if percent:
        fig.update_yaxes(tickformat=".0%", rangemode="tozero")
    fig.update_layout(height=335, margin=dict(t=24, b=8, l=8, r=12),
                      legend=dict(orientation="h", y=-.23, title_text=""),
                      xaxis_title=None, yaxis_title=None)
    st.plotly_chart(fig, key=key, alt=caption, config={"displayModeBar": False})
    st.caption(caption)


def rate_chart(name, group, previous, key, dash="dot"):
    frame = group[name].dropna()
    if frame.empty:
        st.info(f"No eligible records for {name.lower()}.")
        return
    if group.index.name == "Quarter":
        fig = go.Figure(go.Scatter(x=frame.index, y=frame, name=name, mode="lines+markers+text",
                                  texttemplate="%{y:.1%}", textposition="top center",
                                  line_color=BLUE))
        fig.update_yaxes(range=[0, 1.12])
    else:
        fig = go.Figure(go.Bar(x=frame.index, y=frame, name=name, marker_color=BLUE,
                               texttemplate="%{y:.1%}", textposition="auto"))
    if previous is not None and name in previous:
        prior = previous[name].reindex(frame.index)
        fig.add_scatter(x=frame.index, y=prior, mode="markers", name="Last year",
                        marker=dict(symbol="diamond", size=11, color="#DB8525"))
    elif previous is None:
        fig.add_hline(y=TARGETS[name], line_dash=dash, line_color=TEAL,
                      annotation_text=f"Target {TARGETS[name]:.0%}")
    chart(fig, f"{name} by {group.index.name.lower()} for the selected period.", key, True)


def growth_tab(d, services, products, baseline):
    st.subheader("Service revenue")
    fig = px.bar(d, x="Quarter", y="Revenue", color="Product", barmode="stack",
                 color_discrete_sequence=PALETTE, category_orders={"Product": PRODUCTS})
    fig.update_yaxes(tickprefix="$", tickformat="~s")
    chart(fig, "Quarterly service revenue includes contracts and add-ons, stacked by product.", "sales")
    with st.grid(2):
        for name in ["Attach rate", "Renewal rate"]:
            with st.container(border=True):
                st.markdown(f"**{name}**")
                rate_chart(name, products, baseline, name)
    adoption_heatmap(d, services)


def adoption_heatmap(d, services):
    end = closing(d).set_index("Product")
    matrix = end[services].div(end["Contracted Presses"].replace(0, NAN), axis=0)
    st.subheader("Add-on adoption")
    fig = px.imshow(matrix, text_auto=".1%", aspect="auto", color_continuous_scale="Blues",
                    zmin=0, zmax=max(.5, matrix.max().max()))
    fig.update_layout(coloraxis_showscale=False)
    chart(fig, f"Share of contracted presses using each service in {end.Quarter.iloc[0]}.", "heat")


def profitability_tab(d, products, baseline, old_trend):
    with st.grid(2):
        with st.container(border=True):
            st.markdown("**Gross margin**")
            rate_chart("Gross margin", products, baseline, "margin")
        with st.container(border=True):
            st.markdown("**Cost to serve**")
            costs = d.groupby("Product")[COSTS].sum()
            costs.columns = ["Parts", "Field labor", "Remote support"]
            fig = px.bar(costs, orientation="h", color_discrete_sequence=PALETTE)
            fig.update_xaxes(tickprefix="$", tickformat="~s")
            chart(fig, "Service costs by product split into parts, field labor and remote support.", "cost")
        with st.container(border=True):
            st.markdown("**Pricing compliance**")
            trend = breakdown(d, "Q").rename_axis("Quarter")
            rate_chart("Pricing compliance", trend, old_trend, "pricing")
        with st.container(border=True):
            st.markdown("**Exceptions without give-get**")
            col = "Exceptions Without Give-Get"
            fig = px.bar(d.groupby("Product", as_index=False)[col].sum(), x=col, y="Product",
                         orientation="h", text_auto=True, color_discrete_sequence=[TEAL])
            chart(fig, "Count of pricing exceptions without a concession in return, by product.", "exceptions")


def customers_tab(d, products, baseline):
    with st.grid(2):
        for name in ["Customer retention", "Renewal rate"]:
            with st.container(border=True):
                st.markdown(f"**{name}**")
                rate_chart(name, products, baseline, "customer_" + name)
    st.subheader("Customer losses")
    fig = px.bar(d, x="Quarter", y="Customers Lost", color="Product",
                 color_discrete_sequence=PALETTE, category_orders={"Product": PRODUCTS})
    chart(fig, "Customers lost in each quarter, split by product.", "loss")


def planning_tab(d, launches):
    q4 = d[d.Q == "Q4"]
    with st.grid(3):
        st.metric("Forecast accuracy", pct(accuracy(d)), border=True)
        st.metric("Period bias", pct(bias(d)), border=True)
        st.metric("Q4 bias", pct(bias(q4)), border=True,
                  delta=("Outside range" if q4.empty else "Overforecast" if bias(q4) > 0
                         else "Underforecast" if bias(q4) < 0 else "On forecast"), delta_color="off")
    series = d.groupby("Quarter")[["Forecast Revenue ($)", "Actual Revenue ($)"]].sum()
    series.columns = ["Forecast", "Actual"]
    fig = px.bar(series, barmode="group", color_discrete_sequence=[BLUE, TEAL])
    fig.update_yaxes(tickprefix="$", tickformat="~s")
    chart(fig, "Forecast and actual service revenue by quarter. Positive bias means overforecasting.", "forecast")
    launch_table(d, launches)


def launch_table(d, launches, colored=False):
    st.subheader("Service launches")
    selected = launches[launches.Product.isin(d.Product) & launches.Quarter.isin(d.Quarter)].copy()
    if selected.empty:
        st.info("No launches in this selection.")
        return
    selected.columns = ["Service", "Product", "Quarter", "Press target", "Actual presses",
                        "Revenue target", "Actual revenue", "Score"]
    selected["Result"] = selected.Score.ge(1).map({True: "Success", False: "Miss"})
    if colored:
        selected["Result"] = selected.Score.map(
            lambda score: "Success" if score >= 1 else "At risk" if score >= .8 else "Missed")
    selected["Score"] = selected.Score.map(pct)
    for col in ("Revenue target", "Actual revenue"):
        selected[col] = selected[col].map("${:,.0f}".format)
    alt = "Launch results against 12-month press and revenue targets."
    if colored:
        status_table(selected, "Result", alt)
    else:
        st.dataframe(selected, hide_index=True, alt=alt)


SYSTEM = """Answer only from the supplied KPI table. Cite KPI, product, period and figures
for every finding. Never invent numbers or causes. State when data cannot answer.
Structure answers as What I see, Why it matters, What I would do, Who I would align.
Label actions as recommendations. Always remind readers the data is synthetic.
All rates are percentages. N/A means unavailable. Use Total rows for portfolio performance.
Growth = change in service revenue / same quarters last year revenue.
Margin = (revenue - cost to serve) / revenue. Retention = 1 - losses / opening customers.
Attach = contracted / installed presses. Adoption = add-on uses / (6 x contracted presses).
Use opening quarter for customers and closing quarter for press snapshots (Q1 and Q4
for full years). Renewal = renewed / due. Accuracy = 1 - sum absolute forecast errors /
sum actual. Bias = sum(forecast - actual) / sum actual. Compliance = within policy / quoted.
Launch success = share scoring at least 100%, averaging actual/target adoption and
actual/target revenue per launch. Driver rows show each missed KPI's largest weighted
shortfall product and its rate. They identify contribution, not root cause."""
BRIEF = """Give 3 to 5 concise bullets covering all below-target KPIs for the current
selection, the product driving each miss and one action per miss. Group related misses
if needed. Use the four requested parts within each bullet. If none miss, say so."""


def driver_row(d, total, products):
    # A product's contribution to a rate gap depends on its denominator.
    grouped = d.groupby("Product")
    end = closing(d).groupby("Product")
    weights = {
        "Service revenue growth": grouped.Prior.sum(),
        "Gross margin": grouped.Revenue.sum(),
        "Customer retention": d[d.Q == d.Q.min()].set_index("Product")["Customers at Start"],
        "Attach rate": end["Installed Base (presses)"].sum(),
        "Renewal rate": grouped["Contracts Due for Renewal"].sum(),
        "Portfolio adoption": end["Contracted Presses"].sum() * 6,
        "Forecast accuracy": grouped["Actual Revenue ($)"].sum(),
        "Pricing compliance": grouped["Deals Quoted"].sum(),
        "Launch success": grouped.Launches.sum(),
    }
    result = {}
    for name, target in TARGETS.items():
        if total[name] < target:
            driver = ((target - products[name]) * weights[name]).idxmax()
            result[name] = f"{driver} {pct(products.loc[driver, name])}"
    return result


def evidence(d, period, current, products, old, yoy):
    rows = [{"Period": "Target", "Product": "All", **TARGETS},
            {"Period": period, "Product": "Total", **current}]
    rows.extend({"Period": period, "Product": p, **r} for p, r in products.iterrows())
    for q, group in d.groupby("Quarter"):
        rows.append({"Period": q, "Product": "Total", **metrics(group)})
    for (q, p), group in d.groupby(["Quarter", "Product"]):
        rows.append({"Period": q, "Product": p, **metrics(group)})
    if yoy and not old.empty:
        rows.append({"Period": period.replace("FY26", "FY25"), "Product": "Total", **metrics(old)})
        for (q, p), group in old.groupby(["Quarter", "Product"]):
            rows.append({"Period": q, "Product": p, **metrics(group)})
    table = pd.DataFrame(rows)
    for col in table.columns[2:]:
        table[col] = table[col].map(lambda v: f"{v:.2%}" if pd.notna(v) else "N/A")
    drivers = driver_row(d, current, products)
    if drivers:
        table.loc[len(table)] = {"Period": period, "Product": "Driver", **drivers}
    return table.fillna("N/A")


def api_key():
    if os.getenv("OPENAI_API_KEY"):
        return os.environ["OPENAI_API_KEY"]
    try:
        return st.secrets.get("OPENAI_API_KEY")
    except FileNotFoundError:
        return None


def ask_openai(key, context, question):
    from openai import OpenAI

    with OpenAI(api_key=key, timeout=45, max_retries=0) as client:
        response = client.responses.create(
            model=os.getenv("OPENAI_MODEL", "gpt-4.1-mini"),
            instructions=SYSTEM,
            input=context + "\n\n" + question,
            max_output_tokens=1600,
            store=False,
        )
    if response.status != "completed" or not response.output_text.strip():
        raise RuntimeError("OpenAI returned an incomplete or empty response.")
    return response.output_text


def explain_limit(error):
    """Return safe guidance and a retry deadline without displaying raw API errors."""
    code = error.code or error.type
    billing = {
        "insufficient_quota": "The API quota is exhausted. Check the project's credits and usage limits.",
        "credit_balance_exhausted": "The API credit balance is depleted. Check the billing account for this project.",
        "organization_spend_limit_exceeded": "The organization reached its API spending limit.",
        "project_spend_limit_exceeded": "The project reached its API spending limit.",
        "api_key_spend_limit_exceeded": "This API key reached its spending limit.",
    }
    if code in billing:
        return (f"{billing[code]} Review [OpenAI billing](https://platform.openai.com/settings/organization/billing/overview) "
                "and [limits](https://platform.openai.com/settings/organization/limits) before retrying.", 0)

    retry = error.response.headers.get("retry-after", "")
    try:
        deadline = time.time() + float(retry)
    except ValueError:
        try:
            deadline = parsedate_to_datetime(retry).timestamp()
        except (ValueError, TypeError, OverflowError):
            deadline = time.time() + 60
    message = ("OpenAI temporarily limited requests or tokens." if code in
               {"rate_limit_exceeded", "rate_limit_error", "slow_down"} else
               "OpenAI returned HTTP 429. Check API quota and rate limits if this persists.")
    return message, deadline


def analyst(table, period, comparison):
    context = f"Current period {period}, {comparison}\n" + table.to_csv(index=False)
    state = st.session_state
    if state.get("context") != context:
        state.update(context=context, answers=[], failure=None)
    key = api_key()
    if not key:
        st.info("Set OPENAI_API_KEY in Streamlit secrets or your environment to enable OpenAI.")
        st.dataframe(table, hide_index=True, alt="Preview of the filtered KPI table for OpenAI.")
        st.chat_input("Ask about service performance", disabled=True)
        return

    from openai import APIError, RateLimitError

    def request(question):
        try:
            with st.spinner("OpenAI is reviewing the filtered KPIs…"):
                answer = ask_openai(key, context, question or BRIEF)
            state.answers.append((question, answer))
            state.failure = None
            state.limit_notice = None
        except RateLimitError as exc:
            state.limit_notice = explain_limit(exc)
            state.failure = (question, "RateLimitError")
        except (APIError, RuntimeError, ValueError, OSError) as exc:
            state.limit_notice = None
            state.failure = (question, type(exc).__name__)

    # Pause automatic requests across filter changes after an HTTP 429.
    if not state.answers and not state.failure and not state.get("limit_notice"):
        request(None)
    for question, answer in state.answers:
        if question:
            st.chat_message("user").text(question)
        with st.chat_message("assistant"):
            st.markdown(answer)
            with st.expander("KPI table sent to OpenAI"):
                st.dataframe(table, hide_index=True, alt="Filtered KPI values and targets used for this answer.")
    limited = state.get("limit_notice")
    if state.failure or limited:
        question, reason = state.failure or (None, "RateLimitError")
        if limited:
            message, deadline = limited
            st.warning(message)
            remaining = math.ceil(deadline - time.time())
            if remaining > 0:
                st.caption(f"Wait {remaining} seconds before retrying. Automatic requests are paused.")
        elif reason == "RateLimitError":
            st.warning("OpenAI returned HTTP 429. Retry to check the current quota or rate limit.")
        else:
            st.warning(f"OpenAI request failed ({reason}). Check credentials, model access and connection.")
        if st.button("Retry") and (not limited or time.time() >= limited[1]):
            request(question)
            st.rerun()
        with st.expander("Review filtered KPIs locally"):
            st.dataframe(table, hide_index=True, alt="Current KPI results, targets and product contributions.")
    if prompt := st.chat_input("Ask about a KPI, product or quarter", key="question", disabled=bool(limited)):
        request(prompt)
        st.rerun()



def calculation_details(report, name):
    """Build the worked arithmetic from the original sheet rows, independently of summary cells."""
    info = KPI_INFO[name]
    number = int(info["sheet"][0])
    raw = sheet_rows(number, BOOK.stat().st_mtime_ns)
    launch = number == 8
    q, p = ("Launch Quarter", "Product Line") if launch else ("Quarter", "Product")
    year = report.year
    quarters = sorted(report.focus.Quarter.unique())
    first, last = quarters[0], quarters[-1]
    selected = raw[raw[p].isin(report.focus.Product)]
    rows = selected[selected[q].isin(quarters)]
    period = f"Fiscal Year = {year}"
    if len(quarters) < 4:
        period += f" · {first}–{last}" if first != last else f" · {first}"
    if launch:
        period = f'Launch Quarter ends in "-{year[-2:]}" · {first}–{last}'
    inputs, examples, results = [], [], {}

    def add(column, condition, total):
        inputs.append({"Excel column": f"`{column}`", "Filter": condition, "Current total": total})

    def total(data, column, condition=period):
        value = data[column].sum()
        add(column, condition, f"{value:,.0f}")
        return value

    def example(label, numerator, denominator, complement=False, expression=None):
        value = ratio(numerator, denominator)
        if complement:
            value = 1 - value
        results[label] = value
        term = expression or f"{numerator:,.0f}"
        arithmetic = f"{'1 − ' if complement else ''}{term} ÷ {denominator:,.0f}"
        examples.append(f"{label}  ·  {arithmetic} = {pct(value)}" if denominator
                        else f"{label}  ·  N/A (no eligible denominator)")

    columns = info["columns"]
    if number == 1:
        for fy in ("FY25", "FY26"):
            if fy > year:
                continue
            subset = selected[(selected["Fiscal Year"] == fy) & selected.Quarter.str[:2].isin(report.focus.Q)]
            amounts = [total(subset, c, period.replace(year, fy).replace("-26", "-" + fy[-2:])) for c in columns]
            if fy == "FY25":
                prior = amounts[-1]
            else:
                revenue = amounts[-1]
                example(year, revenue - prior, prior, expression=f"({revenue:,.0f} − {prior:,.0f})")
        if year == "FY25":
            examples.append("FY25 growth is unavailable because the workbook has no FY24 revenue.")
    elif number == 2:
        amounts = [total(rows, c) for c in columns]
        example(year, amounts[-1], amounts[0], complement=True)
    elif number == 3:
        opening = total(rows[rows.Quarter == first], columns[0], f"Quarter = {first}")
        losses = total(rows, columns[1])
        total(rows, columns[2])
        total(rows[rows.Quarter == last], columns[3], f"Quarter = {last}")
        example(year, losses, opening, complement=True)
    elif number == 4:
        if name == "Attach rate":
            rows = rows[rows.Quarter == last]
            period = f"Quarter = {last}"
        base, count = [total(rows, c, period) for c in columns]
        example(year, count, base)
    elif number == 5:
        rows = rows[rows.Quarter == last]
        condition = f"Quarter = {last}"
        add(columns[0], condition, f"{rows[columns[0]].nunique()} services")
        base, users = [total(rows, c, condition) for c in columns[1:]]
        example(year, users, base)
    elif number == 6:
        forecast, actual, error, absolute = [total(rows, c) for c in columns]
        example(year, absolute, actual, complement=True)
        example(f"{year} bias", error, actual)
        q4 = rows[rows.Quarter.str.startswith("Q4")]
        if not q4.empty:
            label = q4.Quarter.iloc[0]
            actual, error = [total(q4, c, f"Quarter = {label}") for c in columns[1:3]]
            example(f"{label} bias", error, actual)
        else:
            examples.append("Q4 bias is outside the selected range.")
    elif number == 7:
        amounts = [total(rows, c) for c in columns[:-1]]
        add(columns[-1], period, f"{pct(rows[columns[-1]].mean())} (row mean)")
        example(year, amounts[1], amounts[0])
    else:
        for c in columns[:3]:
            add(c, period, f"{rows[c].nunique()} distinct")
        for c in columns[3:7]:
            total(rows, c)
        for c in columns[7:10]:
            add(c, period, f"{pct(rows[c].mean())} (mean)")
        successes = rows.Result.eq("Success").sum()
        add("Result", period, f"{successes} successes / {len(rows)} launches")
        example(year, successes, len(rows))
        if year == "FY26":
            prior = selected[selected[q].str.endswith("-25") & selected[q].str[:2].isin(report.focus.Q)]
            results["FY25"] = ratio(prior.Result.eq("Success").sum(), len(prior))
            results["Overall"] = ratio(successes + prior.Result.eq("Success").sum(), len(rows) + len(prior))

    formula = info["formula"].format(year=year, first=first, last=last,
                                    cap=pct(CAPS.get(name)), cap_cell=info.get("cap"))
    return formula, inputs, examples, results


def render_calculation(report, name):
    info = KPI_INFO[name]
    formula, inputs, examples, results = calculation_details(report, name)
    with st.container(border=True, gap="small"):
        st.subheader(f"How it's calculated · {info['title']}", anchor=False)
        st.markdown(f"**Formula**  {formula}")
        st.markdown(f"**Excel inputs**  ·  `{info['sheet']}`  ·  header row {info['header']}")
        st.caption("Products selected  ·  " + ", ".join(report.focus.Product.unique()))
        st.table(pd.DataFrame(inputs), hide_index=True, border="horizontal",
                 alt=f"Filtered workbook inputs for {name}.")
        st.markdown("**Worked example**")
        for line in examples:
            st.markdown(f"`{line}`")

        locations = {label: f"`'{info['sheet']}'!{cell}`" for label, cell in info["checks"].items()}
        locations["Summary"] = f"`'KPI Summary'!{info['summary']}`"
        st.markdown("**Check in Excel**  ·  All products and all quarters")
        refs = CHECKS[name]
        st.markdown("  ·  ".join(f"{label} {location} ({pct(refs[label])})"
                                 for label, location in locations.items()))
        st.caption(f"Target from {info['sheet']}!{info['target']}")
        if report.focus.Product.nunique() == len(PRODUCTS) and report.focus.Q.nunique() == 4:
            if "FY26" in results:
                results["Summary"] = results["FY26"]
            for label, location in locations.items():
                if label in results and (pd.isna(refs[label]) or not math.isclose(
                        results[label], refs[label], abs_tol=1e-10)):
                    st.warning(f"{label} gives {pct(results[label])} but {location} shows {pct(refs[label])}.")
        value = results.get(report.year, NAN)
        displayed = report.totals.loc[name, report.year]
        if not (pd.isna(value) and pd.isna(displayed)) and not math.isclose(value, displayed, abs_tol=1e-10):
            st.warning(f"The Excel inputs give {pct(value)} while the dashboard calculates {pct(displayed)}.")


class SheetReport:
    # Compare matching quarters while keeping the selected year as the focus.

    def __init__(self, scope, year, services, launches):
        self.year = year
        self.services = services
        self.launches = launches
        self.focus = scope[scope["Fiscal Year"] == year]
        self.history = scope[scope["Fiscal Year"] <= year].sort_values(["Fiscal Year", "Q"])
        groups = scope.groupby("Fiscal Year")
        self.totals = pd.DataFrame({fy: metrics(rows) for fy, rows in groups})
        self.products = {fy: breakdown(rows) for fy, rows in groups}
        self.trend = breakdown(self.history, "Quarter").reindex(self.history.Quarter.unique())


def status(value, target):
    if pd.isna(value):
        return "N/A"
    return "On track" if value >= target else "Below target"


def status_table(frame, label, alt):
    colors = {"On track": "green", "Below target": "red", "N/A": "gray",
              "Success": "green", "At risk": "orange", "Missed": "red"}
    display = frame.copy()
    display[label] = display[label].map(lambda value: [value])
    badges = st.column_config.MultiselectColumn(
        label, options=list(colors), color=list(colors.values()), width="medium")
    st.dataframe(display, hide_index=True, column_config={label: badges}, alt=alt)


def render_executive_summary(report):
    year = report.year
    rows = []
    misses = []
    for name, target in TARGETS.items():
        values = report.totals.loc[name]
        valid = report.products[year][name].dropna()
        if values[year] < target:
            misses.append(name)
        info = KPI_INFO[name]
        source = ", ".join(f"`{c}`" for c in info["source"])
        label = status(values[year], target)
        color = {"On track": "green", "Below target": "red", "N/A": "gray"}[label]
        rows.append({"KPI": info["title"], "Definition": info["definition"],
                     "Excel source": f'Sheet "{info["sheet"]}": {source}',
                     "FY25": pct(values.FY25), "FY26": pct(values.FY26),
                     "Target": pct(target), "Status": f":{color}-badge[{label}]",
                     "Weakest product": valid.idxmin() if len(valid) else "N/A"})
    if misses:
        st.subheader(f"Below target in {year}")
        with st.grid(min(3, len(misses)), min_column_width=220):
            for name in misses:
                value = report.totals.loc[name, year]
                st.metric(KPI_INFO[name]["title"], pct(value), delta(value, TARGETS[name]) + " vs target", border=True)
    else:
        st.success("All measurable KPIs meet their targets.")
    st.subheader("Executive Summary")
    st.caption(f"Status and weakest product use {year}. Both years cover the same selected quarters.")
    st.table(pd.DataFrame(rows), hide_index=True, border="horizontal",
             alt="Nine service KPIs with definitions, Excel sources, year comparisons and target status.")
    st.caption("N/A indicates missing history, no launches or no eligible volume. FY25 is the growth baseline.")


@st.cache_data(max_entries=8)
def sheet_rows(number, modified):
    # Read original columns only for the drill-down. The KPI loader stays unchanged.
    book = load_workbook(BOOK, read_only=True, data_only=True)
    try:
        sheet = next(s for s in book if s.title.startswith(f"{number} "))
        return raw_table(sheet, launch=number == 8)
    finally:
        book.close()


def render_sheet_details(report, number):
    with st.expander(f"Raw data · {report.year}", key=f"raw_{number}", on_change="rerun") as panel:
        if panel.open:
            rows = sheet_rows(number, BOOK.stat().st_mtime_ns)
            q, p = ("Launch Quarter", "Product Line") if number == 8 else ("Quarter", "Product")
            visible = rows[rows[q].isin(report.focus.Quarter) & rows[p].isin(report.focus.Product)]
            st.dataframe(visible, hide_index=True, alt="Workbook rows for the selected products and quarters.")
    for name, info in KPI_INFO.items():
        if info["sheet"].startswith(f"{number} "):
            render_calculation(report, name)


def render_kpi(report, name):
    year = report.year
    target = TARGETS[name]
    totals = report.totals.loc[name]
    with st.grid(4, min_column_width=160):
        for fy in ("FY25", "FY26"):
            st.metric(fy, pct(totals[fy]), border=True)
        st.metric("Target", pct(target), border=True)
        label = status(totals[year], target)
        with st.container(border=True, height="stretch"):
            st.write(f"Status · {year}")
            st.badge(label, color={"On track": "green", "Below target": "red", "N/A": "gray"}[label])

    comparison = pd.DataFrame({fy: values[name] for fy, values in report.products.items()})
    display = comparison.map(pct)
    display["Status"] = comparison[year].map(lambda v: status(v, target))
    status_table(display.reset_index(), "Status", f"{name} by product and fiscal year with {year} status.")
    with st.grid(2, min_column_width=350):
        with st.container(border=True):
            st.markdown(f"**{name} by product · {year}**")
            rate_chart(name, report.products[year], None, f"bars_{name}", dash="dash")
        with st.container(border=True):
            st.markdown("**Quarterly trend**")
            values = report.trend[name]
            if values.notna().any():
                fig = go.Figure(go.Scatter(x=values.index, y=values, mode="lines+markers",
                                           line_color=BLUE, hovertemplate="%{x} · %{y:.1%}<extra></extra>"))
                chart(fig, f"{name} by quarter through {year}. Gaps indicate unavailable data.",
                      f"trend_{name}", True)
            else:
                st.info(f"No quarterly data available for {name.lower()} in this selection.")


def render_revenue_growth(report):
    render_kpi(report, "Service revenue growth")
    st.caption("FY25 growth is unavailable because FY24 service revenue is outside the workbook.")
    render_sheet_details(report, 1)


def render_gross_margin(report):
    render_kpi(report, "Gross margin")
    render_sheet_details(report, 2)


def render_retention(report):
    render_kpi(report, "Customer retention")
    render_sheet_details(report, 3)


def render_attach_and_renewal(report):
    st.subheader("Attach rate")
    render_kpi(report, "Attach rate")
    st.divider()
    st.subheader("Renewal rate")
    render_kpi(report, "Renewal rate")
    render_sheet_details(report, 4)


def render_portfolio_adoption(report):
    render_kpi(report, "Portfolio adoption")
    adoption_heatmap(report.focus, report.services)
    render_sheet_details(report, 5)


def render_forecast_accuracy(report):
    render_kpi(report, "Forecast accuracy")
    st.subheader("Forecast vs actual")
    series = report.history.groupby("Quarter", sort=False)[["Forecast Revenue ($)", "Actual Revenue ($)"]].sum()
    series.columns = ["Forecast", "Actual"]
    fig = px.line(series, markers=True, color_discrete_sequence=[BLUE, TEAL])
    fig.update_yaxes(tickprefix="$", tickformat="~s")
    for i, quarter in enumerate(series.index):
        if quarter.startswith("Q4"):
            fig.add_vrect(x0=i-.32, x1=i+.32, fillcolor="#E3A332", opacity=.18, line_width=0)
            fig.add_annotation(x=quarter, y=1, yref="paper", showarrow=False,
                               xanchor="right", text=f"Bias {pct(report.trend.loc[quarter, 'Forecast bias'])}")
    chart(fig, "Highlighted Q4 periods show forecast bias. Positive bias means overforecasting.", "forecast_lines")
    st.caption(f"{report.year} selected period bias  **{pct(bias(report.focus))}**")
    render_sheet_details(report, 6)


def render_launch_success(report):
    render_kpi(report, "Launch success")
    launch_table(report.focus, report.launches, colored=True)
    st.caption("Success starts at 100% of target. Scores from 80% to under 100% are at risk.")
    render_sheet_details(report, 8)


def render_pricing_compliance(report):
    render_kpi(report, "Pricing compliance")
    render_sheet_details(report, 7)


SHEET_TABS = {
    "Executive Summary": render_executive_summary,
    "Revenue Growth": render_revenue_growth,
    "Gross Margin": render_gross_margin,
    "Retention": render_retention,
    "Attach and Renewal": render_attach_and_renewal,
    "Portfolio Adoption": render_portfolio_adoption,
    "Forecast Accuracy": render_forecast_accuracy,
    "Pricing Compliance": render_pricing_compliance,
    "Launch Success": render_launch_success,
}


def render_sheets(scope, year, services, launches):
    tabs = st.tabs([*SHEET_TABS, "AI Analyst"], key="sheet_section", on_change="rerun")
    for tab, render in zip(tabs, SHEET_TABS.values()):
        if tab.open:
            with tab:
                render(SheetReport(scope, year, services, launches))
    return tabs[-1]


def render_theme(d, old, current, previous, products, yoy, year, comparison, services, launches):
    baseline = breakdown(old) if yoy else None
    tabs = st.tabs(["Scorecard", "Growth", "Profitability", "Customers", "Planning", "AI Analyst"],
                   on_change="rerun", key="section")
    if yoy and old.empty:
        st.info("FY24 is unavailable. Prior-year comparisons are disabled for FY25.")
    if tabs[0].open:
        with tabs[0]:
            scorecard(current, previous, products, yoy, year, d.Revenue.sum(), old.Revenue.sum())
    if tabs[1].open:
        with tabs[1]:
            growth_tab(d, services, products, baseline)
    if tabs[2].open:
        with tabs[2]:
            profitability_tab(d, products, baseline, breakdown(old, "Q") if yoy else None)
    if tabs[3].open:
        with tabs[3]:
            customers_tab(d, products, baseline)
    if tabs[4].open:
        with tabs[4]:
            reference = previous if yoy else TARGETS
            st.caption("Forecast accuracy " + comparison + " " +
                       delta(current["Forecast accuracy"], reference["Forecast accuracy"]) +
                       "   ·   Launch success " + comparison + " " +
                       delta(current["Launch success"], reference["Launch success"]))
            planning_tab(d, launches)
    return tabs[5]


def main():
    st.set_page_config(page_title="PWI Service KPI Analyst", layout="wide")
    st.title("PWI Service KPI Analyst")
    if not BOOK.exists():
        st.error(f"Place {BOOK.name} next to app.py.")
        return
    with st.sidebar:
        view = st.radio("View", ["By theme", "By KPI sheet"], key="view")
        st.subheader("Report filters")
        selected = st.multiselect("Product", PRODUCTS, default=PRODUCTS, key="products")
        year = st.segmented_control("Fiscal year", ["FY25", "FY26"], default="FY26",
                                    required=True, key="year")
        start, stop = st.select_slider("Quarter range", QUARTERS, value=("Q1", "Q4"), key="range")
        comparison = st.segmented_control("Compare", ["vs target", "vs last year"],
                                          default="vs target", required=True, key="compare")
        st.divider()
        st.caption("Retention uses opening customers in the first selected quarter. Attach and adoption use the last selected quarter.")
        st.caption("Growth compares matching quarters. FY24 data is unavailable.")
    if not selected:
        st.info("Select at least one product to view results.")
        return

    period = f"{year} {start}" + (f"–{stop}" if start != stop else "")
    st.caption(f"HP PageWide Industrial   ·   {period}   ·   {len(selected)} of 6 products   ·   Synthetic data")
    data, services, launches = load_data(BOOK, BOOK.stat().st_mtime_ns)
    scope = data[data.Product.isin(selected) & data.Q.between(start, stop)]
    d = scope[scope["Fiscal Year"] == year]
    old = scope[scope["Fiscal Year"] == ("FY25" if year == "FY26" else "FY24")]
    current, previous = metrics(d), metrics(old)
    products = breakdown(d)
    yoy = comparison == "vs last year"
    if view == "By theme":
        ai_tab = render_theme(d, old, current, previous, products, yoy, year, comparison, services, launches)
    else:
        ai_tab = render_sheets(scope, year, services, launches)
    with ai_tab:
        # Generate the brief on load, after rendering the active report.
        if ai_tab.open or api_key():
            analyst(evidence(d, period, current, products, old, yoy), period, comparison)


if __name__ == "__main__":
    main()

