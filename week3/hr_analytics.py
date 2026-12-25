"""HR analytics: simulated dataset -> interactive dashboard -> Word report.
Run:      python hr_analytics.py
Requires: pip install pandas numpy plotly matplotlib python-docx
"""
import numpy as np
import pandas as pd
import plotly.express as px
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches

BLUE, ORANGE = "#2F6690", "#D1495B"   # orange-red is reserved for "needs attention"

# ---------- 1. Simulated dataset (fixed seed, so results are reproducible) ----------
rng = np.random.default_rng(42)
n = 1200
depts = ["Sales", "Technology", "Operations", "Marketing", "Finance", "HR"]
df = pd.DataFrame({
    "EmployeeID": [f"E{i:04d}" for i in range(1, n + 1)],
    "Department": rng.choice(depts, n, p=[.24, .28, .22, .11, .09, .06]),
    "Gender": rng.choice(["Female", "Male"], n, p=[.43, .57]),
    "Age": rng.integers(21, 59, n),
    "JobLevel": rng.choice(["Junior", "Mid", "Senior"], n, p=[.5, .35, .15]),
})
df["YearsAtCompany"] = np.minimum(rng.gamma(2, 2.2, n).astype(int), df.Age - 21)
base = df.JobLevel.map({"Junior": 5.0, "Mid": 9.5, "Senior": 18.0})          # INR lakh
bump = df.Department.map({"Technology": 1.2, "Finance": 1.1}).fillna(1.0)
df["AnnualSalaryLakh"] = (base * bump * rng.normal(1, .12, n)).round(2)
df["Overtime"] = np.where(rng.random(n) < np.where(df.Department == "Sales", .45, .25), "Yes", "No")
df["Satisfaction"] = rng.choice([1, 2, 3, 4, 5], n, p=[.08, .15, .29, .31, .17])
df["TrainingHours"] = rng.integers(0, 61, n)
df["PerformanceRating"] = np.clip(np.round(rng.normal(3, .7, n) + (df.TrainingHours - 30) / 60), 1, 5).astype(int)
# Attrition probability: the drivers are built into the simulation on purpose
risk = (-2.0 + 1.0 * (df.Overtime == "Yes") + .45 * (3 - df.Satisfaction)
        + .9 * (df.YearsAtCompany < 2) + .4 * (df.Department == "Sales") - .5 * (df.JobLevel == "Senior"))
df["Attrition"] = np.where(rng.random(n) < 1 / (1 + np.exp(-risk)), "Yes", "No")
df.to_csv("hr_dataset.csv", index=False)

# ---------- 2. Metrics ----------
df["Left"] = (df.Attrition == "Yes").astype(int)
df["TenureBand"] = pd.cut(df.YearsAtCompany, [-1, 1, 4, 9, 99], labels=["0-1 yrs", "2-4 yrs", "5-9 yrs", "10+ yrs"])
df["TrainingBand"] = pd.cut(df.TrainingHours, [-1, 15, 30, 45, 60], labels=["0-15", "16-30", "31-45", "46-60"])
overall = df.Left.mean() * 100

def agg(col, value="Left", func="mean"):
    out = df.groupby(col, observed=True)[value].agg(func)
    return out * 100 if value == "Left" else out

# (title, series, x label, y label, why this chart, recommendation, how to read the gap)
charts = [
    ("Headcount by department", agg("Department", "EmployeeID", "count").sort_values(ascending=False),
     "Department", "Employees", "Gives the scale behind every percentage that follows.",
     "Read attrition rates alongside team size before allocating retention budget.", "size"),
    ("Attrition rate by department", agg("Department").sort_values(ascending=False),
     "Department", "Attrition (%)", "Sorted bars make the highest-risk teams visible at once.",
     "Start retention reviews and exit-interview analysis with the highest-ranked department.", "rate"),
    ("Attrition rate by overtime", agg("Overtime"),
     "Works overtime", "Attrition (%)", "A two-bar comparison is the clearest way to show a workload effect.",
     "Track monthly overtime by team, set a review threshold and rebalance staffing where it is exceeded.", "rate"),
    ("Attrition rate by job satisfaction", agg("Satisfaction"),
     "Satisfaction score (1 = low)", "Attrition (%)", "An ordered axis shows how risk changes as satisfaction rises.",
     "Run short quarterly pulse surveys and follow up on teams with many scores of 1 or 2.", "rate"),
    ("Attrition rate by tenure", agg("TenureBand"),
     "Years at company", "Attrition (%)", "Tenure bands show when in the employee journey people leave.",
     "Strengthen onboarding: assign a buddy and hold check-ins at 30, 90 and 180 days.", "rate"),
    ("Median salary by job level", agg("JobLevel", "AnnualSalaryLakh", "median").reindex(["Junior", "Mid", "Senior"]),
     "Job level", "Median salary (INR lakh)", "The median is not distorted by a few very high salaries.",
     "Benchmark each level against the market and publish clear progression bands.", "money"),
    ("Average performance rating by training hours", agg("TrainingBand", "PerformanceRating"),
     "Annual training hours", "Average rating (1-5)", "Grouped hours show whether more training goes with better ratings.",
     "Pilot a minimum training target and compare ratings before and after; this link alone does not prove cause.", "score"),
    ("Headcount by gender", agg("Gender", "EmployeeID", "count"),
     "Gender", "Employees", "A basic representation check that any audience can read.",
     "Also review gender mix and pay within each job level, since company totals can hide gaps.", "size"),
]

def insight(s, kind):
    """Plain-language sentence generated from the actual numbers."""
    hi, lo = s.idxmax(), s.idxmin()
    fmt = {"size": "{:.0f} employees", "rate": "{:.1f}%", "money": "INR {:.1f} lakh", "score": "{:.2f}"}[kind]
    text = f"Highest: {hi} ({fmt.format(s[hi])}). Lowest: {lo} ({fmt.format(s[lo])})."
    if kind == "rate":
        text += f" The company average is {overall:.1f}%, so {hi} is {s[hi] - overall:+.1f} points from it."
    return text

kpis = {"Employees": f"{n:,}", "Attrition rate": f"{overall:.1f}%",
        "Median salary": f"INR {df.AnnualSalaryLakh.median():.1f} L",
        "Average tenure": f"{df.YearsAtCompany.mean():.1f} yrs",
        "Average satisfaction": f"{df.Satisfaction.mean():.1f} / 5"}

# ---------- 3. Dashboard (HTML) and static chart images ----------
cards, pngs = [], []
for i, (title, s, xl, yl, why, rec, kind) in enumerate(charts):
    x, y = [str(v) for v in s.index], s.values
    colors = [ORANGE if kind == "rate" and v > overall else BLUE for v in y]
    labels = [f"{v:.0f}" if kind == "size" else f"{v:.2f}" if kind == "score" else f"{v:.1f}" for v in y]

    fig = px.bar(x=x, y=y, text=labels, title=title, labels={"x": xl, "y": yl})
    fig.update_traces(marker_color=colors, textposition="outside", cliponaxis=False)
    fig.update_layout(template="plotly_white", height=380, margin=dict(t=60, l=50, r=20, b=50))
    fig.update_yaxes(range=[0, max(y) * 1.2])
    if kind == "rate":
        fig.add_hline(y=overall, line_dash="dash", annotation_text=f"Company average {overall:.1f}%")
    cards.append(f"<div class='card'>{fig.to_html(full_html=False, include_plotlyjs=(i == 0))}"
                 f"<p>{insight(s, kind)}</p></div>")

    plt.figure(figsize=(7, 3.6))
    bars = plt.bar(x, y, color=colors)
    plt.bar_label(bars, labels=labels)
    if kind == "rate":
        plt.axhline(overall, ls="--", c="grey", label=f"Company average {overall:.1f}%")
        plt.legend()
    plt.title(title); plt.xlabel(xl); plt.ylabel(yl); plt.ylim(0, max(y) * 1.25)
    plt.tight_layout(); pngs.append(f"chart_{i + 1}.png"); plt.savefig(pngs[-1], dpi=160); plt.close()

kpi_html = "".join(f"<div class='card'><small>{k}</small><h2>{v}</h2></div>" for k, v in kpis.items())
with open("hr_dashboard.html", "w", encoding="utf-8") as f:
    f.write(f"""<!doctype html><html><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>HR Dashboard</title><style>
body{{font-family:Arial,sans-serif;background:#f4f6f8;color:#1d2b36;margin:24px}}
.kpis,.grid{{display:grid;gap:14px;margin-bottom:14px}}
.kpis{{grid-template-columns:repeat(auto-fit,minmax(160px,1fr))}}
.grid{{grid-template-columns:repeat(auto-fit,minmax(420px,1fr))}}
@media(max-width:520px){{.grid{{grid-template-columns:1fr}}}}
.card{{background:#fff;border-radius:8px;padding:14px;min-width:0}} h2{{margin:6px 0}}
</style></head><body><h1>HR Workforce and Attrition Dashboard</h1>
<p>Simulated data. Red bars are above the company average attrition rate. Hover over a bar for details.</p>
<div class="kpis">{kpi_html}</div><div class="grid">{''.join(cards)}</div></body></html>""")

# ---------- 4. Report (Word) ----------
doc = Document()
doc.add_heading("HR Workforce and Attrition Report", 0)
doc.add_heading("1. Purpose and data", 1)
doc.add_paragraph(f"This report turns HR data on {n:,} employees into findings and actions for HR teams. "
    "The data is simulated for this assignment and does not describe a real organisation. Attrition is the "
    "percentage of employees in a group who are marked as having left. Drivers such as overtime, satisfaction "
    "and early tenure were built into the simulation, so the findings show the method, not real-world evidence.")
doc.add_heading("2. Summary of key metrics", 1)
table = doc.add_table(rows=0, cols=2, style="Light List Accent 1")
for k, v in kpis.items():
    row = table.add_row().cells
    row[0].text, row[1].text = k, v
doc.add_paragraph("These metrics cover size, retention, pay, experience and employee sentiment, "
    "which are the first questions an HR review usually asks.")
doc.add_heading("3. Visual design rationale", 1)
for point in [
    "Bar charts throughout: lengths are easy to compare without statistical training.",
    "Zero-based axes, titles, axis labels and value labels, so differences are not exaggerated.",
    "Blue is the default; red marks only attrition above the company average. A dashed, labelled line shows that average.",
    "Headline numbers sit at the top, followed by workforce size, attrition drivers, then pay, training and gender.",
    "The dashboard is one HTML file that opens in any browser, with hover details and no licence needed."]:
    doc.add_paragraph(point, style="List Bullet")
doc.add_heading("4. Visualisations, insights and recommendations", 1)
for i, ((title, s, xl, yl, why, rec, kind), png) in enumerate(zip(charts, pngs), 1):
    doc.add_heading(f"4.{i} {title}", 2)
    doc.add_picture(png, width=Inches(6))
    for head, body in [("Why this chart: ", why), ("What it shows: ", insight(s, kind)), ("Recommended action: ", rec)]:
        p = doc.add_paragraph(); p.add_run(head).bold = True; p.add_run(body)
doc.add_heading("5. Priorities", 1)
for point in ["First 90 days: review overtime and improve onboarding.",
              "Next 3-6 months: introduce pulse surveys and targeted reviews in high-attrition departments.",
              "Ongoing: check attrition monthly on the dashboard, and pay and gender mix yearly."]:
    doc.add_paragraph(point, style="List Number")
doc.add_heading("6. Limitations", 1)
doc.add_paragraph("The charts compare one factor at a time and show associations, not causes. Small groups can "
    "swing widely. Real HR data should be anonymised, access-controlled and re-analysed before any decision.")
doc.save("HR_Report.docx")
print("Created hr_dataset.csv, hr_dashboard.html, HR_Report.docx")
print(kpis)
for t, s, *_ in charts:
    print(t, s.round(2).to_dict())
