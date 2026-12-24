import os
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

os.makedirs("images", exist_ok=True)
os.makedirs("output", exist_ok=True)

df = pd.read_csv("data/sales.csv")

def summary(column):
    t = df.groupby(column, sort=False)[["target", "sales"]].sum()
    t["achievement_%"] = (t["sales"] / t["target"] * 100).round(1)
    return t

def chart(data, title, name, kind="bar"):
    ax = data.plot(kind=kind, figsize=(9, 5), title=title, rot=0)
    ax.set_xlabel("")
    plt.tight_layout()
    plt.savefig(f"images/{name}.png", dpi=130, metadata={"Software": None})
    plt.close()

reports = {c: summary(c) for c in ["month", "territory", "product", "rep"]}

chart(reports["month"][["target", "sales"]], "Monthly Sales vs Target (units)", "monthly_trend")
chart(reports["territory"]["achievement_%"], "Achievement % by Territory", "territory")
chart(reports["product"]["sales"], "Sales by Product (units)", "products")
chart(reports["rep"]["achievement_%"].sort_values(), "Achievement % by Rep", "reps", "barh")

with pd.ExcelWriter("output/sales_report.xlsx", engine="openpyxl") as writer:
    for name, table in reports.items():
        table.to_excel(writer, sheet_name=name.title())
        writer.sheets[name.title()].column_dimensions["A"].width = 18
    writer.book.properties.creator = "David Ayman"

print(reports["territory"])
