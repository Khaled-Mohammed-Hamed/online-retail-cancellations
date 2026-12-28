"""Calculates the numbers of the workbook a second time from the raw file and compares them with its cells.

    python check.py online_retail_II.xlsx "Online Retail Cancellations.xlsx"

Needs pandas and openpyxl. Reading the raw file takes one to two minutes.
"""
import sys

import openpyxl
import pandas as pd

NO_PRODUCT = {"POST", "DOT", "C2", "C3", "M", "D", "S", "B", "ADJUST", "ADJUST2", "BANK CHARGES", "AMAZONFEE", "CRUK", "TEST001", "TEST002"}
BANDS = ["Within 24 hours", "2 to 7 days", "8 to 30 days", "31 to 90 days", "Over 90 days"]


def read(path):
    a, b = pd.read_excel(path, sheet_name=["Year 2009-2010", "Year 2010-2011"], dtype={"Invoice": str, "StockCode": str}).values()
    a["Twice"], b["Twice"] = a.Invoice.isin(set(b.Invoice)), False  # by invoice number here, by date in Power Query
    return pd.concat([a, b], ignore_index=True)


def clean(d):
    """Every line with the rule that takes it out, and the kept lines with the time to the cancellation."""
    d = d.rename(columns={"Customer ID": "Customer", "InvoiceDate": "When"})
    d["StockCode"] = d.StockCode.str.strip().str.upper()
    d["Customer"] = d.Customer.astype("Int64").astype("string").fillna("No id")
    d["Value"] = (d.Quantity * d.Price).round(4)
    d["Rule"] = "Kept"
    d.loc[d.Price <= 0, "Rule"] = "Price zero or below"
    d.loc[d.StockCode.isin(NO_PRODUCT) | d.StockCode.str.startswith("GIFT"), "Rule"] = "Not a product"
    d.loc[d.Twice, "Rule"] = "In both sheets"
    k = d[d.Rule == "Kept"].drop(columns=["Rule", "Twice"]).drop_duplicates().reset_index(drop=True)
    k["Cancellation"] = k.Invoice.str.startswith("C")
    k["Big"] = k.Value.abs() >= 50000

    # the last earlier order of the same customer and product, one with the same quantity first
    c = k[k.Cancellation].reset_index(names="row")
    orders = k[~k.Cancellation][["Customer", "StockCode", "Quantity", "When"]]
    j = c[c.Customer != "No id"].merge(orders, on=["Customer", "StockCode"], suffixes=("", "_order"))
    j = j[(j.When_order <= j.When) & (j.Quantity_order >= -j.Quantity)]
    j["same"] = j.Quantity_order == -j.Quantity
    last = j.sort_values(["same", "When_order"]).groupby("row").tail(1).set_index("row")
    days = (last.When - last.When_order).dt.total_seconds() / 86400
    k["Taken back"] = pd.cut(days, [-1, 1, 7, 30, 90, 1e9], labels=BANDS).astype("string").reindex(k.index)
    k.loc[k.Cancellation & k["Taken back"].isna(), "Taken back"] = "No order found"

    # the name used most for each code
    names = d[d.Rule == "Kept"].groupby(["StockCode", "Description"]).size().reset_index(name="n")
    names = names.sort_values(["n", "Description"], ascending=[False, True]).drop_duplicates("StockCode").set_index("StockCode").Description
    k["Product"] = k.StockCode.map(names).str.split().str.join(" ").str.title()
    return d, k


def expected(d, k):
    sales, back = k[~k.Cancellation], k[k.Cancellation].assign(Value=lambda x: -x.Value)
    small = back[~back.Big]
    total = back.Value.sum()
    n = {"Sold": sales.Value.sum(), "Cancelled": total, "Cancellation rate": total / sales.Value.sum(),
         "Rate other orders": small.Value.sum() / sales[~sales.Big].Value.sum(),
         "Share within 24 hours": back[back["Taken back"] == BANDS[0]].Value.sum() / total,
         "Share of big orders": back[back.Big].Value.sum() / total, "Big orders": back[back.Big].Invoice.nunique()}
    n |= {"Lines in the file": len(d), "Repeated line": (d.Rule == "Kept").sum() - len(k), "Lines in the model": len(k),
          "of these: cancellations": len(back), "of these: no customer id": (k.Customer == "No id").sum()}
    n |= {rule: count for rule, count in d.Rule.value_counts().items() if rule != "Kept"}
    n |= {f"{month}, {'£50,000 or more' if big else 'Under £50,000'}": v for (month, big), v in back.groupby([back.When.dt.strftime("%Y-%m"), "Big"]).Value.sum().items()}
    n |= {f"Time: {band}": v / total for band, v in back.groupby("Taken back").Value.sum().items()}
    n |= {f"Product {name}": v for name, v in small.groupby("Product").Value.sum().nlargest(8).items()}
    n |= {f"Customer {name}": v for name, v in small[small.Customer != "No id"].groupby("Customer").Value.sum().nlargest(8).items()}
    return n


def shown(path):
    book = openpyxl.load_workbook(path, data_only=True)
    num, dash, steps = book["Numbers"], book["Dashboard"], book["Cleaning"]
    n = {num[f"A{r}"].value: num[f"B{r}"].value for r in range(9, 16)}
    n |= {steps[f"B{r}"].value: steps[f"C{r}"].value for r in range(5, 13)}
    n |= {f"{num[f'E{r}'].value}, {num[f'{c}3'].value}": num[f"{c}{r}"].value for r in range(4, 29) for c in "FG" if num[f"{c}{r}"].value is not None}
    n |= {f"Time: {num[f'J{r}'].value}": num[f"K{r}"].value for r in range(4, 10)}
    n |= {f"Product {dash[f'F{r}'].value}": dash[f"G{r}"].value for r in range(24, 32)}
    n |= {f"Customer {dash[f'J{r}'].value}": dash[f"K{r}"].value for r in range(24, 32)}
    return n


if __name__ == "__main__":
    want, got = expected(*clean(read(sys.argv[1]))), shown(sys.argv[2])
    wrong = 0
    for name in {**want, **got}:
        a, b = want.get(name), got.get(name)
        same = a is not None and b is not None and abs(a - b) < (0.005 if abs(a) > 1 else 1e-6)
        wrong += not same
        print(f"{'same     ' if same else 'DIFFERENT'} {name}: pandas {a}, workbook {b}")
    print(f"{len(want)} numbers, {wrong} different")
    sys.exit(wrong > 0)
