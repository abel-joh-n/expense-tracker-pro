from flask import Flask, render_template, request, redirect, send_file
from datetime import datetime
import sqlite3
from collections import Counter
import csv
from openpyxl import Workbook
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
from reportlab.lib import colors

app = Flask(__name__)


def get_db():
    conn = sqlite3.connect("expenses.db")
    conn.row_factory = sqlite3.Row
    return conn


@app.route("/", methods=["GET", "POST"])
def home():

    conn = get_db()

    if request.method == "POST":

        item = request.form["item"]
        amount = request.form["amount"]
        category = request.form["category"]

        today = datetime.now().strftime("%d-%m-%Y")

        conn.execute(
            """
            INSERT INTO expenses(date,item,amount,category)
            VALUES(?,?,?,?)
            """,
            (today, item, amount, category)
        )

        conn.commit()
        conn.close()

        return redirect("/")

    search = request.args.get("search", "")
    category = request.args.get("category", "")

    query = "SELECT * FROM expenses WHERE 1=1"
    values = []

    if search:
        query += " AND (LOWER(item) LIKE ? OR LOWER(category) LIKE ?)"
        values.append(f"%{search.lower()}%")
        values.append(f"%{search.lower()}%")

    if category:
        query += " AND category=?"
        values.append(category)

    expenses = conn.execute(query, values).fetchall()

    total = sum(expense["amount"] for expense in expenses)

    total_entries = len(expenses)

    highest = max(
        (expense["amount"] for expense in expenses),
        default=0
    )

    average = round(
        total / total_entries,
        2
    ) if total_entries else 0

    today = datetime.now().strftime("%d-%m-%Y")

    today_total = sum(
        expense["amount"]
        for expense in expenses
        if expense["date"] == today
    )



    categories = [
        expense["category"]
        for expense in expenses
    ]

    top_category = "None"

    if categories:
        top_category = Counter(categories).most_common(1)[0][0]

    # 👇 THEN RETURN
    category_data = Counter()
    for expense in expenses:
        category_data[expense["category"]] += expense["amount"]

    pie_labels = list(category_data.keys())
    pie_values = list(category_data.values())

    monthly = Counter()

    for expense in expenses:
        month = datetime.strptime(
            expense["date"],
            "%d-%m-%Y"
        ).strftime("%b %Y")

        monthly[month] += expense["amount"]

    months = list(monthly.keys())
    month_values = list(monthly.values())

    budget_row = conn.execute(
        "SELECT monthly_budget FROM settings LIMIT 1"
    ).fetchone()

    budget = budget_row["monthly_budget"] if budget_row else 0
    remaining = budget - total
    budget_used = 0

    if budget > 0:
        budget_used = round((total / budget) * 100,1)

    warning = ""
    if budget == 0:
        warning = "⚠ No monthly budget set."
    elif total >= budget:
        warning = "🚨 Budget exceeded!"
    elif budget_used >= 90:
        warning = "⚠ You have used over 90% of your budget."
    elif budget_used >= 75:
        warning = "🟡 Budget almost reached."
    else:
        warning = "✅ Budget is healthy."


    conn.close()

    return render_template(
    "index.html",
    expenses=expenses,
    total=total,
    total_entries=total_entries,
    highest=highest,
    average=average,
    today_total=today_total,
    top_category=top_category,
    pie_labels=pie_labels,
    pie_values=pie_values,
    search=search,
    selected_category=category,
    months=months,
    month_values=month_values,
    budget=budget,
    remaining=remaining,
    budget_used=budget_used,
    warning=warning
)


@app.route("/delete/<int:id>")
def delete(id):

    conn = get_db()

    conn.execute(
        "DELETE FROM expenses WHERE id=?",
        (id,)
    )

    conn.commit()
    conn.close()

    return redirect("/")


@app.route("/edit/<int:id>", methods=["GET", "POST"])
def edit(id):

    conn = get_db()

    if request.method == "POST":

        item = request.form["item"]
        amount = request.form["amount"]
        category = request.form["category"]

        conn.execute(
            """
            UPDATE expenses
            SET item=?, amount=?, category=?
            WHERE id=?
            """,
            (item, amount, category, id)
        )

        conn.commit()
        conn.close()

        return redirect("/")

    expense = conn.execute(
        "SELECT * FROM expenses WHERE id=?",
        (id,)
    ).fetchone()

    conn.close()

    return render_template(
        "edit.html",
        expense=expense
    )

@app.route("/set_budget", methods=["POST"])
def set_budget():

    budget = int(request.form["budget"])

    conn = get_db()

    conn.execute("DELETE FROM settings")

    conn.execute(
        "INSERT INTO settings(monthly_budget) VALUES(?)",
        (budget,)
    )

    conn.commit()
    conn.close()

    return redirect("/")

@app.route("/export/csv")
def export_csv():

    conn = get_db()

    expenses = conn.execute(
        "SELECT * FROM expenses"
    ).fetchall()

    conn.close()

    with open("expenses.csv","w",newline="") as file:

        writer = csv.writer(file)

        writer.writerow([
            "Date",
            "Item",
            "Amount",
            "Category"
        ])

        for expense in expenses:

            writer.writerow([
                expense["date"],
                expense["item"],
                expense["amount"],
                expense["category"]
            ])

    return send_file(
        "expenses.csv",
        as_attachment=True
    )

@app.route("/export/excel")
def export_excel():

    conn = get_db()

    expenses = conn.execute(
        "SELECT * FROM expenses"
    ).fetchall()

    conn.close()

    wb = Workbook()

    ws = wb.active

    ws.title = "Expenses"

    ws.append([
        "Date",
        "Item",
        "Amount",
        "Category"
    ])

    for expense in expenses:

        ws.append([
            expense["date"],
            expense["item"],
            expense["amount"],
            expense["category"]
        ])

    wb.save("Expenses.xlsx")

    return send_file(
        "Expenses.xlsx",
        as_attachment=True
    )

@app.route("/export/pdf")
def export_pdf():

    conn = get_db()

    expenses = conn.execute(
        "SELECT * FROM expenses"
    ).fetchall()

    conn.close()

    pdf = SimpleDocTemplate("Expense_Report.pdf")

    data = [
        ["Date","Item","Amount","Category"]
    ]

    for expense in expenses:

        data.append([
            expense["date"],
            expense["item"],
            expense["amount"],
            expense["category"]
        ])

    table = Table(data)

    table.setStyle(TableStyle([

        ("BACKGROUND",(0,0),(-1,0),colors.grey),

        ("TEXTCOLOR",(0,0),(-1,0),colors.whitesmoke),

        ("GRID",(0,0),(-1,-1),1,colors.black),

        ("BACKGROUND",(0,1),(-1,-1),colors.beige)

    ]))

    pdf.build([table])

    return send_file(
        "Expense_Report.pdf",
        as_attachment=True
    )

if __name__ == "__main__":
    app.run(debug=True)