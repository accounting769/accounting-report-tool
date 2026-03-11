from flask import Flask, render_template, request, send_file
import pandas as pd

app = Flask(__name__)

@app.route("/")
def home():
    return render_template("upload.html")

@app.route("/upload", methods=["POST"])
def upload_file():
    file = request.files["file"]

    df = pd.read_excel(file)

    df = df.sort_values(by=["Customer Name","Date"])

    customers = df.groupby("Customer Name")

    writer = pd.ExcelWriter("customer_report.xlsx", engine="xlsxwriter")

    workbook = writer.book
    worksheet = workbook.add_worksheet("Report")

    writer.sheets["Report"] = worksheet

    row = 0

    for customer, data in customers:
        worksheet.write(row, 0, customer)
        row += 2

        data.to_excel(writer, sheet_name="Report", startrow=row, index=False)

        row += len(data) + 3

    writer.close()

    return send_file("customer_report.xlsx", as_attachment=True)

if __name__ == "__main__":
    app.run(debug=True)