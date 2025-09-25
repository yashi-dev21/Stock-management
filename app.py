from flask import Flask, render_template, request, redirect, url_for, flash, send_file
import pandas as pd
import os
from datetime import datetime

app = Flask(__name__)
app.secret_key = "replace-this-with-a-secure-key"

EXCEL_PATH = "D:\\stockproject\\products.xlsx"
COLUMNS = ["id","name","sku","category","quantity","price","supplier","description","date_added"]

def read_db():
    """Read the Excel file or create a new one with the correct columns."""
    if os.path.exists(EXCEL_PATH):
        df = pd.read_excel(EXCEL_PATH, engine="openpyxl")
    else:
        df = pd.DataFrame(columns=COLUMNS)
        df.to_excel(EXCEL_PATH, index=False, engine="openpyxl")
    return df

def write_db(df):
    """Save DataFrame to Excel."""
    df.to_excel(EXCEL_PATH, index=False, engine="openpyxl")

@app.route('/')
def home():
    return render_template("index.html", view="home")

@app.route('/add', methods=['GET'])
def add():
    return render_template("index.html", view="add")

@app.route('/add_product', methods=['POST'])
def add_product():
    df = read_db()
    next_id = int(df['id'].max()) + 1 if not df.empty else 1

    new_row = {
        "id": next_id,
        "name": request.form.get('name', '').strip(),
        "sku": request.form.get('sku', '').strip(),
        "category": request.form.get('category', '').strip(),
        "quantity": int(request.form.get('quantity') or 0),
        "price": float(request.form.get('price') or 0.0),
        "supplier": request.form.get('supplier', '').strip(),
        "description": request.form.get('description', '').strip(),
        "date_added": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }

    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    write_db(df)

    flash("Product added successfully.")
    return redirect(url_for('manage'))

@app.route('/manage')
def manage():
    df = read_db()
    products = df.to_dict(orient='records')
    return render_template("index.html", view="manage", products=products)

@app.route('/edit/<int:pid>')
def edit(pid):
    df = read_db()
    match = df[df['id'] == pid]
    if match.empty:
        flash("Product not found.")
        return redirect(url_for('manage'))
    product = match.iloc[0].to_dict()
    return render_template("index.html", view="edit", product=product)

@app.route('/update/<int:pid>', methods=['POST'])
def update_product(pid):
    df = read_db()
    if df[df['id'] == pid].empty:
        flash("Product not found.")
        return redirect(url_for('manage'))

    df.loc[df['id'] == pid, 'name'] = request.form.get('name', '').strip()
    df.loc[df['id'] == pid, 'sku'] = request.form.get('sku', '').strip()
    df.loc[df['id'] == pid, 'category'] = request.form.get('category', '').strip()
    df.loc[df['id'] == pid, 'quantity'] = int(request.form.get('quantity') or 0)
    df.loc[df['id'] == pid, 'price'] = float(request.form.get('price') or 0.0)
    df.loc[df['id'] == pid, 'supplier'] = request.form.get('supplier', '').strip()
    df.loc[df['id'] == pid, 'description'] = request.form.get('description', '').strip()

    write_db(df)
    flash("Product updated.")
    return redirect(url_for('manage'))

@app.route('/delete/<int:pid>', methods=['POST'])
def delete_product(pid):
    df = read_db()
    if df[df['id'] == pid].empty:
        flash("Product not found.")
        return redirect(url_for('manage'))
    df = df[df['id'] != pid].reset_index(drop=True)
    write_db(df)
    flash("Product deleted.")
    return redirect(url_for('manage'))

@app.route('/download')
def download_file():
    if os.path.exists(EXCEL_PATH):
        return send_file(EXCEL_PATH, as_attachment=True)
    flash("No Excel file available.")
    return redirect(url_for('manage'))

if __name__ == "__main__":
    app.run(debug=True)
