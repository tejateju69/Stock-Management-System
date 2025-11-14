from flask import Flask, render_template, request, redirect, url_for, send_file, jsonify, flash
from models import db, PaperReel, SoldReel
from io import StringIO, BytesIO
import csv
from datetime import datetime
import os
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime

app = Flask(__name__)
app.secret_key = "dev-key"
basedir = os.path.abspath(os.path.dirname(__file__))
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(basedir, 'paper_reels.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db.init_app(app)

with app.app_context():
    db.create_all()

# Home: Available stock
@app.route('/')
def home():
    q = request.args.get('q', '').strip().lower()
    sort = request.args.get('sort', 'id')

    reels_query = PaperReel.query.filter(PaperReel.quantity > 0)

    if q:
        reels_query = reels_query.filter(
            (PaperReel.size.ilike(f'%{q}%')) |
            (PaperReel.paper_mill.ilike(f'%{q}%'))
        )

    if sort == 'size':
        reels_query = reels_query.order_by(PaperReel.size)
    elif sort == 'gsm':
        reels_query = reels_query.order_by(PaperReel.gsm.desc())
    elif sort == 'quantity':
        reels_query = reels_query.order_by(PaperReel.quantity.desc())
    else:
        reels_query = reels_query.order_by(PaperReel.id.desc())

    reels = reels_query.all()
    return render_template('home.html', reels=reels, q=q, sort=sort)

# Add new reel
@app.route('/add', methods=['POST'])
def add_reel():
    data = request.form
    date_added_str = data.get('date_added')

    # Parse date or use today's date
    if date_added_str:
        try:
            date_added = datetime.strptime(date_added_str, '%Y-%m-%d')
        except ValueError:
            date_added = datetime.utcnow()
    else:
        date_added = datetime.utcnow()

    reel = PaperReel(
        size=data.get('size'),
        gsm=int(data.get('gsm') or 0),
        bf=int(data.get('bf') or 0),
        wt=float(data.get('wt') or 0),
        paper_mill=data.get('paper_mill'),
        quantity=int(data.get('quantity') or 1),
        date_added=date_added  # 👈 store arrival date
    )
    db.session.add(reel)
    db.session.commit()
    flash('Reel added successfully with arrival date.', 'success')
    return redirect(url_for('home'))


# Edit reel
@app.route('/edit/<int:reel_id>', methods=['GET', 'POST'])
def edit_reel(reel_id):
    reel = PaperReel.query.get_or_404(reel_id)
    if request.method == 'POST':
        r = request.form
        reel.size = r.get('size')
        reel.gsm = int(r.get('gsm') or 0)
        reel.bf = int(r.get('bf') or 0)
        reel.wt = float(r.get('wt') or 0)
        reel.paper_mill = r.get('paper_mill')
        reel.quantity = int(r.get('quantity') or 0)
        db.session.commit()
        flash('Reel updated successfully.', 'success')
        return redirect(url_for('home'))
    return render_template('edit_reel.html', reel=reel)

# Delete reel
@app.route('/delete/<int:reel_id>', methods=['POST'])
def delete_reel(reel_id):
    reel = PaperReel.query.get_or_404(reel_id)
    db.session.delete(reel)
    db.session.commit()
    flash('Reel deleted successfully.', 'info')
    return redirect(url_for('home'))

# Sell reels (dynamic quantity)
@app.route('/sell/<int:reel_id>', methods=['POST'])
@app.route('/sell/<int:reel_id>', methods=['POST'])
def sell_reel(reel_id):
    reel = PaperReel.query.get_or_404(reel_id)
    qty = int(request.form.get('sell_qty') or 0)
    sold_to = request.form.get('sold_to') or 'Unknown'
    sold_date_input = request.form.get('sold_date')

    if qty <= 0:
        flash('Enter a valid quantity to sell.', 'danger')
        return redirect(url_for('home'))

    if qty > reel.quantity:
        flash(f'Cannot sell {qty}. Only {reel.quantity} available.', 'danger')
        return redirect(url_for('home'))

    reel.quantity -= qty

    # ✅ Allow manual sold_date entry, fallback to current date if empty
    if sold_date_input:
        sold_date = datetime.strptime(sold_date_input, '%Y-%m-%d')
    else:
        sold_date = datetime.utcnow()

    sold = SoldReel(
        size=reel.size,
        gsm=reel.gsm,
        bf=reel.bf,
        wt=reel.wt,
        paper_mill=reel.paper_mill,
        quantity_sold=qty,
        sold_to=sold_to,
        sold_date=sold_date
    )

    db.session.add(sold)
    db.session.commit()
    flash(f'Sold {qty} of size {reel.size} to {sold_to} on {sold_date.strftime("%d-%b-%Y")}.', 'success')
    return redirect(url_for('home'))


# Completed reels (quantity == 0)
@app.route('/completed')
def completed():
    reels = PaperReel.query.filter(PaperReel.quantity == 0).order_by(PaperReel.id.desc()).all()
    return render_template('completed.html', reels=reels)

# Remove completed entry (when restocked or to delete)
@app.route('/delete_completed/<int:reel_id>', methods=['POST'])
def delete_completed(reel_id):
    reel = PaperReel.query.get_or_404(reel_id)
    db.session.delete(reel)
    db.session.commit()
    flash('Removed from completed stock.', 'info')
    return redirect(url_for('completed'))

# Sold logs
@app.route('/sold')
def sold():
    logs = SoldReel.query.order_by(SoldReel.sold_date.desc(), SoldReel.id.desc()).all()
    return render_template('sold.html', logs=logs)

# Edit Sold Reel
# Edit sold record
@app.route('/sold/edit/<int:sold_id>', methods=['GET', 'POST'])
def edit_sold(sold_id):
    sold = SoldReel.query.get_or_404(sold_id)
    if request.method == 'POST':
        sold.size = request.form.get('size')
        sold.gsm = request.form.get('gsm')
        sold.bf = request.form.get('bf')
        sold.wt = request.form.get('wt')
        sold.paper_mill = request.form.get('paper_mill')
        sold.quantity_sold = request.form.get('quantity_sold')
        sold.sold_to = request.form.get('sold_to')
        sold_date = request.form.get('sold_date')
        from datetime import datetime
        if sold_date:
            sold.sold_date = datetime.strptime(sold_date, '%Y-%m-%d')
        db.session.commit()
        flash('Sold record updated successfully.', 'success')
        return redirect(url_for('sold'))
    return render_template('edit_sold.html', sold=sold)

# Delete sold record
@app.route('/sold/delete/<int:sold_id>', methods=['POST'])
def delete_sold(sold_id):
    sold = SoldReel.query.get_or_404(sold_id)
    db.session.delete(sold)
    db.session.commit()
    flash('Sold record deleted successfully.', 'info')
    return redirect(url_for('sold'))



# Delete Sold Reel
@app.route('/delete_sold/<int:sold_id>', methods=['POST'])
def delete_sold_record(sold_id):
    sold = SoldReel.query.get_or_404(sold_id)
    db.session.delete(sold)
    db.session.commit()
    flash('Sold record deleted successfully.', 'info')
    return redirect(url_for('sold'))


# Export CSV for available stock (Excel-friendly CSV)
# Export Excel for available stock (only reels with quantity > 0)
@app.route('/export_stock')
def export_stock():
    # ✅ Only available reels
    reels = PaperReel.query.filter(PaperReel.quantity > 0).order_by(
        PaperReel.size, PaperReel.gsm, PaperReel.bf
    ).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Available Kraft Reel Stock"

    # Title
    ws.merge_cells('A1:E1')
    ws['A1'] = "Available Kraft Reel Stock"
    ws['A1'].font = Font(bold=True, size=14)
    ws['A1'].alignment = Alignment(horizontal="center")

    # Date
    ws['F1'] = f"Dt: {datetime.now().strftime('%d-%b-%Y')}"
    ws['F1'].alignment = Alignment(horizontal="right")

    headers = ["S.No", "Size", "GSM", "BF", "Weight"]
    row = 3

    # ✅ Group reels by SIZE instead of BF/GSM
    grouped = {}
    for reel in reels:
        grouped.setdefault(reel.size, []).append(reel)

    sno = 1
    for size, items in grouped.items():
        # ✅ Add group title like “Size: 69”
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        cell = ws.cell(row=row, column=1, value=f"Size: {size}")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")
        cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        ws.row_dimensions[row].height = 20
        row += 1

        # ✅ Headers under each size section
        for col, header in enumerate(headers, start=1):
            hcell = ws.cell(row=row, column=col, value=header)
            hcell.font = Font(bold=True)
            hcell.alignment = Alignment(horizontal="center")
            hcell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        row += 1

        # ✅ Data rows for this size
        thin_border = Border(left=Side(style="thin"), right=Side(style="thin"),
                             top=Side(style="thin"), bottom=Side(style="thin"))

        for reel in items:
            ws.cell(row=row, column=1, value=sno)
            ws.cell(row=row, column=2, value=reel.size)
            ws.cell(row=row, column=3, value=reel.gsm)
            ws.cell(row=row, column=4, value=reel.bf)
            ws.cell(row=row, column=5, value=reel.wt)

            for col in range(1, 6):
                ws.cell(row=row, column=col).border = thin_border
                ws.cell(row=row, column=col).alignment = Alignment(horizontal="center")

            sno += 1
            row += 1

        row += 1  # blank line between groups

    # ✅ Adjust column widths for better readability
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 10
    ws.column_dimensions['E'].width = 12

    file_path = "Available_Kraft_Reel_Stock.xlsx"
    wb.save(file_path)
    return send_file(file_path, as_attachment=True)


# Export CSV for soldF logs (no reel_no, no rate)
@app.route('/export/sold')
def export_sold():
    logs = SoldReel.query.order_by(SoldReel.sold_date.desc()).all()
    si = StringIO()
    cw = csv.writer(si)
    cw.writerow(['S.No', 'Size', 'GSM', 'BF', 'Weight', 'Paper Mill', 'Quantity Sold', 'Sold To', 'Sold Date'])
    for idx, l in enumerate(logs, start=1):
        cw.writerow([idx, l.size, l.gsm, l.bf, l.wt, l.paper_mill, l.quantity_sold, l.sold_to, l.sold_date])
    mem = BytesIO()
    mem.write(si.getvalue().encode('utf-8'))
    mem.seek(0)
    return send_file(mem, mimetype='text/csv', as_attachment=True, download_name='sold_log.csv')

# Chart data for dashboard
@app.route('/chart-data')
def chart_data():
    solds = SoldReel.query.all()
    size_counts = {}
    mill_counts = {}
    for s in solds:
        size_counts[s.size] = size_counts.get(s.size, 0) + s.quantity_sold
        mill_counts[s.paper_mill] = mill_counts.get(s.paper_mill, 0) + s.quantity_sold
    return jsonify({'size_counts': size_counts, 'mill_counts': mill_counts})

@app.route('/dashboard')
def dashboard():
    return render_template('dashboard.html')


if __name__ == '__main__':
    app.run(debug=True)
