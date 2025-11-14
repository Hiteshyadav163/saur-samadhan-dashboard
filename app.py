import os
import pandas as pd
from flask import Flask, render_template, request, flash, send_from_directory, url_for
from werkzeug.utils import secure_filename
from datetime import datetime, timedelta
import json
import colorsys
import logging

# ================== FLASK SETUP ==================
app = Flask(__name__)
app.secret_key = 'saur-samadhan-key'
logging.basicConfig(level=logging.INFO)

UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER

# ================== UTILS ==================
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() == 'xlsx'

def parse_geo_tag(geo_str):
    try:
        if pd.isna(geo_str): return None, None
        parts = str(geo_str).split(",")
        if len(parts) == 2:
            return float(parts[0].strip()), float(parts[1].strip())
    except: pass
    return None, None

def generate_colors(n):
    return [f'#{int(255*r):02x}{int(255*g):02x}{int(255*b):02x}' 
            for r, g, b in [colorsys.hsv_to_rgb(i/n, 0.7, 0.7) for i in range(n)]]

def df_to_html_table(df, table_id):
    if df.empty: return "<p>No Data</p>"
    return df.to_html(index=False, table_id=table_id, classes='data-table', border=0, escape=False)

# ================== MAIN ROUTE ==================
@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        file = request.files.get('file')
        if not file or not allowed_file(file.filename):
            flash("Please upload a valid .xlsx file", "error")
            return render_template('upload.html')

        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        ts = datetime.now().strftime('%Y%m%d_%H%M%S')
        html_name = f"dashboard_{ts}.html"
        excel_name = f"summary_{ts}.xlsx"
        html_path = os.path.join(app.config['OUTPUT_FOLDER'], html_name)
        excel_path = os.path.join(app.config['OUTPUT_FOLDER'], excel_name)

        try:
            # Load & Clean
            logging.info("Loading Excel...")
            df = pd.read_excel(filepath)

            # Date parsing
            df['Complaint Date'] = pd.to_datetime(df['Complaint Date'], errors='coerce', dayfirst=True)
            df['Close Date'] = pd.to_datetime(df['Close Date'], errors='coerce', dayfirst=True)
            df['Latitude'], df['Longitude'] = zip(*df['Geo Tag'].apply(parse_geo_tag))
            df['Grievance Status'] = df['Grievance Status'].astype(str).str.strip().str.title().str.replace(" ", "")

            # Core Data
            districts = sorted(df['District Name'].dropna().unique())
            today = pd.Timestamp('today').normalize()
            last_30 = today - timedelta(days=30)

            # Charts
            status_counts = df['Grievance Status'].value_counts().to_dict()
            district_counts = df['District Name'].value_counts().to_dict()
            colors = generate_colors(len(districts))
            district_colors = dict(zip(districts, colors))

            # Daily activity
            daily_rec = df.groupby(df['Complaint Date'].dt.date).size()
            daily_cls = df.groupby(df['Close Date'].dt.date).size()
            dates = pd.date_range(last_30, today)
            daily_df = pd.DataFrame({
                'Received': daily_rec.reindex(dates.date, fill_value=0),
                'Closed': daily_cls.reindex(dates.date, fill_value=0)
            }, index=dates)

            # District Summary
            logging.info("Building district summary...")
            grouped = df.groupby('District Name')
            district_rows = []
            for i, dist in enumerate(districts, 1):
                g = grouped.get_group(dist) if dist in grouped.groups else pd.DataFrame()
                total = len(g)
                today_rec = len(g[g['Complaint Date'].dt.date == today.date()])
                today_cls = len(g[g['Close Date'].dt.date == today.date()])
                total_cls = len(g[g['Close Date'].notna()])
                last30_rec = len(g[g['Complaint Date'] >= last_30])
                last30_cls = len(g[g['Close Date'].notna() & (g['Close Date'] >= last_30)])
                balance = total - total_cls
                balance_30 = last30_rec - last30_cls
                district_rows.append([i, dist, today_rec, total, today_cls, total_cls, balance, last30_rec, last30_cls, balance_30])

            district_df = pd.DataFrame(district_rows, columns=[
                "S.No", "District", "Today Rec", "Total", "Today Closed", "Total Closed",
                "Balance", "Last 30 Rec", "Last 30 Closed", "Balance 30"
            ])
            total_row = ["", "TOTAL"] + district_df.iloc[:, 2:].sum().astype(int).tolist()
            district_df.loc[len(district_df)] = total_row

            # Daily Summary
            daily_rows = []
            for i, d in enumerate(dates, 1):
                rec = int(daily_df.loc[d, 'Received'])
                cls = int(daily_df.loc[d, 'Closed'])
                cum_rec = daily_df['Received'][:d].sum()
                cum_cls = daily_df['Closed'][:d].sum()
                balance = cum_rec - cum_cls
                daily_rows.append([i, d.strftime('%Y-%m-%d'), rec, cum_rec, cls, cum_cls, balance])
            daily_summary_df = pd.DataFrame(daily_rows, columns=[
                "S.No", "Date", "Rec Today", "Total Rec", "Closed Today", "Total Closed", "Balance"
            ])

            # Save Excel
            with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
                district_df.to_excel(writer, sheet_name="District Summary", index=False)
                daily_summary_df.to_excel(writer, sheet_name="Daily Summary", index=False)
                df.to_excel(writer, sheet_name="Raw Data", index=False)

            # HTML Dashboard
            status_chart = json.dumps({
                "type": "bar",
                "data": {"labels": list(status_counts.keys()), "datasets": [{
                    "data": list(status_counts.values()),
                    "backgroundColor": ["#FF6384", "#36A2EB", "#FFCE56", "#4BC0C0"][:len(status_counts)]
                }]}
            })
            district_chart = json.dumps({
                "type": "pie",
                "data": {"labels": list(district_counts.keys()), "datasets": [{
                    "data": list(district_counts.values()),
                    "backgroundColor": [district_colors.get(d, '#888') for d in district_counts]
                }]}
            })
            line_chart = json.dumps({
                "type": "line",
                "data": {
                    "labels": [d.strftime("%Y-%m-%d") for d in daily_df.index],
                    "datasets": [
                        {"label": "Received", "data": daily_df["Received"].tolist(), "borderColor": "#36A2EB", "fill": False},
                        {"label": "Closed", "data": daily_df["Closed"].tolist(), "borderColor": "#4CAF50", "fill": False}
                    ]
                }
            })

            html_content = f"""
            <!DOCTYPE html>
            <html>
            <head>
                <title>Saur Samadhan Dashboard</title>
                <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
                <script src="https://code.jquery.com/jquery-3.6.0.min.js"></script>
                <link rel="stylesheet" href="https://cdn.datatables.net/1.13.6/css/jquery.dataTables.min.css">
                <script src="https://cdn.datatables.net/1.13.6/js/jquery.dataTables.min.js"></script>
                <style>
                    body {{ font-family: Arial; margin: 20px; background: #f4f4f4; }}
                    .container {{ max-width: 1200px; margin: auto; background: white; padding: 20px; border-radius: 10px; box-shadow: 0 0 10px rgba(0,0,0,0.1); }}
                    .chart {{ height: 300px; margin: 20px 0; }}
                    table.data-table {{ width: 100%; margin-top: 20px; }}
                    .download {{ text-align: center; margin: 20px 0; }}
                    .download a {{ margin: 0 10px; padding: 10px 20px; background: #007bff; color: white; text-decoration: none; border-radius: 5px; }}
                </style>
            </head>
            <body>
            <div class="container">
                <h1 style="text-align:center; color:#007bff;">Saur Samadhan Grievance Dashboard</h1>
                <div class="download">
                    <a href="{url_for('serve', filename=excel_name)}" download>Download Excel</a>
                </div>
                <div style="display:flex; gap:20px; flex-wrap:wrap;">
                    <div style="flex:1; min-width:300px;"><canvas class="chart" id="statusChart"></canvas></div>
                    <div style="flex:1; min-width:300px;"><canvas class="chart" id="districtChart"></canvas></div>
                </div>
                <div><canvas class="chart" id="lineChart" style="height:400px;"></canvas></div>
                <h2>District Summary</h2>
                {df_to_html_table(district_df, 'district-table')}
                <h2>Daily Summary (Last 30 Days)</h2>
                {df_to_html_table(daily_summary_df, 'daily-table')}
            </div>
            <script>
                new Chart(document.getElementById('statusChart'), {status_chart});
                new Chart(document.getElementById('districtChart'), {district_chart});
                new Chart(document.getElementById('lineChart'), {line_chart});
                $(document).ready(function() {{
                    $('#district-table, #daily-table').DataTable({{ paging: true, searching: true, ordering: true }});
                }});
            </script>
            </body>
            </html>
            """
            with open(html_path, 'w', encoding='utf-8') as f:
                f.write(html_content)

            flash("Dashboard generated successfully!", "success")
            return render_template('upload.html',
                                   dashboard_url=url_for('serve', filename=html_name),
                                   excel_url=url_for('serve', filename=excel_name))

        except Exception as e:
            logging.error(f"Error: {e}")
            flash(f"Error: {str(e)}", "error")
            return render_template('upload.html')

    return render_template('upload.html')

# ================== SERVE FILES ==================
@app.route('/outputs/<filename>')
def serve(filename):
    return send_from_directory(app.config['OUTPUT_FOLDER'], filename)

# ================== RUN ==================
if __name__ == '__main__':
    app.run(debug=True)