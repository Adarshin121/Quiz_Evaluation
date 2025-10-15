from flask import Flask, request, render_template_string, send_file, redirect, url_for, flash
import pandas as pd
import io, math
from werkzeug.utils import secure_filename

ALLOWED_EXT = {'csv', 'xls', 'xlsx'}
app = Flask(__name__)
app.secret_key = 'replace-with-a-secure-key'  # for flash messages

HTML = """
<!doctype html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Grade Scaler</title>
    <style>
        :root {
            --primary: #4361ee;
            --primary-dark: #3a56d4;
            --secondary: #7209b7;
            --success: #4cc9f0;
            --light: #f8f9fa;
            --dark: #212529;
            --gray: #6c757d;
            --danger: #e63946;
            --border-radius: 8px;
            --box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
            --transition: all 0.3s ease;
        }

        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        }

        body {
            background: linear-gradient(135deg, #f5f7fa 0%, #c3cfe2 100%);
            color: var(--dark);
            line-height: 1.6;
            min-height: 100vh;
            padding: 20px;
        }

        .container {
            max-width: 1000px;
            margin: 0 auto;
            background-color: white;
            border-radius: var(--border-radius);
            box-shadow: var(--box-shadow);
            overflow: hidden;
        }

        header {
            background: linear-gradient(to right, var(--primary), var(--secondary));
            color: white;
            padding: 30px 20px;
            text-align: center;
        }

        header h1 {
            font-size: 2.2rem;
            margin-bottom: 10px;
        }

        header p {
            font-size: 1.1rem;
            opacity: 0.9;
        }

        .content {
            padding: 30px;
        }

        .card {
            background-color: white;
            border-radius: var(--border-radius);
            box-shadow: var(--box-shadow);
            padding: 25px;
            margin-bottom: 25px;
        }

        h2 {
            color: var(--primary);
            margin-bottom: 20px;
            font-size: 1.5rem;
            border-bottom: 2px solid var(--light);
            padding-bottom: 10px;
        }

        .form-group {
            margin-bottom: 20px;
        }

        label {
            display: block;
            margin-bottom: 8px;
            font-weight: 600;
            color: var(--dark);
        }

        input[type="text"],
        input[type="number"],
        input[type="file"] {
            width: 100%;
            padding: 12px 15px;
            border: 1px solid #ddd;
            border-radius: var(--border-radius);
            font-size: 1rem;
            transition: var(--transition);
        }

        input[type="text"]:focus,
        input[type="number"]:focus {
            border-color: var(--primary);
            box-shadow: 0 0 0 3px rgba(67, 97, 238, 0.2);
            outline: none;
        }

        .btn {
            display: inline-block;
            background: var(--primary);
            color: white;
            padding: 14px 28px;
            border: none;
            border-radius: var(--border-radius);
            cursor: pointer;
            font-size: 1rem;
            font-weight: 600;
            transition: var(--transition);
            text-align: center;
            width: 100%;
        }

        .btn:hover {
            background: var(--primary-dark);
            transform: translateY(-2px);
            box-shadow: 0 6px 12px rgba(0, 0, 0, 0.15);
        }

        .alert {
            padding: 15px;
            border-radius: var(--border-radius);
            margin-bottom: 20px;
        }

        .alert-danger {
            background-color: rgba(230, 57, 70, 0.1);
            border: 1px solid var(--danger);
            color: var(--danger);
        }

        .alert ul {
            margin-left: 20px;
        }

        .preview-section {
            margin-top: 30px;
        }

        table {
            width: 100%;
            border-collapse: collapse;
            margin: 20px 0;
            font-size: 0.9rem;
        }

        table th {
            background-color: var(--primary);
            color: white;
            text-align: left;
            padding: 12px 15px;
        }

        table td {
            padding: 10px 15px;
            border-bottom: 1px solid #ddd;
        }

        table tr:nth-child(even) {
            background-color: #f8f9fa;
        }

        table tr:hover {
            background-color: #e9ecef;
        }

        .download-link {
            display: inline-block;
            background: var(--secondary);
            color: white;
            padding: 12px 24px;
            border-radius: var(--border-radius);
            text-decoration: none;
            font-weight: 600;
            transition: var(--transition);
            margin-top: 15px;
        }

        .download-link:hover {
            background: #5a08a1;
            transform: translateY(-2px);
            box-shadow: 0 4px 8px rgba(0, 0, 0, 0.15);
        }

        .notes {
            background-color: #f8f9fa;
            padding: 20px;
            border-radius: var(--border-radius);
            margin-top: 30px;
        }

        .notes h3 {
            color: var(--primary);
            margin-bottom: 15px;
        }

        .notes ul {
            margin-left: 20px;
        }

        .notes li {
            margin-bottom: 8px;
        }

        footer {
            text-align: center;
            padding: 20px;
            color: var(--gray);
            font-size: 0.9rem;
            border-top: 1px solid #eee;
            margin-top: 30px;
        }

        @media (max-width: 768px) {
            .container {
                margin: 10px;
            }
            
            .content {
                padding: 15px;
            }
            
            table {
                font-size: 0.8rem;
            }
        }
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>Grade Scaler</h1>
            <p>Easily convert grades from one scale to another</p>
        </header>
        
        <div class="content">
            <div class="card">
                <h2>Upload and Scale Grades</h2>
                <form method="post" enctype="multipart/form-data">
                    <div class="form-group">
                        <label for="file">File (CSV or Excel):</label>
                        <input type="file" name="file" id="file" required>
                    </div>
                    
                    <div class="form-group">
                        <label for="name_col">Student name column:</label>
                        <input type="text" name="name_col" id="name_col" value="First name" required>
                    </div>
                    
                    <div class="form-group">
                        <label for="grade_col">Grade column (current):</label>
                        <input type="text" name="grade_col" id="grade_col" value="Grade/50.00" required>
                    </div>
                    
                    <div class="form-group">
                        <label for="orig_max">Original max score (e.g. 50):</label>
                        <input type="number" name="orig_max" id="orig_max" value="50" step="1" min="1" required>
                    </div>
                    
                    <div class="form-group">
                        <label for="target_max">Target max score (e.g. 30, 20, 10):</label>
                        <input type="number" name="target_max" id="target_max" value="10" step="1" min="1" required>
                    </div>
                    
                    <button type="submit" class="btn">Upload & Process</button>
                </form>
            </div>

            {% with messages = get_flashed_messages() %}
                {% if messages %}
                    <div class="alert alert-danger">
                        <ul>
                        {% for m in messages %}
                            <li>{{ m }}</li>
                        {% endfor %}
                        </ul>
                    </div>
                {% endif %}
            {% endwith %}

            {% if preview_html %}
                <div class="preview-section">
                    <h2>Preview (first 100 rows)</h2>
                    <div class="table-container">
                        {{ preview_html|safe }}
                    </div>
                    <a href="{{ download_url }}" class="download-link">Download processed CSV</a>
                </div>
            {% endif %}

            <div class="notes">
                <h3>Notes:</h3>
                <ul>
                    <li><strong>Rounding:</strong> fractional part ≥ 0.5 → round up; else round down.</li>
                    <li><strong>Accepted file types:</strong> .csv, .xls, .xlsx</li>
                    <li>All data processing happens securely on the server - your files are not stored permanently.</li>
                </ul>
            </div>
        </div>
        
        <footer>
            <p>Grade Scaler &copy; 2023 | Secure and Easy Grade Conversion</p>
        </footer>
    </div>
</body>
</html>
"""

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.',1)[1].lower() in ALLOWED_EXT

def custom_round_half_up(x):
    # x: float
    if pd.isna(x):
        return x
    flo = math.floor(x)
    frac = x - flo
    return math.ceil(x) if frac >= 0.5 else flo

@app.route('/', methods=['GET','POST'])
def index():
    if request.method == 'POST':
        f = request.files.get('file')
        if not f or f.filename == '':
            flash('No file selected')
            return redirect(request.url)
        filename = secure_filename(f.filename)
        if not allowed_file(filename):
            flash('File extension not allowed. Use csv/xls/xlsx.')
            return redirect(request.url)

        name_col = request.form.get('name_col', 'First name').strip()
        grade_col = request.form.get('grade_col', 'Grade/50.00').strip()
        try:
            orig_max = float(request.form.get('orig_max', '50'))
            target_max = float(request.form.get('target_max', '10'))
            if orig_max <= 0 or target_max <= 0:
                raise ValueError
        except:
            flash('Invalid original/target max values.')
            return redirect(request.url)

        # Read file into DataFrame
        try:
            ext = filename.rsplit('.',1)[1].lower()
            if ext == 'csv':
                df = pd.read_csv(f)
            else:
                # xls / xlsx
                df = pd.read_excel(f)
        except Exception as e:
            flash(f'Error reading file: {e}')
            return redirect(request.url)

        if name_col not in df.columns or grade_col not in df.columns:
            flash(f"Columns not found. Available columns: {', '.join(df.columns[:50])}")
            return redirect(request.url)

        # Work on a copy to avoid changing original df
        out = df[[name_col, grade_col]].copy()

        # Try to coerce grade column to numeric
        out[grade_col] = pd.to_numeric(out[grade_col], errors='coerce')

        # Scaling
        def scale_and_round(val):
            if pd.isna(val):
                return val
            scaled = (val / orig_max) * target_max
            return custom_round_half_up(scaled)

        new_col_name = f"{grade_col}_out_of_{int(target_max)}"
        out[new_col_name] = out[grade_col].apply(scale_and_round)

        # Sort by name column (case-insensitive)
        out_sorted = out.sort_values(by=name_col, key=lambda col: col.str.lower().fillna(''))
        out_sorted = out_sorted.reset_index(drop=True)

        # make CSV bytes for download
        csv_buffer = io.StringIO()
        out_sorted.to_csv(csv_buffer, index=False)
        csv_bytes = io.BytesIO(csv_buffer.getvalue().encode('utf-8'))
        csv_bytes.seek(0)

        # store output in Flask session-like memory by giving it a name in memory
        # simpler: return a response with preview + link to download route that serves the bytes
        # We'll store bytes in a global dict for quick demo (not for production)
        key = 'last_processed.csv'
        app.config[key] = csv_bytes  # keep in memory for download route

        # produce an HTML preview (first 100 rows)
        preview_html = out_sorted.head(100).to_html(index=False)

        download_url = url_for('download_processed', key=key)
        return render_template_string(HTML, preview_html=preview_html, download_url=download_url)

    return render_template_string(HTML, preview_html=None)

@app.route('/download/<key>')
def download_processed(key):
    csv_bytes = app.config.get(key)
    if not csv_bytes:
        flash('No processed file present. Upload and process first.')
        return redirect(url_for('index'))
    # return file with a friendly name
    return send_file(
        csv_bytes,
        mimetype='text/csv',
        as_attachment=True,
        download_name='processed_grades.csv'
    )

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
