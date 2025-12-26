from flask import Flask, request
import pandas as pd

app = Flask(__name__)

# ======================================================
# COLUMN MAPPINGS
# ======================================================
arrival_column_map = {
    'Villa': 'Villa No',
    'Guest Name:': 'Guest Name',
    'Pax': 'Pax',
    'M/P': 'MP',
    'Arr Flight': 'INT. flight time',
    'Tour Operator': 'Agent',
    'Dep Date': 'DEP Date No Nights'
}

departure_column_map = {
    'Villa No:': 'Villa No',
    'Guest Name': 'Guest Name',
    'Adults': 'Pax',
    'NAT': 'Nat',
    'M/P': 'MP',
    'Arr Date': 'ARR Date',
    'Tour Operator': 'Agent',
    'Dep Flight': 'Int. Flt/Time'
}

# ======================================================
# UTILITIES
# ======================================================
def normalize_columns(df):
    df = df.copy()
    df.columns = df.columns.astype(str).str.strip()
    df.columns = df.columns.str.replace(':','', regex=False)
    df.columns = df.columns.str.replace('\n',' ', regex=True)
    df.columns = df.columns.str.lower()
    return df

def clean_guest_names(series):
    names = series.dropna().astype(str).str.replace('*','',regex=False).str.strip()
    names = [n for n in names if n]
    return ' & '.join(sorted(set(names)))

def normalize_guest(val):
    if pd.isna(val) or val=='':
        return ''
    parts = [x.strip() for x in str(val).split('&')]
    return ' & '.join(sorted(parts))

def extract_flight(val):
    if pd.isna(val):
        return ''
    return str(val).split('@')[0].strip().replace(" ","").upper()

def normalize_date(val):
    """Normalize any date to YYYY-MM-DD string for comparison"""
    if pd.isna(val) or val == '':
        return None

    # Excel numeric date
    if isinstance(val, (int, float)):
        try:
            dt = pd.Timestamp('1899-12-30') + pd.to_timedelta(int(val), unit='D')
            return dt.strftime('%Y-%m-%d')
        except:
            return None

    # Pandas Timestamp or datetime
    if isinstance(val, (pd.Timestamp, pd.DatetimeIndex)):
        return val.strftime('%Y-%m-%d')

    # String: remove extra text like "03nights"
    val_str = str(val).split('\n')[0].strip()

    # Try parsing with dayfirst=True
    dt = pd.to_datetime(val_str, dayfirst=True, errors='coerce')
    if pd.isna(dt):
        # Fallback parsing without dayfirst
        dt = pd.to_datetime(val_str, dayfirst=False, errors='coerce')
    if pd.isna(dt):
        return None
    return dt.strftime('%Y-%m-%d')

def find_column(df, keywords):
    for col in df.columns:
        if all(k.lower() in col.lower() for k in keywords):
            return col
    return None

def read_uploaded_file(file, sheet_name=None):
    file.stream.seek(0)
    sheet = sheet_name if sheet_name else 0
    if file.filename.lower().endswith('.xlsx'):
        return pd.read_excel(file, sheet_name=sheet, engine='openpyxl')
    elif file.filename.lower().endswith('.xls'):
        return pd.read_excel(file, sheet_name=sheet, engine='xlrd')
    elif file.filename.lower().endswith('.csv'):
        return pd.read_csv(file)
    else:
        raise ValueError("Unsupported file type")

# ======================================================
# OPERA DATA CLEAN
# ======================================================
def preprocess_arrival(df):
    df = normalize_columns(df)
    villa_col = 'villa'
    guest_col = 'guest name'
    adults_col = 'adults'
    child_col = 'child'

    df[adults_col] = pd.to_numeric(df.get(adults_col, 0), errors='coerce').fillna(0)
    df[child_col] = pd.to_numeric(df.get(child_col, 0), errors='coerce').fillna(0)
    df['pax'] = (df[adults_col] + df[child_col]).astype(int)


    grouped = []
    for villa, group in df.groupby(villa_col):
        row = group.iloc[0].copy()
        row[guest_col] = ' & '.join(
            sorted(set(name.replace('*','').strip() for name in group[guest_col].dropna()))
        )
        row['pax'] = int(group['pax'].sum())
        grouped.append(row)

    return pd.DataFrame(grouped)

def preprocess_departure(df):
    df = normalize_columns(df)
    villa_col = find_column(df, ['villa'])
    guest_col = find_column(df, ['guest'])
    adults_col = find_column(df, ['adult'])
    child_col = find_column(df, ['child'])
    arr_date_col = find_column(df, ['arr date'])

    if adults_col:
        df[adults_col] = pd.to_numeric(df[adults_col], errors='coerce').fillna(0)
    if child_col:
        df[child_col] = pd.to_numeric(df[child_col], errors='coerce').fillna(0)

    if adults_col and child_col:
        df['pax'] = df[adults_col] + df[child_col]
    elif adults_col:
        df['pax'] = df[adults_col]
    else:
        df['pax'] = 0

    # Normalize Arrival Date
    if arr_date_col:
        df[arr_date_col] = df[arr_date_col].apply(normalize_date)

    def agg(x):
        row = x.iloc[0].copy()
        row[guest_col] = clean_guest_names(x[guest_col])
        row['pax'] = x['pax'].sum()
        if arr_date_col:
            row[arr_date_col] = x[arr_date_col].iloc[0]
        return row

    df_grouped = df.groupby(villa_col, as_index=False).apply(agg).reset_index(drop=True)
    return df_grouped

# ======================================================
# MAIN FILE SECTION
# ======================================================
def extract_section(df, start_text, stop_text):
    start_idx = stop_idx = None
    for i in range(len(df)):
        val = str(df.iloc[i,0]).strip().upper()
        if start_text.upper() in val:
            start_idx = i
        elif start_idx is not None and stop_text.upper() in val:
            stop_idx = i
            break
    if start_idx is None:
        return pd.DataFrame()
    header_row = start_idx + 1
    data_start = header_row + 1
    data_end = stop_idx if stop_idx else len(df)
    df_section = df.iloc[data_start:data_end].copy()
    df_section.columns = df.iloc[header_row].values
    df_section = df_section.dropna(how='all')
    return normalize_columns(df_section)

# ======================================================
# RECONCILIATION LOG
# ======================================================
def reconcile(opera_df, main_df, section_name, column_map):
    logs = []
    logs.append(f"<div class='log info'>Checking {section_name}</div>")

    villa_op_col = find_column(opera_df, ['villa'])
    villa_main_col = find_column(main_df, ['villa'])
    if not villa_main_col:
        logs.append("<div class='log error'>Villa column missing in Main File</div>")
        return logs

    for _, op in opera_df.iterrows():
        villa = op[villa_op_col]
        main_rows = main_df[main_df[villa_main_col] == villa]

        if main_rows.empty:
            logs.append(f"<div class='log error'>Villa {villa} missing in Main File</div>")
            continue

        main = main_rows.iloc[0]

        for op_col, main_col in column_map.items():
            if section_name.upper() == "DEPARTURE" and op_col.lower().startswith('adult'):
                op_val = op.get('pax', 0)
                main_val = main.get(main_col.lower().replace(':',''), 0)
            else:
                op_val = op.get(op_col.lower().replace(':',''), '')
                main_val = main.get(main_col.lower().replace(':',''), '')

                if main_val in [None, '', pd.NaT]:
                    logs.append(f"<div class='log warn'>Villa {villa} | {op_col} missing in Main File (Opera: {op_val})</div>")
                    continue

            if 'guest' in op_col.lower():
                op_val = normalize_guest(op_val)
                main_val = normalize_guest(main_val)

            if 'flight' in op_col.lower():
                op_val = extract_flight(op_val)
                main_val = extract_flight(main_val)

            if 'date' in op_col.lower():
                op_val = normalize_date(op_val)
                main_val = normalize_date(main_val)

            if str(op_val).strip() != str(main_val).strip():
                logs.append(f"<div class='log warn'>Villa {villa} | {op_col} mismatch (Opera: {op_val} | Main: {main_val})</div>")
            else:
                logs.append(f"<div class='log ok'>Villa {villa} | {op_col} OK</div>")

    return logs

# ======================================================
# ROUTE
# ======================================================
@app.route('/', methods=['GET','POST'])
def upload():
    logs = ""
    if request.method == 'POST':
        arrival_opera = departure_opera = None
        main_arrival = main_departure = None

        if request.files.get('arrival') and request.files['arrival'].filename:
            arrival_opera = preprocess_arrival(read_uploaded_file(request.files['arrival']))

        if request.files.get('departure') and request.files['departure'].filename:
            departure_opera = preprocess_departure(read_uploaded_file(request.files['departure']))

        if request.files.get('mainfile') and request.files['mainfile'].filename:
            sheet = request.form.get('sheetname')
            main_raw = read_uploaded_file(request.files['mainfile'], sheet)
            main_arrival = extract_section(main_raw, 'ARRIVAL', 'TOTAL ARRIVALS')
            main_departure = extract_section(main_raw, 'DEPARTURE', 'TOTAL DEPARTURES')

        if arrival_opera is not None and not main_arrival.empty:
            logs += "".join(reconcile(arrival_opera, main_arrival, "ARRIVAL", arrival_column_map))

        if departure_opera is not None and not main_departure.empty:
            logs += "".join(reconcile(departure_opera, main_departure, "DEPARTURE", departure_column_map))

    return f"""
<html>
<head>
<style>
body {{
    background: #1e1e1e;
    color: #ddd;
    font-family: Consolas, monospace;
    margin: 0;
    padding: 0;
    display: flex;
    flex-direction: column;
    align-items: center;
}}
h3 {{
    margin: 20px 0;
    color: #4caf50;
}}
form {{
    margin-bottom: 20px;
    text-align: center;
}}
button {{
    background: #4caf50;
    border: none;
    padding: 8px 16px;
    color: #fff;
    cursor: pointer;
    font-size: 14px;
    border-radius: 4px;
}}
button:hover {{
    background: #45a049;
}}
#log-box {{
    width: 80%;
    height: 400px;
    background: #000;
    border: 2px solid #333;
    border-radius: 6px;
    padding: 10px;
    overflow-y: auto;
    box-shadow: 0 0 10px #000;
    font-size: 14px;
    line-height: 1.4;
}}
.log {{ padding: 2px 0; }}
.ok {{ color: #4caf50; }}
.warn {{ color: #FFD700; }}
.error {{ color: #f44336; }}
.info {{ color: #03a9f4; }}
</style>
</head>
<body>
<h3>Opera ↔ Main Reconciliation</h3>

<form method="post" enctype="multipart/form-data">
    Arrival (Opera): <input type="file" name="arrival"><br><br>
    Departure (Opera): <input type="file" name="departure"><br><br>
    Main File: <input type="file" name="mainfile"><br><br>
    Sheet: <input type="text" name="sheetname"><br><br>
    <button>Run Reconciliation</button>
</form>

<div id="log-box"></div>

<script>
const logs = `{logs}`;
const logBox = document.getElementById('log-box');

logs.split(/<div class='log/).forEach((part, index) => {{
    if (!part.trim()) return;
    const divStart = "<div class='log" + part;
    setTimeout(() => {{
        const temp = document.createElement('div');
        temp.innerHTML = divStart;
        logBox.appendChild(temp.firstChild);
        logBox.scrollTop = logBox.scrollHeight;
    }}, index * 50);
}});
</script>

</body>
</html>
"""

if __name__ == "__main__":
    app.run(debug=True)
