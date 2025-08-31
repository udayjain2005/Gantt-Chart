import os
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.patches import Patch
from matplotlib.ticker import FuncFormatter
from io import BytesIO
from typing import List, Optional, Iterable
from flask import Flask, render_template, request, send_file, make_response, redirect, url_for
import datetime as _dt

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
DEFAULT_EXCEL_FILENAME = 'Final Data.xlsx'
DEFAULT_EXCEL_PATH = os.path.join(os.path.dirname(__file__), DEFAULT_EXCEL_FILENAME)
DATE_COLUMNS = ["Start Date", "End Date"]
REQUIRED_COLUMNS = ["Event Name", "Start Date", "End Date", "Priority"]
OPTIONAL_COLUMNS = ["Duration", "Sector", "Location"]
GROUPABLE_DIMENSIONS = ["Event Name", "Sector", "Location", "Priority"]
LABEL_FALLBACK = "Event Name"
X_SCALE_OPTIONS = ["Auto", "Year", "Quarter", "Month", "Week", "Day"]

PRIORITY_PALETTE = ["#0033A0", "#3761A8", "#6BAED6", "#8892B0", "#B4C4D9"]
FALLBACK_COLOR = "#CCCCCC"
BG_COLOR = "#FFFFFF"
GRID_COLOR = "#E0E0E0"
TEXT_COLOR = "#222222"

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def parse_dates(df: pd.DataFrame) -> pd.DataFrame:
    for col in DATE_COLUMNS:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce')
    return df


def ensure_end_dates(df: pd.DataFrame) -> pd.DataFrame:
    if "End Date" in df.columns and "Duration" in df.columns:
        missing_mask = df["End Date"].isna() & df["Duration"].notna()
        df.loc[missing_mask, "End Date"] = df.loc[missing_mask, "Start Date"] + pd.to_timedelta(df.loc[missing_mask, "Duration"], unit='D')
    if "Duration" in df.columns:
        has_both = df["Start Date"].notna() & df["End Date"].notna()
        df.loc[has_both, "Duration"] = (df.loc[has_both, "End Date"] - df.loc[has_both, "Start Date"]).dt.days
    return df


def validate_columns(df: pd.DataFrame):
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")


def assign_colors(priorities: Iterable[str]):
    unique = list(dict.fromkeys(priorities))
    return {p: PRIORITY_PALETTE[i % len(PRIORITY_PALETTE)] for i, p in enumerate(unique)}


def ensure_id_column(df: pd.DataFrame) -> pd.DataFrame:
    if 'ID' not in df.columns:
        # create stable incremental IDs
        df.insert(0, 'ID', range(1, len(df) + 1))
    else:
        # ensure numeric and unique; if gaps exist keep them, new rows will append max+1
        df['ID'] = pd.to_numeric(df['ID'], errors='coerce')
        if df['ID'].isna().any():
            max_id = int(df['ID'].max(skipna=True) or 0)
            for idx in df[df['ID'].isna()].index:
                max_id += 1
                df.at[idx, 'ID'] = max_id
        df['ID'] = df['ID'].astype(int)
    return df


def load_data(path: str) -> pd.DataFrame:
    if not os.path.exists(path):
        # Create empty template if missing
        cols = ['ID'] + REQUIRED_COLUMNS + OPTIONAL_COLUMNS
        base = pd.DataFrame(columns=cols)
        base.to_excel(path, index=False)
    df = pd.read_excel(path)
    df.columns = [c.strip() for c in df.columns]
    for col in df.columns:
        if df[col].dtype == object:
            df[col] = df[col].astype(str).str.strip()
    df = ensure_id_column(df)
    validate_columns(df)
    df = parse_dates(df)
    df = ensure_end_dates(df)
    # Filter invalid dates but keep all for editing page; filtering only for chart
    df.sort_values(["Start Date", "End Date"], inplace=True, na_position='last')
    df.reset_index(drop=True, inplace=True)
    return df


def save_data(df: pd.DataFrame):
    # Recompute duration
    if 'Start Date' in df.columns and 'End Date' in df.columns:
        valid = df['Start Date'].notna() & df['End Date'].notna()
        if 'Duration' not in df.columns:
            df['Duration'] = None
        df.loc[valid, 'Duration'] = (pd.to_datetime(df.loc[valid, 'End Date']) - pd.to_datetime(df.loc[valid, 'Start Date'])).dt.days
    df.to_excel(DEFAULT_EXCEL_PATH, index=False)
    # update cache
    global _data_cache, _data_mtime
    _data_cache = df.copy()
    try:
        _data_mtime = os.path.getmtime(DEFAULT_EXCEL_PATH)
    except OSError:
        _data_mtime = None


def format_y_labels(df: pd.DataFrame, y_axis: str):
    if y_axis != 'Event Name':
        return df['Event Name'].astype(str).tolist()
    labels = df['Event Name'].astype(str).tolist()
    if 'Sector' in df.columns:
        enriched = []
        for e, s in zip(labels, df.get('Sector', [])):
            if pd.notna(s) and s and s != e:
                enriched.append(f"{e} ({s})")
            else:
                enriched.append(e)
        labels = enriched
    return labels


def filter_dataframe(df: pd.DataFrame,
                     priorities: Optional[List[str]] = None,
                     sectors: Optional[List[str]] = None,
                     locations: Optional[List[str]] = None,
                     start_date: Optional[str] = None,
                     end_date: Optional[str] = None,
                     search: Optional[str] = None) -> pd.DataFrame:
    filtered = df.copy()
    # keep rows with valid dates only for chart
    filtered = filtered[filtered['Start Date'].notna() & filtered['End Date'].notna()]
    if priorities:
        vals = [p for p in priorities if p and p != 'All']
        if vals:
            filtered = filtered[filtered['Priority'].isin(vals)]
    if sectors and 'Sector' in filtered.columns:
        vals = [s for s in sectors if s and s != 'All']
        if vals:
            filtered = filtered[filtered['Sector'].isin(vals)]
    if locations and 'Location' in filtered.columns:
        vals = [l for l in locations if l and l != 'All']
        if vals:
            filtered = filtered[filtered['Location'].isin(vals)]
    if start_date:
        try:
            sd = pd.to_datetime(start_date)
            filtered = filtered[filtered['End Date'] >= sd]
        except ValueError:
            pass
    if end_date:
        try:
            ed = pd.to_datetime(end_date)
            filtered = filtered[filtered['Start Date'] <= ed]
        except ValueError:
            pass
    if search:
        s = search.lower()
        filtered = filtered[filtered['Event Name'].str.lower().str.contains(s)]
    return filtered


def aggregate_by_dimension(df: pd.DataFrame, dimension: str) -> pd.DataFrame:
    if dimension not in GROUPABLE_DIMENSIONS or dimension == 'Event Name' or dimension not in df.columns:
        return df.copy()
    rows = []
    for key, g in df.groupby(dimension):
        g_sorted = g.sort_values(['Start Date', 'End Date'])
        row = {
            'Event Name': str(key),
            'Start Date': g_sorted['Start Date'].min(),
            'End Date': g_sorted['End Date'].max(),
            'Priority': g_sorted.iloc[0]['Priority']
        }
        for col in ['Sector', 'Location']:
            if col in g_sorted.columns:
                if col == dimension:
                    row[col] = key
                else:
                    vals = g_sorted[col].dropna().unique()
                    row[col] = vals[0] if len(vals) == 1 else ''
        rows.append(row)
    agg = pd.DataFrame(rows).sort_values(['Start Date', 'End Date'])
    agg.reset_index(drop=True, inplace=True)
    return agg


def assigned_ordered_colors(df: pd.DataFrame, color_map: dict):
    seen = []
    for p in df['Priority']:
        if p not in seen:
            seen.append(p)
    for p in seen:
        yield p, color_map.get(p, FALLBACK_COLOR)


def build_label_options(df: pd.DataFrame) -> List[str]:
    cols = [c for c in ["Event Name", "Priority", "Sector", "Location", "Duration"] if c in df.columns]
    if LABEL_FALLBACK not in cols:
        cols.insert(0, LABEL_FALLBACK)
    if 'None' not in cols:
        cols = ['None'] + cols
    return cols

# ---------------------------------------------------------------------------
# X-Axis scaling helper
# ---------------------------------------------------------------------------

def apply_x_axis(ax, df: pd.DataFrame, scale: str):
    start = df['Start Date'].min()
    end = df['End Date'].max()
    if pd.isna(start) or pd.isna(end):
        return
    if scale == 'Year':
        ax.xaxis.set_major_locator(mdates.YearLocator())
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
    elif scale == 'Quarter':
        qs = pd.date_range(start=start.to_period('Q').start_time, end=end.to_period('Q').end_time, freq='QS')
        ax.set_xticks(qs.to_pydatetime())
        def qfmt(x, pos):
            d = mdates.num2date(x)
            q = (d.month - 1)//3 + 1
            return f"Q{q} {d.year}"
        ax.xaxis.set_major_formatter(FuncFormatter(qfmt))
    elif scale == 'Month':
        ax.xaxis.set_major_locator(mdates.MonthLocator())
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%b %Y'))
    elif scale == 'Week':
        ax.xaxis.set_major_locator(mdates.WeekdayLocator(byweekday=mdates.MO))
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%d %b'))
    elif scale == 'Day':
        ax.xaxis.set_major_locator(mdates.DayLocator(interval=1))
        span_days = (end - start).days
        fmt = '%d %b' if span_days < 120 else '%d %b %Y'
        ax.xaxis.set_major_formatter(mdates.DateFormatter(fmt))
    else:  # Auto
        locator = mdates.AutoDateLocator(minticks=4, maxticks=12)
        ax.xaxis.set_major_locator(locator)
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%b %Y'))
    ax.set_xlim(start, end)

# ---------------------------------------------------------------------------
# Chart Generation
# ---------------------------------------------------------------------------

def generate_gantt_image(df: pd.DataFrame, title: str, label_field: str, y_axis: str, x_scale: str, figsize=(14, 8), dpi=150) -> bytes:
    plt.close('all')
    plt.style.use('seaborn-v0_8-whitegrid')
    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    fig.patch.set_facecolor(BG_COLOR)
    ax.set_facecolor(BG_COLOR)

    if label_field not in df.columns and label_field != 'None':
        label_field = LABEL_FALLBACK if LABEL_FALLBACK in df.columns else (df.columns[0] if len(df.columns) else '')

    if df.empty:
        ax.text(0.5, 0.5, 'No data for selected filters', ha='center', va='center', fontsize=12, color=TEXT_COLOR)
        ax.axis('off')
    else:
        color_map = assign_colors(df['Priority'].tolist())
        y_positions = list(range(len(df)))[::-1]
        for idx, (i, row) in enumerate(df.iterrows()):
            start = row['Start Date']
            end = row['End Date']
            if pd.isna(start) or pd.isna(end):
                continue
            duration_days = (end - start).days if pd.notna(end) and pd.notna(start) else 0
            y = y_positions[idx]
            ax.barh(y=y,
                    width=duration_days if duration_days > 0 else 0.25,
                    left=start,
                    height=0.55,
                    color=color_map.get(row['Priority'], FALLBACK_COLOR),
                    edgecolor='none')
            if label_field != 'None':
                label_text = str(row.get(label_field, ''))
                if duration_days > 3:
                    ax.text(start + (end - start) / 2, y, label_text, ha='center', va='center', fontsize=8, color='white')
                else:
                    ax.text(start, y, label_text, ha='left', va='center', fontsize=7, color=TEXT_COLOR)
        ax.set_yticks(y_positions)
        ax.set_yticklabels(format_y_labels(df, y_axis), fontsize=9, color=TEXT_COLOR)
        apply_x_axis(ax, df, x_scale)
        ax.tick_params(axis='x', labelsize=9, colors=TEXT_COLOR, rotation=45)
        ax.tick_params(axis='y', labelsize=9, colors=TEXT_COLOR)
        ax.grid(True, axis='x', linestyle='-', linewidth=0.5, color=GRID_COLOR, alpha=0.7)
        ax.grid(False, axis='y')
        for spine in ['top', 'right', 'left', 'bottom']:
            ax.spines[spine].set_visible(False)
        legend_elements = [Patch(facecolor=clr, edgecolor='none', label=prio) for prio, clr in assigned_ordered_colors(df, color_map)]
        if legend_elements:
            ax.legend(handles=legend_elements, title='Priority', frameon=False, loc='upper left', bbox_to_anchor=(1.01, 1.0))
    ax.set_title(title, fontsize=14, weight='bold', color=TEXT_COLOR, pad=16)
    fig.tight_layout()
    bio = BytesIO()
    fig.savefig(bio, format='png', bbox_inches='tight')
    plt.close(fig)
    bio.seek(0)
    return bio.getvalue()


def generate_error_image(message: str, figsize=(8, 2), dpi=120) -> bytes:
    plt.close('all')
    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    fig.patch.set_facecolor('#ffffff')
    ax.axis('off')
    ax.text(0.5, 0.5, message, ha='center', va='center', fontsize=11, color='#AA0000', wrap=True)
    bio = BytesIO()
    fig.tight_layout()
    fig.savefig(bio, format='png')
    plt.close(fig)
    bio.seek(0)
    return bio.getvalue()

# ---------------------------------------------------------------------------
# Flask App
# ---------------------------------------------------------------------------
app = Flask(__name__)
_data_cache = None
_data_mtime = None


def get_data():
    global _data_cache, _data_mtime
    path = DEFAULT_EXCEL_PATH
    try:
        mtime = os.path.getmtime(path)
    except OSError:
        raise FileNotFoundError(f"Excel file not found: {path}")
    if _data_cache is None or _data_mtime != mtime:
        _data_cache = load_data(path)
        try:
            _data_mtime = os.path.getmtime(path)
        except OSError:
            _data_mtime = None
    return _data_cache.copy()

# ------------------ Existing index & chart routes (unchanged below this marker except for file path rewrite) ------------------
@app.route('/', methods=['GET'])
def index():
    try:
        df = get_data()
    except Exception as ex:
        return render_template('error.html', error=str(ex))
    priorities_all = sorted(df['Priority'].dropna().unique().tolist())
    sectors_all = sorted(df['Sector'].dropna().unique().tolist()) if 'Sector' in df.columns else []
    locations_all = sorted(df['Location'].dropna().unique().tolist()) if 'Location' in df.columns else []

    # Current selections from query
    sel_priorities = request.args.getlist('priority')
    sel_sectors = request.args.getlist('sector')
    sel_locations = request.args.getlist('location')
    start_date = request.args.get('start_date', '')
    end_date = request.args.get('end_date', '')
    search = request.args.get('search', '')
    y_axis = request.args.get('y_axis', 'Event Name')
    if y_axis not in GROUPABLE_DIMENSIONS:
        y_axis = 'Event Name'
    label_options = build_label_options(df)
    label_field = request.args.get('label_field', 'None')
    if label_field not in label_options:
        label_field = 'None'
    x_scale = request.args.get('x_scale', 'Auto')
    if x_scale not in X_SCALE_OPTIONS:
        x_scale = 'Auto'

    initial_load = (len(request.args) == 0)
    if initial_load:
        sel_priorities = priorities_all.copy()
        sel_sectors = sectors_all.copy()
        sel_locations = locations_all.copy()

    # Build a dataframe filtered by categorical/search filters ONLY (exclude date limits to define slider bounds)
    filtered_for_bounds = filter_dataframe(
        df,
        priorities=sel_priorities if sel_priorities else None,
        sectors=sel_sectors if sel_sectors else None,
        locations=sel_locations if sel_locations else None,
        start_date=None,
        end_date=None,
        search=search or None
    )
    if filtered_for_bounds.empty:
        data_min = df['Start Date'].min().normalize() if df['Start Date'].notna().any() else pd.Timestamp.today().normalize()
        data_max = df['End Date'].max().normalize() if df['End Date'].notna().any() else data_min
    else:
        data_min = filtered_for_bounds['Start Date'].min().normalize()
        data_max = filtered_for_bounds['End Date'].max().normalize()

    # Default start/end dates if missing
    if initial_load or not start_date:
        start_date = data_min.date().isoformat()
    if initial_load or not end_date:
        end_date = data_max.date().isoformat()

    total_days = max(1, (data_max - data_min).days)
    try:
        start_offset = (pd.to_datetime(start_date).normalize() - data_min).days
        end_offset = (pd.to_datetime(end_date).normalize() - data_min).days
    except Exception:
        start_offset, end_offset = 0, total_days
    start_offset = max(0, min(start_offset, total_days))
    end_offset = max(0, min(end_offset, total_days))
    if start_offset > end_offset:
        start_offset, end_offset = end_offset, start_offset

    return render_template(
        'index.html',
        priorities=priorities_all,
        sectors=sectors_all,
        locations=locations_all,
        sel_priorities=sel_priorities,
        sel_sectors=sel_sectors,
        sel_locations=sel_locations,
        start_date=start_date,
        end_date=end_date,
        search=search,
        y_axis=y_axis,
        y_axis_options=GROUPABLE_DIMENSIONS,
        label_field=label_field,
        label_options=label_options,
        x_scale=x_scale,
        x_scale_options=X_SCALE_OPTIONS,
        initial_load=initial_load,
        data_min=data_min.date().isoformat(),
        data_max=data_max.date().isoformat(),
        data_min_fmt=data_min.strftime('%d-%m-%Y'),
        data_max_fmt=data_max.strftime('%d-%m-%Y'),
        total_days=total_days,
        start_offset=start_offset,
        end_offset=end_offset
    )


@app.route('/chart.png')
def chart_png():
    try:
        df = get_data()
        sel_priorities = request.args.getlist('priority')
        sel_sectors = request.args.getlist('sector')
        sel_locations = request.args.getlist('location')
        start_date = request.args.get('start_date') or None
        end_date = request.args.get('end_date') or None
        search = request.args.get('search') or None
        y_axis = request.args.get('y_axis', 'Event Name')
        if y_axis not in GROUPABLE_DIMENSIONS:
            y_axis = 'Event Name'
        label_field = request.args.get('label_field', 'None')
        x_scale = request.args.get('x_scale', 'Auto')
        if x_scale not in X_SCALE_OPTIONS:
            x_scale = 'Auto'
        filtered = filter_dataframe(df,
                                    priorities=sel_priorities,
                                    sectors=sel_sectors,
                                    locations=sel_locations,
                                    start_date=start_date,
                                    end_date=end_date,
                                    search=search)
        aggregated = aggregate_by_dimension(filtered, y_axis)
        img_bytes = generate_gantt_image(aggregated, title=f"Project Timeline (by {y_axis})", label_field=label_field, y_axis=y_axis, x_scale=x_scale)
    except Exception as ex:
        img_bytes = generate_error_image(f"Error generating chart: {ex}")
    resp = make_response(send_file(BytesIO(img_bytes), mimetype='image/png'))
    resp.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    resp.headers['Pragma'] = 'no-cache'
    resp.headers['Expires'] = '0'
    return resp

# ---------------------------------------------------------------------------
# Data Management (CRUD)
# ---------------------------------------------------------------------------
@app.route('/data', methods=['GET', 'POST'])
def data_admin():
    df = get_data()
    message = ''
    if request.method == 'POST':
        action = request.form.get('action')
        try:
            if action == 'import':
                up = request.files.get('file')
                if not up or up.filename == '':
                    message = 'No file selected'
                else:
                    if not up.filename.lower().endswith(('.xlsx', '.xls')):
                        message = 'Unsupported file type'
                    else:
                        new_df = pd.read_excel(up)
                        new_df.columns = [c.strip() for c in new_df.columns]
                        # Ensure required columns present
                        validate_columns(new_df)
                        # Add missing optional columns
                        for c in OPTIONAL_COLUMNS:
                            if c not in new_df.columns:
                                new_df[c] = None
                        new_df = ensure_id_column(new_df)
                        new_df = parse_dates(new_df)
                        new_df = ensure_end_dates(new_df)
                        save_data(new_df)
                        return redirect(url_for('data_admin'))
            elif action == 'add':
                new_row = {}
                new_row['ID'] = int(df['ID'].max() + 1) if not df.empty else 1
                for col in REQUIRED_COLUMNS + OPTIONAL_COLUMNS:
                    val = request.form.get(col.replace(' ', '_').lower(), '').strip()
                    if col in DATE_COLUMNS and val:
                        try:
                            val = pd.to_datetime(val)
                        except Exception:
                            val = pd.NaT
                    elif val == '':
                        val = None
                    new_row[col] = val
                if 'Duration' in OPTIONAL_COLUMNS:
                    if new_row.get('Start Date') and new_row.get('End Date') and new_row.get('Duration') in (None, ''):
                        new_row['Duration'] = (new_row['End Date'] - new_row['Start Date']).days
                df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
                message = 'Row added'
            elif action == 'update':
                rid = request.form.get('id')
                if rid and rid.isdigit():
                    rid = int(rid)
                    if rid in df['ID'].values:
                        idx = df.index[df['ID'] == rid][0]
                        for col in REQUIRED_COLUMNS + OPTIONAL_COLUMNS:
                            form_key = col.replace(' ', '_').lower()
                            if form_key in request.form:
                                val = request.form.get(form_key, '').strip()
                                if col in DATE_COLUMNS and val:
                                    try:
                                        val = pd.to_datetime(val)
                                    except Exception:
                                        val = pd.NaT
                                elif val == '':
                                    val = None
                                df.at[idx, col] = val
                        if 'Duration' in df.columns and 'Start Date' in df.columns and 'End Date' in df.columns:
                            if pd.notna(df.at[idx, 'Start Date']) and pd.notna(df.at[idx, 'End Date']):
                                df.at[idx, 'Duration'] = (df.at[idx, 'End Date'] - df.at[idx, 'Start Date']).days
                        message = 'Row updated'
            elif action == 'delete':
                rid = request.form.get('id')
                if rid and rid.isdigit():
                    rid = int(rid)
                    df = df[df['ID'] != rid].copy()
                    message = 'Row deleted'
            if action in ('add','update','delete'):
                save_data(df)
                return redirect(url_for('data_admin'))
        except Exception as ex:
            message = f'Error: {ex}'
    display_df = df.copy()
    for c in DATE_COLUMNS:
        if c in display_df.columns:
            display_df[c] = display_df[c].apply(lambda x: x.strftime('%Y-%m-%d') if pd.notna(x) else '')
    return render_template('data.html', rows=display_df.to_dict(orient='records'), required=REQUIRED_COLUMNS, optional=OPTIONAL_COLUMNS, message=message)

@app.route('/data/download')
def data_download():
    if not os.path.exists(DEFAULT_EXCEL_PATH):
        return render_template('error.html', error='Data file not found'), 404
    return send_file(DEFAULT_EXCEL_PATH, as_attachment=True, download_name=DEFAULT_EXCEL_FILENAME, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.errorhandler(Exception)
def handle_exception(e):
    return render_template('error.html', error=str(e)), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=True)
