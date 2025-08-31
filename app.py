import os
from flask import Flask, render_template, request, send_file, abort
from datetime import datetime
import pandas as pd
from Gantt_Chart import (
    load_data,
    filter_dataframe,
    generate_gantt_image,
    aggregate_by_dimension,
    GROUPABLE_DIMENSIONS,
    DEFAULT_EXCEL_PATH
)
from io import BytesIO

app = Flask(__name__)

# Preload data (reload on demand if file timestamp changes)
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
        _data_mtime = mtime
    return _data_cache.copy()


@app.route('/', methods=['GET'])
def index():
    df = get_data()
    priorities = sorted(df['Priority'].dropna().unique().tolist())
    sectors = sorted(df['Sector'].dropna().unique().tolist()) if 'Sector' in df.columns else []
    locations = sorted(df['Location'].dropna().unique().tolist()) if 'Location' in df.columns else []

    # Preserve selections
    sel_priorities = request.args.getlist('priority')
    sel_sectors = request.args.getlist('sector')
    sel_locations = request.args.getlist('location')
    start_date = request.args.get('start_date', '')
    end_date = request.args.get('end_date', '')
    search = request.args.get('search', '')
    y_axis = request.args.get('y_axis', 'Event Name')
    if y_axis not in GROUPABLE_DIMENSIONS:
        y_axis = 'Event Name'

    return render_template(
        'index.html',
        priorities=priorities,
        sectors=sectors,
        locations=locations,
        sel_priorities=sel_priorities,
        sel_sectors=sel_sectors,
        sel_locations=sel_locations,
        start_date=start_date,
        end_date=end_date,
        search=search,
        y_axis=y_axis,
        y_axis_options=GROUPABLE_DIMENSIONS
    )


@app.route('/chart.png')
def chart_png():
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

    filtered = filter_dataframe(df,
                                priorities=sel_priorities,
                                sectors=sel_sectors,
                                locations=sel_locations,
                                start_date=start_date,
                                end_date=end_date,
                                search=search)
    aggregated = aggregate_by_dimension(filtered, y_axis)
    title = f"Project Timeline (by {y_axis})"
    img_bytes = generate_gantt_image(aggregated, title=title)
    return send_file(BytesIO(img_bytes), mimetype='image/png')


@app.errorhandler(Exception)
def handle_exception(e):
    return render_template('error.html', error=str(e)), 500


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=True)
