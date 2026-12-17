"""Cloud-ready industrial estate road network dashboard."""
from pathlib import Path
from io import BytesIO
from datetime import datetime, timezone
import json
import hashlib
import numpy as np
import pandas as pd
import requests
import streamlit as st
from streamlit.components.v1 import html
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
SERVER = 'https://router.project-osrm.org'
GREEN, YELLOW = 'C6EFCE', 'FFEB9C'
LIMITATION = 'Public OSRM returns road distances along recommended driving routes, not guaranteed shortest distances or live-traffic travel times.'
COLS = ['Location', 'Latitude', 'Longitude']


def read_locations(data):
    df = pd.read_excel(BytesIO(data))
    df.columns = df.columns.astype(str).str.strip()
    if not set(COLS).issubset(df.columns):
        raise ValueError('Excel must contain Location, Latitude, Longitude.')
    df = df.dropna(how='all').reset_index(drop=True)
    if df[COLS].isna().any().any():
        raise ValueError('Missing names or coordinates.')
    df['Location'] = df.Location.astype(str).str.strip()
    if df.Location.eq('').any() or df.Location.duplicated().any():
        raise ValueError('Location names must be nonempty and unique.')
    for c in COLS[1:]:
        df[c] = pd.to_numeric(df[c], errors='coerce')
    if not (df.Latitude.between(5.8, 10) & df.Longitude.between(79.4, 82)).all():
        raise ValueError('Invalid coordinates or coordinates outside Sri Lanka bounding box.')
    if not 2 <= len(df) <= 50:
        raise ValueError('Supply 2–50 locations (16 expected for this study).')
    return df


def api(service, coords, params, server):
    path = ';'.join(f'{lon:.7f},{lat:.7f}' for lat, lon in coords)
    response = requests.get(f'{server.rstrip("/")}/{service}/v1/driving/{path}',
                            params=params, timeout=(10, 90),
                            headers={'User-Agent': 'IndustrialEstateStudy/1.0'})
    try:
        result = response.json()
    except ValueError:
        response.raise_for_status()
        raise RuntimeError('OSRM returned a non-JSON response.')
    if not response.ok or result.get('code') != 'Ok':
        raise RuntimeError(f'OSRM: {response.status_code} {result.get("message", result.get("code", "Unknown error"))}')
    return result


def coords_of(df):
    return list(df[['Latitude', 'Longitude']].itertuples(index=False, name=None))


def snap_table(df, result):
    rows = []
    for kind in ('sources', 'destinations'):
        waypoints = result.get(kind, [])
        for i, name in enumerate(df.Location):
            w = waypoints[i] if i < len(waypoints) else {}
            lon, lat = w.get('location', [None, None])
            d = w.get('distance')
            rows.append({'Location': name, 'Role': kind, 'Original Latitude': df.Latitude.iloc[i],
                         'Original Longitude': df.Longitude.iloc[i], 'Snapped Latitude': lat,
                         'Snapped Longitude': lon, 'Snap Distance (m)': d, 'Road': w.get('name', ''),
                         'Status': 'Unknown' if d is None else ('Review required' if d > 500 else 'OK')})
    return pd.DataFrame(rows)


def calculate_matrix(df, server):
    result = api('table', coords_of(df), {'annotations': 'distance'}, server)
    values = np.array(result['distances'], dtype=float) / 1000
    if values.shape != (len(df), len(df)):
        raise ValueError('Unexpected matrix dimensions.')
    np.fill_diagonal(values, 0)
    matrix = pd.DataFrame(values, index=df.Location.tolist(), columns=df.Location.tolist())
    matrix.index.name = 'Origin / Destination'
    return matrix, snap_table(df, result), datetime.now(timezone.utc).isoformat(timespec='seconds')


def category(value, low, high):
    if pd.isna(value): return 'Unavailable'
    if value < low: return f'Below {low:g} km'
    if value <= high: return f'{low:g}–{high:g} km'
    return f'Above {high:g} km'


def proximity(matrix, low, high):
    rows = []
    for i, a in enumerate(matrix.index):
        for j in range(i+1, len(matrix)):
            b = matrix.index[j]
            ab, ba = matrix.iloc[i,j], matrix.iloc[j,i]
            maximum = max(ab, ba) if pd.notna(ab) and pd.notna(ba) else np.nan
            rows.append([a,b,ab,ba,maximum,category(maximum,low,high)])
    return pd.DataFrame(rows, columns=['Estate A','Estate B','A → B (km)','B → A (km)',
                                       'Maximum (km)','Category']).sort_values('Maximum (km)', na_position='last')


def directed(matrix, low, high):
    rows = [(a,b,matrix.iloc[i,j],category(matrix.iloc[i,j],low,high))
            for i,a in enumerate(matrix.index) for j,b in enumerate(matrix.columns) if i != j]
    return pd.DataFrame(rows, columns=['Origin','Destination','Distance (km)','Category']).sort_values('Distance (km)')


def matrix_style(matrix, low, high):
    def styles(data):
        out = pd.DataFrame('', index=data.index, columns=data.columns)
        for i in range(len(data)):
            for j in range(len(data)):
                v = data.iloc[i,j]
                if i != j and pd.notna(v):
                    c = GREEN if v < low else YELLOW if v <= high else None
                    if c: out.iloc[i,j] = f'background-color: #{c}; color: #18251f'
        return out
    return matrix.style.apply(styles, axis=None).format('{:.2f}', na_rep='N/A')


def export_excel(df, matrix, snaps, timestamp, server, low, high):
    pairs = proximity(matrix, low, high)
    directions = directed(matrix, low, high)
    meta = pd.DataFrame([
        ('Routing engine', server), ('Limitation', LIMITATION), ('Generated UTC', timestamp),
        ('Distance unit', 'Kilometres; distances exclude off-road snapping connectors'),
        ('Green', f'Below {low:g} km'), ('Yellow', f'{low:g} to {high:g} km inclusive'),
        ('Pair rule', 'Both directions must be available; maximum of A→B and B→A determines category'),
        ('Unreachable directional routes', int(matrix.isna().sum().sum())),
        ('Snapping warning', 'Above 500 m; this does not verify estate entrance accuracy')], columns=['Parameter','Description'])
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as writer:
        matrix.to_excel(writer, sheet_name='Distance Matrix', na_rep='N/A')
        df.to_excel(writer, sheet_name='Input Coordinates', index=False)
        snaps.to_excel(writer, sheet_name='Coordinate Validation', index=False)
        pairs.to_excel(writer, sheet_name='Proximity Pairs', index=False, na_rep='N/A')
        directions[directions['Distance (km)'] < low].to_excel(writer, sheet_name='Below Green Threshold', index=False)
        meta.to_excel(writer, sheet_name='Methodology', index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = 'A2'
            ws.sheet_view.showGridLines = False
            for cell in ws[1]:
                cell.fill = PatternFill('solid', fgColor='17365D')
                cell.font = Font(bold=True, color='FFFFFF')
                cell.alignment = Alignment(wrap_text=True, vertical='center')
            ws.row_dimensions[1].height = 32
            for col in ws.columns:
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(70, max(15, max(len(str(c.value or '')) for c in col)+2))
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if isinstance(cell.value, float): cell.number_format = '0.000000' if ('Latitude' in str(ws.cell(1,cell.column).value) or 'Longitude' in str(ws.cell(1,cell.column).value)) else '0.00'
        ws = writer.book['Distance Matrix']
        ws.freeze_panes = 'B2'
        ws.column_dimensions['A'].width = 28
        for i in range(len(matrix)):
            for j in range(len(matrix)):
                cell = ws.cell(i+2,j+2)
                cell.number_format = '0.00'
                cell.alignment = Alignment(horizontal='center')
                v = matrix.iloc[i,j]
                if i != j and pd.notna(v):
                    c = GREEN if v < low else YELLOW if v <= high else None
                    if c: cell.fill = PatternFill('solid', fgColor=c)
        r = len(matrix)+4
        ws.cell(r,1,'Distance legend (km)').font = Font(bold=True)
        ws.cell(r+1,1,f'Below {low:g}').fill = PatternFill('solid',fgColor=GREEN)
        ws.cell(r+2,1,f'{low:g}–{high:g}').fill = PatternFill('solid',fgColor=YELLOW)
        ws.cell(r+3,1,f'Above {high:g}: no fill')
        writer.book['Methodology'].column_dimensions['B'].width = 85
        for row in writer.book['Methodology'].iter_rows(min_row=2):
            row[1].alignment = Alignment(wrap_text=True,vertical='center')
            writer.book['Methodology'].row_dimensions[row[0].row].height = 32
    return buf.getvalue()


def make_map(df, route_result=None, selected=0, origin=None, destination=None):
    # Serialize data safely into the embedded Leaflet page.
    payload = {'points': df[COLS].to_dict('records'), 'routes': [], 'selected': selected,
               'origin': origin, 'destination': destination, 'waypoints': []}
    if route_result:
        payload['routes'] = route_result['routes']
        payload['waypoints'] = route_result.get('waypoints', [])
    data = json.dumps(payload, ensure_ascii=True).replace('<', r'\u003c')
    return r"""<!doctype html><html><head><meta charset="utf-8">
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css">
<style>html,body,#map{height:100%;margin:0} #notice{position:absolute;z-index:1000;top:10px;left:50px;background:white;padding:6px;font:12px sans-serif}</style>
</head><body><div id="map"></div><div id="notice">Loading map...</div>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<script>const data = """ + data + r""";
if(typeof L === 'undefined') {document.getElementById('notice').textContent='Leaflet could not load. Check internet access.';}
else {
const m=L.map('map').setView([7.8,80.7],7);
const tiles=L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:19,attribution:'&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors'}).addTo(m);
L.control.scale().addTo(m);
const bounds=[];
function label(s){const e=document.createElement('span'); e.textContent=s; return e;}
for(const p of data.points){const ll=[p.Latitude,p.Longitude]; L.circleMarker(ll,{radius:5,color:'#17365D',fillOpacity:.85}).bindTooltip(label(p.Location)).addTo(m); if(!data.routes.length) bounds.push(ll);}
if(data.routes.length){
 const order=data.routes.map((_,i)=>i).filter(i=>i!==data.selected).concat(data.selected);
 for(const i of order){const r=data.routes[i];const line=L.geoJSON(r.geometry,{style:{color:i===data.selected?'#1565c0':'#888888',weight:i===data.selected?6:4,opacity:i===data.selected ? .95 : .55}}).addTo(m);line.bindTooltip(label('Route '+(i+1)+': '+(r.distance/1000).toFixed(2)+' km'));if(i===data.selected)bounds.push(...(line.getBounds().isValid()?[line.getBounds().getSouthWest(),line.getBounds().getNorthEast()]:[]));}
 [data.origin,data.destination].forEach((name,i)=>{const p=data.points.find(x=>x.Location===name);const original=[p.Latitude,p.Longitude];const w=data.waypoints[i];const ll=w?[w.location[1],w.location[0]]:original;const color=i===0?'#15803d':'#dc2626';L.circleMarker(ll,{radius:9,color:color,fillColor:color,fillOpacity:1}).bindTooltip(label((i===0?'Origin: ':'Destination: ')+name),{permanent:true}).addTo(m);L.polyline([original,ll],{color:color,dashArray:'5,5'}).bindTooltip('Snap connector; excluded from route distance').addTo(m);bounds.push(original,ll);});
}
if(bounds.length)m.fitBounds(bounds,{padding:[25,25],maxZoom:16});
document.getElementById('notice').style.display='none';
tiles.on('tileerror',()=>{const n=document.getElementById('notice');n.textContent='Some map tiles unavailable; route geometry may still be visible.';n.style.display='block';});
}
</script></body></html>"""


def show_map(m):
    html(m, height=550, scrolling=False)


def main():
    st.set_page_config(page_title='Industrial Estate Road Network', layout='wide')
    st.title('Industrial estate | Road network analysis')
    st.caption('Sri Lanka · OSRM / OpenStreetMap · distances in kilometres')
    st.info(LIMITATION)
    with st.sidebar:
        st.header('Data and settings')
        uploaded = st.file_uploader('Upload Locations.xlsx (optional)', type=['xlsx'])
        server = SERVER
        low = st.number_input('Green: below (km)', min_value=0.1, value=20.0, step=1.0)
        high = st.number_input('Yellow: up to (km)', min_value=0.1, value=40.0, step=1.0)
        st.caption('No fill above yellow threshold. No colour on diagonal or missing routes.')
    if high < low:
        st.error('Yellow threshold must be at least the green threshold.'); return
    try:
        data = uploaded.getvalue() if uploaded is not None else (BASE/'Locations.xlsx').read_bytes()
        df = read_locations(data)
    except Exception as exc:
        st.error(f'Cannot load input: {exc}'); return
    key = hashlib.sha256(data).hexdigest() + server
    if st.session_state.get('dataset_key') != key:
        for name in ('matrix_bundle','route_bundle','origin','destination','route_choice'):
            st.session_state.pop(name,None)
        st.session_state['dataset_key'] = key
    if len(df) != 16: st.warning(f'{len(df)} locations loaded; original study expects 16.')
    if 'Coordinate Status' in df.columns:
        st.caption('Input includes coordinate verification notes. Review provisional pins before final analysis.')
    a,b,c = st.columns(3)
    a.metric('Locations',len(df)); b.metric('Directional pairs',len(df)*(len(df)-1)); c.metric('Thresholds',f'{low:g} / {high:g} km')
    tab1,tab2,tab3,tab4 = st.tabs(['Overview','Distance matrix','Route explorer','Proximity analysis'])
    with tab1:
        show_map(make_map(df))
        st.dataframe(df, hide_index=True, use_container_width=True)
    with tab2:
        if st.button('Calculate / refresh distance matrix', type='primary'):
            try:
                with st.spinner('Requesting OSRM distance table…'):
                    st.session_state['matrix_bundle'] = calculate_matrix(df,server)
            except Exception as exc: st.error(f'Calculation failed: {exc}. A previous successful matrix, if any, is retained.')
        if 'matrix_bundle' in st.session_state:
            matrix,snaps,timestamp = st.session_state['matrix_bundle']
            st.caption(f'Calculated (UTC): {timestamp} | Rows are origins; columns are destinations.')
            st.dataframe(matrix_style(matrix,low,high),use_container_width=True,height=630)
            st.download_button('Download formatted Excel workbook', export_excel(df,matrix,snaps,timestamp,server,low,high),
                               'Road_Distance_Matrix.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            with st.expander('Coordinate snapping validation'):
                st.dataframe(snaps,hide_index=True,use_container_width=True)
        else: st.info('Click Calculate to retrieve all distances in one OSRM request.')
    with tab3:
        names = df.Location.tolist()
        x,y = st.columns(2)
        origin = x.selectbox('Origin',names,key='origin')
        destination = y.selectbox('Destination',names,index=1,key='destination')
        selected_pair = (origin,destination)
        if st.button('Calculate / refresh route',type='primary',disabled=origin==destination):
            try:
                lookup = df.set_index('Location')
                coords = [(lookup.loc[name,'Latitude'],lookup.loc[name,'Longitude']) for name in selected_pair]
                with st.spinner('Retrieving road geometry…'):
                    result = api('route',coords,{'overview':'full','geometries':'geojson','steps':'true','alternatives':'true'},server)
                    if not result.get('routes'): raise RuntimeError('No route found.')
                    st.session_state['route_bundle'] = (selected_pair,result,datetime.now(timezone.utc).isoformat(timespec='seconds'))
                    st.session_state.pop('route_choice',None)
            except Exception as exc: st.error(f'Route request failed: {exc}. A previous successful route, if any, is retained.')
        bundle = st.session_state.get('route_bundle')
        if origin == destination: st.warning('Choose two different estates.')
        elif bundle and bundle[0] == selected_pair:
            _,result,when = bundle
            routes = result['routes']
            labels = [f'{"Recommended" if i==0 else "Alternative "+str(i)} — {r["distance"]/1000:.2f} km' for i,r in enumerate(routes)]
            idx = st.selectbox('Available routes',range(len(routes)),format_func=lambda i:labels[i],key='route_choice')
            route = routes[idx]
            p,q = st.columns(2)
            p.metric('Road distance',f'{route["distance"]/1000:.2f} km')
            minutes = round(route['duration']/60)
            q.metric('Estimated driving time',f'{int(minutes//60)} h {int(round(minutes)%60):02d} min' if minutes>=60 else f'{minutes:.0f} min')
            st.caption(f'Retrieved (UTC): {when}. No live traffic. Alternatives are not exhaustive.')
            show_map(make_map(df,result,idx,origin,destination))
            st.dataframe(pd.DataFrame([{'Route': labels[i], 'Distance (km)': r['distance']/1000, 'Estimated minutes': round(r['duration']/60)} for i,r in enumerate(routes)]), hide_index=True)
            st.caption(f'Shortest among returned routes: {min(r["distance"] for r in routes)/1000:.2f} km; not guaranteed globally shortest.')
            step_rows = []
            for leg in route.get('legs',[]):
                for step in leg.get('steps',[]):
                    man = step.get('maneuver',{})
                    step_rows.append({'Road':step.get('name') or '(Unnamed road)','Maneuver':(' '.join(filter(None,[man.get('type'),man.get('modifier')]))),'Distance (km)':step.get('distance',0)/1000})
            with st.expander('Route steps'):
                st.dataframe(pd.DataFrame(step_rows),hide_index=True,use_container_width=True)
            feature = {'type':'Feature','geometry':route['geometry'],'properties':{'origin':origin,'destination':destination,'distance_km':route['distance']/1000,'retrieved_utc':when}}
            st.download_button('Download selected route GeoJSON',json.dumps(feature),'Selected_Route.geojson','application/geo+json')
        else: st.info('Select an origin and destination, then calculate the route.')
    with tab4:
        if 'matrix_bundle' not in st.session_state: st.info('Calculate the distance matrix first.')
        else:
            matrix = st.session_state['matrix_bundle'][0]
            pairs = proximity(matrix,low,high)
            ds = directed(matrix,low,high)
            a,b,c = st.columns(3)
            a.metric('Pairs below green threshold',int((pairs['Maximum (km)']<low).sum()))
            b.metric('Pairs in yellow range',int(pairs['Maximum (km)'].between(low,high).sum()))
            c.metric('Pairs with unavailable direction',int(pairs['Maximum (km)'].isna().sum()))
            st.caption('Unique estate pairs: classified using the larger of the two directional distances.')
            only_near = st.checkbox('Show only pairs within yellow threshold',value=True)
            show = pairs[pairs['Maximum (km)']<=high] if only_near else pairs
            st.dataframe(show.style.format(precision=2,na_rep='N/A'),hide_index=True,use_container_width=True)
            st.subheader('Nearest estate by road')
            nearest = []
            for name in matrix.index:
                distances = matrix.loc[name].drop(name).dropna()
                if not distances.empty:
                    nearest.append({'Estate': name, 'Nearest estate': distances.idxmin(), 'Distance (km)': distances.min()})
            st.dataframe(pd.DataFrame(nearest), hide_index=True)
            st.bar_chart(ds['Category'].value_counts())
            with st.expander('Directional routes below green threshold'):
                st.dataframe(ds[ds['Distance (km)']<low],hide_index=True,use_container_width=True)

if __name__ == '__main__':
    main()
