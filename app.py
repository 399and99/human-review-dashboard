import os, json, re, shutil, zipfile
from datetime import datetime, date
from flask import Flask, render_template, request, jsonify, session
import pandas as pd
import numpy as np

app = Flask(__name__)
app.secret_key = os.urandom(24)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
os.makedirs(DATA_DIR, exist_ok=True)

MASTER_FILE = os.path.join(DATA_DIR, 'master.xlsx')
LOOKUP_FILE = os.path.join(DATA_DIR, 'lookup.json')
WEEK_RANGES = {
    17: ('2026-04-24', '2026-04-30'),
    18: ('2026-05-01', '2026-05-07'),
    19: ('2026-05-08', '2026-05-14'),
    20: ('2026-05-15', '2026-05-21'),
}

def strip_pivot_cache(filepath):
    """Strip pivot cache from xlsx so openpyxl can open it"""
    temp = filepath + '.tmp'
    shutil.copy2(filepath, temp)
    with zipfile.ZipFile(temp, 'r') as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    remove = [f for f in files if f.startswith('xl/pivotCache/') or f.startswith('xl/pivotTables/')]
    # Fix content types
    ct = files['[Content_Types].xml'].decode('utf-8')
    ct = re.sub(r'<Override PartName="/xl/pivotCache/[^"]*" ContentType="[^"]*"/>\s*', '', ct)
    ct = re.sub(r'<Override PartName="/xl/pivotTables/[^"]*" ContentType="[^"]*"/>\s*', '', ct)
    files['[Content_Types].xml'] = ct.encode('utf-8')
    # Fix workbook.xml
    wb = files['xl/workbook.xml'].decode('utf-8')
    wb = re.sub(r'<pivotCache[^>]*/>\s*', '', wb)
    files['xl/workbook.xml'] = wb.encode('utf-8')
    # Fix rels
    for f in list(files.keys()):
        if f.endswith('.xml.rels'):
            c = files[f].decode('utf-8')
            if 'pivotCache' in c or 'pivotTable' in c:
                c = re.sub(r'<Relationship[^>]*pivotCache[^>]*/>\s*', '', c)
                c = re.sub(r'<Relationship[^>]*pivotTable[^>]*/>\s*', '', c)
                files[f] = c.encode('utf-8')
    for f in remove: del files[f]
    with zipfile.ZipFile(filepath, 'w', zipfile.ZIP_DEFLATED) as zout:
        for n, c in files.items(): zout.writestr(n, c)
    os.remove(temp)

OVERRIDES_FILE = os.path.join(DATA_DIR, 'custom_overrides.json')

def load_lookup():
    """Load lookup from 注 sheet, then apply custom overrides"""
    base = {}
    if os.path.exists(MASTER_FILE):
        try:
            ref = pd.read_excel(MASTER_FILE, sheet_name='注')
            for _, r in ref.iterrows():
                s = r.iloc[0]
                if pd.notna(s): base[str(s).strip()] = {
                    '类型': str(r.iloc[5]).strip() if pd.notna(r.iloc[5]) else '',
                    '是否实时': str(r.iloc[4]).strip() if pd.notna(r.iloc[4]) else '',
                    '场景分类': str(r.iloc[1]).strip() if pd.notna(r.iloc[1]) else '',
                    '团队': str(r.iloc[2]).strip() if pd.notna(r.iloc[2]) else '',
                    '时效要求': str(r.iloc[3]).strip() if pd.notna(r.iloc[3]) else '',
                }
        except:
            pass
    # Apply custom overrides
    if os.path.exists(OVERRIDES_FILE):
        try:
            with open(OVERRIDES_FILE, 'r', encoding='utf-8') as f:
                overrides = json.load(f)
                for scene, vals in overrides.items():
                    if vals.get('_delete', False):
                        base.pop(scene, None)
                    else:
                        if scene not in base:
                            base[scene] = {}
                        base[scene].update({k: v for k, v in vals.items() if k != '_delete'})
        except:
            pass
    return base

def load_master_data():
    """Load master data from 新数据源 sheet"""
    if not os.path.exists(MASTER_FILE):
        return pd.DataFrame()
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name='新数据源')
        return df
    except:
        return pd.DataFrame()

def append_push_data(push_file):
    """Append push data to master xlsx"""
    from openpyxl import load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side
    
    push = pd.read_excel(push_file, sheet_name='人审时效推送')
    lk = load_lookup()
    
    # Strip pivot cache and load
    strip_pivot_cache(MASTER_FILE)
    wb = load_workbook(MASTER_FILE)
    ws = wb['新数据源']
    
    # Find last row
    df = pd.read_excel(MASTER_FILE, sheet_name='新数据源')
    last_idx = df['日期'].last_valid_index()
    excel_last_row = last_idx + 2
    new_start = excel_last_row + 1
    
    ref_font = Font(name='宋体', size=10)
    align_center = Alignment(horizontal='center', vertical='center')
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))
    
    # Determine date from push filename or use today
    fname = os.path.basename(push_file).replace('（', '(').replace('）', ')')
    import re as re2
    m = re2.search(r'(\d{2})-(\d{2})', fname)
    if m:
        month, day = int(m.group(1)), int(m.group(2))
        date_val = datetime(2026, month, day)
    else:
        date_val = datetime.now()
    
    # Column mapping
    MAP = [(9,'gr',0),(10,'val',1),(11,'pct',2),(12,'val',3),(13,'pct',4),
           (14,'val',5),(15,'pct',6),(16,'val',7),(17,'pct',8),(18,'val',9),(19,'pct',10)]
    FMTS = [(2,'=\"26W\"&WEEKNUM(A{r},15)-1'),(3,'=MONTH(A{r})'),
            (4,'=VLOOKUP(I{r},\'注\'!A:F,6,0)'),(5,'=VLOOKUP(I{r},\'注\'!A:E,5,0)'),
            (6,'=VLOOKUP(I{r},\'注\'!A:E,4,0)'),(7,'=VLOOKUP(I{r},\'注\'!A:E,3,0)'),
            (8,'=VLOOKUP(I{r},\'注\'!A:E,2,0)')]
    
    def pv(vt, raw):
        if pd.isna(raw): return None
        s = str(raw).strip()
        if vt == 'gr': return s
        elif vt == 'val':
            try: return int(float(s))
            except:
                try: return float(s)
                except: return s or None
        elif vt == 'pct':
            if '%' in s:
                try: return round(float(s.replace('%',''))/100, 4)
                except: return s
            else:
                try: return float(s)
                except: return s or None
    
    for i, (_, row) in enumerate(push.iterrows()):
        r = new_start + i
        cell = ws.cell(r, 1, date_val)
        cell.font = ref_font; cell.alignment = align_center; cell.border = thin_border
        cell.number_format = 'YYYY-MM-DD HH:MM:SS'
        for c,f in FMTS:
            cell = ws.cell(r, c, f.format(r=r))
            cell.font = ref_font; cell.alignment = align_center; cell.border = thin_border
        for tc,vt,sc in MAP:
            val = pv(vt, row.iloc[sc])
            cell = ws.cell(r, tc, val)
            cell.font = ref_font; cell.alignment = align_center; cell.border = thin_border
    
    wb.save(MASTER_FILE)
    return len(push)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/init', methods=['POST'])
def api_init():
    """Upload the master xlsx file (or re-initialize)"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file'}), 400
    f = request.files['file']
    f.save(MASTER_FILE)
    # Try to strip pivot cache
    try: strip_pivot_cache(MASTER_FILE)
    except: pass
    return jsonify({'ok': True, 'msg': '基础数据已加载'})

@app.route('/api/upload', methods=['POST'])
def api_upload():
    """Upload a daily push file and append to master"""
    if not os.path.exists(MASTER_FILE):
        return jsonify({'error': '请先上传基础数据文件（2026场景人效数据）'}), 400
    if 'file' not in request.files:
        return jsonify({'error': 'No file'}), 400
    f = request.files['file']
    tmp = os.path.join(DATA_DIR, 'upload_tmp.xlsx')
    f.save(tmp)
    try:
        n = append_push_data(tmp)
        os.remove(tmp)
        return jsonify({'ok': True, 'msg': f'已追加 {n} 条数据'})
    except Exception as e:
        os.remove(tmp)
        return jsonify({'error': str(e)}), 500

@app.route('/api/master')
def api_master():
    """Get master data as JSON"""
    df = load_master_data()
    if df.empty:
        return jsonify({'rows': [], 'total': 0})
    lk = load_lookup()
    # Map VLOOKUP fields from 注 sheet
    df['类型'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('类型', '') if pd.notna(x) else '')
    df['场景处置分类'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('是否实时', '') if pd.notna(x) else '')
    df['时效要求'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('时效要求', '') if pd.notna(x) else '')
    df['团队'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('团队', '') if pd.notna(x) else '')
    df['场景分类'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('场景分类', '') if pd.notna(x) else '')
    # Convert date to string
    if '日期' in df.columns:
        df['日期'] = df['日期'].apply(lambda x: str(x)[:10] if pd.notna(x) else '')
    return jsonify({
        'rows': df.fillna('').to_dict('records'),
        'total': len(df),
        'columns': list(df.columns)
    })

@app.route('/api/analysis')
def api_analysis():
    """Get weekly real-time avg by type"""
    df = load_master_data()
    if df.empty:
        return jsonify({'error': 'No data'})
    lk = load_lookup()
    df['是否实时'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('是否实时', '') if pd.notna(x) else '')
    df['类型'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('类型', '') if pd.notna(x) else '')
    df['d'] = pd.to_datetime(df['日期'])
    
    # Get analysis by week or month
    mode = request.args.get('mode', 'week')
    result = {}
    
    if mode == 'week':
        for wn, (s, e) in WEEK_RANGES.items():
            wk = df[(df['d'] >= s) & (df['d'] <= e) & (df['是否实时'] == '实时')]
            if len(wk) == 0: continue
            g = wk.groupby('类型')['获取到审出平均时间'].mean().round(2).to_dict()
            total_avg = round(wk['获取到审出平均时间'].mean(), 2)
            # Previous week data for comparison
            prev = {}
            prev_total = None
            prev_wn = wn - 1
            if prev_wn in WEEK_RANGES:
                ps, pe = WEEK_RANGES[prev_wn]
                pwk = df[(df['d'] >= ps) & (df['d'] <= pe) & (df['是否实时'] == '实时')]
                if len(pwk) > 0:
                    prev = pwk.groupby('类型')['获取到审出平均时间'].mean().round(2).to_dict()
                    prev_total = round(pwk['获取到审出平均时间'].mean(), 2)
            result[f'W{wn}'] = {
                'range': f'{s}~{e}', 'rows': len(wk), 'data': g, 'total': total_avg,
                'prev': prev, 'prev_total': prev_total
            }
    elif mode == 'month':
        # Monthly (May so far)
        may = df[(df['d'] >= '2026-05-01') & (df['d'] <= '2026-05-31') & (df['是否实时'] == '实时')]
        if len(may) > 0:
            g_m = may.groupby('类型')['获取到审出平均时间'].mean().round(2).to_dict()
            result['5月'] = {'range': '2026-05-01~至今', 'rows': len(may), 'data': g_m}
    
    return jsonify(result)

@app.route('/api/conclusion')
def api_conclusion():
    """Generate analysis conclusion with insights"""
    df = load_master_data()
    if df.empty:
        return jsonify({'text': '暂无数据'})
    lk = load_lookup()
    df['是否实时'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('是否实时', '') if pd.notna(x) else '')
    df['类型'] = df['审核场景'].map(lambda x: lk.get(str(x).strip(), {}).get('类型', '') if pd.notna(x) else '')
    df['d'] = pd.to_datetime(df['日期'])
    
    mode = request.args.get('mode', 'week')
    wk_selected = request.args.get('week', '')
    types_order = ['音频','视频','图文','融媒体','图像','文字']
    lines = []
    
    def get_weekly_data(wn):
        if wn in WEEK_RANGES:
            s, e = WEEK_RANGES[wn]
            wk = df[(df['d'] >= s) & (df['d'] <= e) & (df['是否实时'] == '实时')]
            if len(wk) > 0:
                g = wk.groupby('类型')['获取到审出平均时间'].mean().round(2)
                raw = wk[['日期','审核场景','类型','获取到审出平均时间']].copy()
                raw['日期短'] = raw['日期'].apply(lambda x: str(x)[:10] if pd.notna(x) else '')
                return g, raw, len(wk), s, e
        return None, None, 0, '', ''
    
    if mode == 'week' and wk_selected.startswith('W'):
        wn = int(wk_selected.replace('W', ''))
        g, raw, cnt, s, e = get_weekly_data(wn)
        if g is None or cnt == 0:
            return jsonify({'text': '该周暂无数据'})
        
        lines.append(f'【{wk_selected}（{s}~{e}）实时场景分析】')
        lines.append(f'共 {cnt} 条记录，覆盖 {len(g)} 个类型')
        lines.append('')
        
        # Tier analysis
        tiers = {'快（<10s）': [], '中（10~20s）': [], '慢（>20s）': []}
        for t in types_order:
            if t in g.index:
                v = g[t]
                if v < 10: tiers['快（<10s）'].append(f'{t}({v}s)')
                elif v <= 20: tiers['中（10~20s）'].append(f'{t}({v}s)')
                else: tiers['慢（>20s）'].append(f'{t}({v}s)')
        for tier, items in tiers.items():
            if items: lines.append(f'· {tier}：{"、".join(items)}')
        lines.append('')
        
        # Highest & lowest with commentary
        max_t, max_v = g.idxmax(), g.max()
        min_t, min_v = g.idxmin(), g.min()
        gap = round(max_v / min_v, 1) if min_v > 0 else 0
        lines.append(f'· 耗时最高：{max_t}（{max_v}s），是最低类型{min_t}（{min_v}s）的 {gap} 倍')
        
        # Check for anomalies (values > 100s)
        if raw is not None:
            anomalies = raw[raw['获取到审出平均时间'] > 100]
            if len(anomalies) > 0:
                lines.append(f'· ⚠️ 发现 {len(anomalies)} 条异常偏高记录（>100s）：')
                for _, a in anomalies.iterrows():
                    lines.append(f'  - {a["审核场景"]}（{a["类型"]}）：{a["获取到审出平均时间"]}s（{a["日期短"]}）')
                lines.append('')
        
        # Week-over-week comparison
        prev_wn = wn - 1
        pg, praw, pcnt, ps, pe = get_weekly_data(prev_wn)
        if pg is not None and pcnt > 0:
            changes = {}
            for t in types_order:
                if t in g.index and t in pg.index:
                    diff = round(g[t] - pg[t], 2)
                    pct = round((g[t] - pg[t]) / pg[t] * 100, 1) if pg[t] > 0 else 0
                    changes[t] = (diff, pct)
            
            if changes:
                lines.append(f'· 环比W{prev_wn}（{ps}~{pe}）变化：')
                improved = [(t, d, p) for t, (d, p) in changes.items() if d < 0]
                worsened = [(t, d, p) for t, (d, p) in changes.items() if d > 0]
                if improved:
                    items = [f'{t}↓{abs(p)}%' for t, d, p in sorted(improved, key=lambda x: x[1])]
                    lines.append(f'  ✓ 改善：{"、".join(items)}')
                if worsened:
                    items = [f'{t}↑{p}%' for t, d, p in sorted(worsened, key=lambda x: -x[1])]
                    lines.append(f'  ⚠️ 上升：{"、".join(items)}')
                if not improved and not worsened:
                    lines.append(f'  - 各类型基本持平')
                lines.append('')
            
            # Overall trend
            all_pct = [p for _, p in changes.values()]
            avg_trend = round(sum(all_pct) / len(all_pct), 1) if all_pct else 0
            if avg_trend < -2:
                lines.append(f'📌 小结：本周整体效率改善 {abs(avg_trend)}%，{max_t}仍为最耗时类型，建议优先关注')
            elif avg_trend > 2:
                lines.append(f'📌 小结：本周整体效率下降 {avg_trend}%，需关注{worsened[0][0] if worsened else ""}等类型回升原因')
            else:
                lines.append(f'📌 小结：本周整体效率与上周基本持平（{avg_trend:+.1f}%）')
    
    elif mode == 'month':
        may = df[(df['d'] >= '2026-05-01') & (df['d'] <= '2026-05-31') & (df['是否实时'] == '实时')]
        if len(may) == 0:
            return jsonify({'text': '5月暂无数据'})
        
        g = may.groupby('类型')['获取到审出平均时间'].mean().round(2)
        d_max = may['d'].max()
        last_date = f'{d_max.month}月{d_max.day}日'
        lines.append(f'【5月实时场景分析（至{last_date}）】')
        lines.append(f'共 {len(may)} 条记录')
        lines.append('')
        
        # Type ranking
        lines.append('· 各类型排名（耗时从高到低）：')
        for i, (t, v) in enumerate(g.sort_values(ascending=False).items(), 1):
            lines.append(f'  {i}. {t}：{v}s')
        lines.append('')
        
        # Gap analysis
        max_t, max_v = g.idxmax(), g.max()
        min_t, min_v = g.idxmin(), g.min()
        gap = round(max_v / min_v, 1) if min_v > 0 else 0
        lines.append(f'· {max_t}耗时最高（{max_v}s），{min_t}最快（{min_v}s），差距 {gap} 倍')
        
        # Weekly trend within month
        weekly = {}
        for wn, (s, e) in WEEK_RANGES.items():
            wk = may[(may['d'] >= s) & (may['d'] <= e)]
            if len(wk) > 0:
                weekly[f'W{wn}'] = wk.groupby('类型')['获取到审出平均时间'].mean().round(2)
        
        if len(weekly) >= 2:
            lines.append('')
            lines.append('· 周度趋势：')
            wk_names = sorted(weekly.keys())
            for t in types_order:
                vals = []
                for wn in wk_names:
                    if t in weekly[wn]:
                        vals.append(weekly[wn][t])
                if len(vals) >= 2:
                    trend = '↓' if vals[-1] < vals[0] else ('↑' if vals[-1] > vals[0] else '→')
                    chg = round(vals[-1] - vals[0], 2)
                    lines.append(f'  {t}：{" → ".join([f"{wk_names[i]}{v}s" for i,v in enumerate(vals)])}（{trend}{abs(chg)}s）')
        
        # Daily anomaly scan
        anomalies = may[may['获取到审出平均时间'] > 200]
        if len(anomalies) > 0:
            lines.append('')
            lines.append(f'⚠️ 异常记录（>200s）共 {len(anomalies)} 条：')
            for _, a in anomalies.iterrows():
                lines.append(f'  · {a["审核场景"]}（{a["类型"]}）：{a["获取到审出平均时间"]}s（{str(a["日期"])[:10]}）')
        
        # Final summary
        lines.append('')
        improving = []
        worsening = []
        for t in types_order:
            if t in g.index:
                if len(weekly) >= 2:
                    first_wk = list(weekly.values())[0]
                    last_wk = list(weekly.values())[-1]
                    if t in first_wk and t in last_wk:
                        if last_wk[t] < first_wk[t]: improving.append(t)
                        elif last_wk[t] > first_wk[t]: worsening.append(t)
        summary_parts = []
        if improving: summary_parts.append(f'改善类型：{"、".join(improving)}')
        if worsening: summary_parts.append(f'需关注：{"、".join(worsening)}')
        if summary_parts:
            lines.append(f'📌 小结：{"；".join(summary_parts)}')
    
    return jsonify({'text': '\n'.join(lines) if lines else '暂无分析数据'})

@app.route('/api/lookup')
def api_lookup():
    """Get all lookup entries"""
    lk = load_lookup()
    entries = [{'场景': k, **v} for k, v in lk.items()]
    return jsonify({'entries': entries, 'total': len(entries)})

@app.route('/api/lookup/update', methods=['POST'])
def api_lookup_update():
    """Add or update a lookup entry"""
    data = request.json
    scene = data.get('场景', '').strip()
    if not scene:
        return jsonify({'error': '场景名称不能为空'}), 400
    
    overrides = {}
    if os.path.exists(OVERRIDES_FILE):
        with open(OVERRIDES_FILE, 'r', encoding='utf-8') as f:
            overrides = json.load(f)
    
    if scene not in overrides:
        overrides[scene] = {}
    
    for key in ['类型', '是否实时', '场景分类', '团队', '时效要求']:
        if key in data:
            overrides[scene][key] = data[key]
    
    with open(OVERRIDES_FILE, 'w', encoding='utf-8') as f:
        json.dump(overrides, f, ensure_ascii=False, indent=2)
    
    return jsonify({'ok': True, 'msg': f'已更新「{scene}」'})

@app.route('/api/lookup/delete', methods=['POST'])
def api_lookup_delete():
    """Delete a lookup entry"""
    data = request.json
    scene = data.get('场景', '').strip()
    if not scene:
        return jsonify({'error': '场景名称不能为空'}), 400
    
    overrides = {}
    if os.path.exists(OVERRIDES_FILE):
        with open(OVERRIDES_FILE, 'r', encoding='utf-8') as f:
            overrides = json.load(f)
    
    overrides[scene] = {'_delete': True}
    
    with open(OVERRIDES_FILE, 'w', encoding='utf-8') as f:
        json.dump(overrides, f, ensure_ascii=False, indent=2)
    
    return jsonify({'ok': True, 'msg': f'已删除「{scene}」'})

@app.route('/api/status')
def api_status():
    """Check if master file exists"""
    exists = os.path.exists(MASTER_FILE)
    info = {}
    if exists:
        df = load_master_data()
        info['rows'] = len(df)
        if not df.empty and '日期' in df.columns:
            info['date_range'] = f'{str(df["日期"].min())[:10]} ~ {str(df["日期"].max())[:10]}'
    return jsonify({'loaded': exists, 'info': info})

if __name__ == '__main__':
    # Copy the existing master file if available
    existing = r'C:\Users\hb01670\Downloads\2026场景人效数据 (2).xlsx'
    if not os.path.exists(MASTER_FILE) and os.path.exists(existing):
        try:
            shutil.copy2(existing, MASTER_FILE)
            print(f'Copied existing master file from Downloads')
        except:
            print('Could not copy existing file')
    app.run(debug=False, host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))
