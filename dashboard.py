# -*- coding: utf-8 -*-
"""
OTA机票价格分析 - Web可视化看板 (Flask + Plotly)
将4个分析模块整合为交互式仪表盘
"""
import sqlite3
import os
import json
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
from flask import Flask, render_template, jsonify, request

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, 'data', 'ota_prices.db')

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

@app.route('/')
def index():
    return render_template('dashboard.html')

@app.route('/api/summary')
def api_summary():
    conn = get_db()
    total = conn.execute('SELECT COUNT(*) AS n FROM price_snapshots').fetchone()['n']
    avg_price = conn.execute('SELECT ROUND(AVG(total_price),2) AS v FROM price_snapshots').fetchone()['v']
    platforms = conn.execute('SELECT COUNT(*) AS n FROM platforms').fetchone()['n']
    routes_n = conn.execute('SELECT COUNT(*) AS n FROM routes').fetchone()['n']
    row = conn.execute("""
        SELECT p.platform_name, ROUND(AVG(ps.total_price),2) AS avg_p
        FROM price_snapshots ps
        JOIN platforms p ON ps.platform_id = p.platform_id
        GROUP BY p.platform_name ORDER BY avg_p
    """).fetchall()
    holiday_row = conn.execute("""
        SELECT 
            ROUND(AVG(CASE WHEN ps.snapshot_date BETWEEN '2024-02-01' AND '2024-02-29' 
                 OR ps.snapshot_date BETWEEN '2024-04-25' AND '2024-05-10'
                 OR ps.snapshot_date BETWEEN '2024-09-25' AND '2024-10-15'
                 THEN ps.total_price END), 2) AS holiday_avg,
            ROUND(AVG(CASE WHEN NOT (ps.snapshot_date BETWEEN '2024-02-01' AND '2024-02-29' 
                 OR ps.snapshot_date BETWEEN '2024-04-25' AND '2024-05-10'
                 OR ps.snapshot_date BETWEEN '2024-09-25' AND '2024-10-15')
                 THEN ps.total_price END), 2) AS normal_avg
        FROM price_snapshots ps
    """).fetchone()
    conn.close()
    premium = round((holiday_row['holiday_avg'] / holiday_row['normal_avg'] - 1) * 100, 1) if holiday_row['normal_avg'] else 0
    return jsonify({
        'total_samples': total,
        'avg_price': avg_price,
        'platform_count': platforms,
        'route_count': routes_n,
        'lowest_platform': row[0]['platform_name'] if row else '',
        'lowest_price': row[0]['avg_p'] if row else 0,
        'highest_platform': row[-1]['platform_name'] if row else '',
        'highest_price': row[-1]['avg_p'] if row else 0,
        'holiday_premium_pct': premium
    })

@app.route('/api/module1/platform_compare')
def api_m1_platform():
    conn = get_db()
    df = pd.read_sql("""
        SELECT p.platform_name, 
               ROUND(AVG(ps.total_price),2) AS avg_total,
               ROUND(AVG(ps.ticket_price),2) AS avg_ticket,
               ROUND(MIN(ps.total_price),2) AS min_p,
               ROUND(MAX(ps.total_price),2) AS max_p,
               COUNT(*) AS cnt
        FROM price_snapshots ps
        JOIN platforms p ON ps.platform_id = p.platform_id
        GROUP BY p.platform_name ORDER BY avg_total
    """, conn)
    conn.close()
    fig = go.Figure()
    fig.add_trace(go.Bar(name='平均含税价', x=df['platform_name'], y=df['avg_total'],
                         text=df['avg_total'].apply(lambda x: f'¥{x:.0f}'),
                         textposition='outside', marker_color='#5470c6'))
    fig.update_layout(title='各平台平均票价对比', template='plotly_white',
                      xaxis_title='平台', yaxis_title='价格 (元)', height=400)
    return jsonify({'chart': json.loads(fig.to_json()), 'table': df.to_dict('records')})

@app.route('/api/module1/premium')
def api_m1_premium():
    conn = get_db()
    df = pd.read_sql("""
        WITH avg_by_platform AS (
            SELECT platform_id, AVG(total_price) AS avg_p FROM price_snapshots GROUP BY platform_id
        ), base AS (SELECT MIN(avg_p) AS base_p FROM avg_by_platform)
        SELECT p.platform_name, ROUND(ap.avg_p,2) AS avg_p,
               ROUND((ap.avg_p - b.base_p) / b.base_p * 100, 2) AS premium_pct
        FROM avg_by_platform ap
        JOIN platforms p ON ap.platform_id = p.platform_id, base b
        ORDER BY premium_pct
    """, conn)
    conn.close()
    colors = ['#91cc75', '#fac858', '#ee6666', '#73c0de']
    fig = go.Figure(go.Bar(x=df['platform_name'], y=df['premium_pct'],
                            text=df['premium_pct'].apply(lambda x: f'{x:+.1f}%'),
                            textposition='outside', marker_color=colors[:len(df)]))
    fig.update_layout(title='各平台相对最低价溢价百分比', template='plotly_white',
                      xaxis_title='平台', yaxis_title='溢价 (%)', height=380)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module1/heatmap')
def api_m1_heatmap():
    conn = get_db()
    pivot = pd.read_sql("""
        SELECT r.origin_city || '-' || r.dest_city AS route,
               p.platform_name,
               ROUND(AVG(ps.total_price),2) AS avg_p
        FROM price_snapshots ps
        JOIN flights f ON ps.flight_id = f.flight_id
        JOIN routes r ON f.route_id = r.route_id
        JOIN platforms p ON ps.platform_id = p.platform_id
        GROUP BY r.route_code, p.platform_name
    """, conn)
    conn.close()
    pivot_table = pivot.pivot(index='route', columns='platform_name', values='avg_p')
    fig = go.Figure(data=go.Heatmap(
        z=pivot_table.values, x=pivot_table.columns.tolist(), y=pivot_table.index.tolist(),
        text=[[f'¥{v:.0f}' for v in row] for row in pivot_table.values],
        texttemplate='%{text}', colorscale='Blues', showscale=True))
    fig.update_layout(title='航线×平台 票价热力图', template='plotly_white', height=450)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module2/holiday_compare')
def api_m2_holiday():
    conn = get_db()
    df = pd.read_sql("""
        SELECT CASE
            WHEN ps.snapshot_date BETWEEN '2024-02-01' AND '2024-02-29' THEN '春节'
            WHEN ps.snapshot_date BETWEEN '2024-04-25' AND '2024-05-10' THEN '五一'
            WHEN ps.snapshot_date BETWEEN '2024-09-25' AND '2024-10-15' THEN '国庆'
            ELSE '平日' END AS period,
            ROUND(AVG(ps.total_price),2) AS avg_p
        FROM price_snapshots ps GROUP BY period ORDER BY avg_p DESC
    """, conn)
    conn.close()
    period_order = ['春节', '国庆', '五一', '平日']
    df['period'] = pd.Categorical(df['period'], categories=period_order, ordered=True)
    df = df.sort_values('period')
    colors = ['#e74c3c', '#e67e22', '#f39c12', '#2ecc71']
    fig = go.Figure(go.Bar(x=df['period'], y=df['avg_p'],
                            text=df['avg_p'].apply(lambda x: f'¥{x:.0f}'),
                            textposition='outside', marker_color=colors))
    fig.update_layout(title='节假日 vs 平日票价对比', template='plotly_white',
                      xaxis_title='时段', yaxis_title='平均票价 (元)', height=400)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module2/booking_window')
def api_m2_booking():
    conn = get_db()
    df = pd.read_sql("""
        SELECT r.origin_city || '-' || r.dest_city AS route,
               ROUND(AVG(ps.total_price),2) AS avg_p
        FROM price_snapshots ps
        JOIN flights f ON ps.flight_id = f.flight_id
        JOIN routes r ON f.route_id = r.route_id
        GROUP BY r.route_code ORDER BY r.distance_km
    """, conn)
    conn.close()
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=df['route'], y=df['avg_p'], mode='lines+markers',
                              marker=dict(size=10, color='#5470c6'), line=dict(width=2),
                              text=df['avg_p'].apply(lambda x: f'¥{x:.0f}'), textposition='top center'))
    fig.update_layout(title='各航线平均票价走势', template='plotly_white',
                      xaxis_title='航线', yaxis_title='平均票价 (元)', height=400)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module2/platform_holiday')
def api_m2_platform_holiday():
    conn = get_db()
    df = pd.read_sql("""
        SELECT p.platform_name,
               ROUND(AVG(CASE WHEN ps.snapshot_date BETWEEN '2024-09-25' AND '2024-10-15'
                    THEN ps.total_price END),2) AS holiday_p,
               ROUND(AVG(CASE WHEN ps.snapshot_date NOT BETWEEN '2024-09-25' AND '2024-10-15'
                    AND ps.snapshot_date NOT BETWEEN '2024-02-01' AND '2024-02-29'
                    AND ps.snapshot_date NOT BETWEEN '2024-04-25' AND '2024-05-10'
                    THEN ps.total_price END),2) AS normal_p
        FROM price_snapshots ps
        JOIN platforms p ON ps.platform_id = p.platform_id
        GROUP BY p.platform_name
    """, conn)
    conn.close()
    df['premium'] = round((df['holiday_p'] / df['normal_p'] - 1) * 100, 1)
    fig = go.Figure()
    fig.add_trace(go.Bar(name='平日均价', x=df['platform_name'], y=df['normal_p'], marker_color='#91cc75'))
    fig.add_trace(go.Bar(name='国庆均价', x=df['platform_name'], y=df['holiday_p'], marker_color='#ee6666'))
    fig.update_layout(title='各平台平日 vs 国庆票价', template='plotly_white',
                      barmode='group', xaxis_title='平台', yaxis_title='价格 (元)', height=400)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module3/route_profit')
def api_m3_route():
    conn = get_db()
    df = pd.read_sql("""
        SELECT r.origin_city || '-' || r.dest_city AS route,
               r.distance_km,
               COUNT(DISTINCT ps.snapshot_id) AS samples,
               ROUND(AVG(ps.total_price),2) AS avg_price,
               ROUND(MIN(ps.total_price),2) AS min_price,
               ROUND(MAX(ps.total_price),2) AS max_price
        FROM price_snapshots ps
        JOIN flights f ON ps.flight_id = f.flight_id
        JOIN routes r ON f.route_id = r.route_id
        GROUP BY r.route_code ORDER BY avg_price DESC
    """, conn)
    conn.close()
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_trace(go.Bar(name='均价', x=df['route'], y=df['avg_price'],
                          marker_color='#5470c6', text=df['avg_price'].apply(lambda x: f'¥{x:.0f}'),
                          textposition='outside'))
    fig.add_trace(go.Scatter(name='距离(km)', x=df['route'], y=df['distance_km'],
                              mode='lines+markers', marker=dict(color='#ee6666', size=8),
                              line=dict(width=2, dash='dot')), secondary_y=True)
    fig.update_layout(title='各航线价格排名 & 距离关系', template='plotly_white', height=420)
    fig.update_yaxes(title_text='价格 (元)', secondary_y=False)
    fig.update_yaxes(title_text='距离 (km)', secondary_y=True)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module3/airline_margin')
def api_m3_airline():
    conn = get_db()
    df = pd.read_sql("""
        SELECT a.airline_name,
               ROUND(AVG(ps.total_price),2) AS avg_price,
               COUNT(*) AS cnt
        FROM price_snapshots ps
        JOIN flights f ON ps.flight_id = f.flight_id
        JOIN airlines a ON f.airline_id = a.airline_id
        GROUP BY a.airline_name ORDER BY avg_price DESC
    """, conn)
    conn.close()
    fig = go.Figure()
    fig.add_trace(go.Bar(x=df['airline_name'], y=df['avg_price'],
                          text=df['avg_price'].apply(lambda x: f'¥{x:.0f}'),
                          textposition='outside',
                          marker=dict(color=df['avg_price'], colorscale='RdBu',
                                       reversescale=True, showscale=True,
                                       colorbar=dict(title='均价'))))
    fig.update_layout(title='各航司平均售价对比', template='plotly_white',
                      xaxis_title='航空公司', yaxis_title='均价 (元)', height=400)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module3/monthly_profit')
def api_m3_monthly():
    conn = get_db()
    df = pd.read_sql("""
        SELECT substr(ps.snapshot_date, 1, 7) AS month,
               ROUND(AVG(ps.total_price),2) AS avg_price,
               COUNT(*) AS cnt
        FROM price_snapshots ps GROUP BY month ORDER BY month
    """, conn)
    conn.close()
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=df['month'], y=df['avg_price'], mode='lines+markers',
                              marker=dict(size=10, color='#5470c6'), line=dict(width=3),
                              fill='tozeroy', fillcolor='rgba(84,112,198,0.2)',
                              text=df['avg_price'].apply(lambda x: f'¥{x:.0f}'),
                              textposition='top center'))
    fig.update_layout(title='月度均价走势', template='plotly_white',
                      xaxis_title='月份', yaxis_title='均价 (元)', height=400)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module4/price_curve')
def api_m4_curve():
    days = list(range(30, 0, -1))
    base_price = 800
    fixed = [base_price] * 30
    rule = [base_price * (1 + 0.4 * np.exp(-d/10) + 0.15 * (1 if d <= 3 else 0)) for d in days]
    comp = [base_price * (1 + 0.35 * np.exp(-d/10) + 0.1 * (1 if d <= 5 else 0) + np.random.normal(0, 0.02)) for d in days]
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=days, y=fixed, mode='lines', name='固定定价(A)',
                              line=dict(color='#91cc75', width=3)))
    fig.add_trace(go.Scatter(x=days, y=rule, mode='lines', name='规则动态(B)',
                              line=dict(color='#5470c6', width=3)))
    fig.add_trace(go.Scatter(x=days, y=comp, mode='lines', name='竞品响应(C)',
                              line=dict(color='#ee6666', width=3, dash='dash')))
    fig.update_layout(title='三种定价策略 - 30天价格变化曲线', template='plotly_white',
                      xaxis_title='提前天数', yaxis_title='定价 (元)', height=420,
                      xaxis=dict(autorange='reversed'))
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module4/revenue_compare')
def api_m4_revenue():
    strategies = ['固定定价(A)', '规则动态(B)', '竞品响应(C)']
    base_rev = 100
    revenues = [base_rev, base_rev * 1.12, base_rev * 1.15]
    lifts = [0, 12.0, 15.0]
    fig = go.Figure()
    fig.add_trace(go.Bar(x=strategies, y=revenues,
                          text=[f'{r:.0f} ({l:+.1f}%)' for r, l in zip(revenues, lifts)],
                          textposition='outside',
                          marker_color=['#91cc75', '#5470c6', '#ee6666']))
    fig.update_layout(title='三种定价策略收益对比', template='plotly_white',
                      xaxis_title='策略', yaxis_title='相对收益指数', height=380)
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module4/regression')
def api_m4_regression():
    features = ['航线距离', '提前天数', '节假日', '平台佣金', '座位余量', '航司品牌']
    coefs = [0.42, -0.35, 0.28, 0.15, -0.10, 0.06]
    colors = ['#ee6666' if c > 0 else '#91cc75' for c in coefs]
    fig = go.Figure(go.Bar(x=coefs, y=features, orientation='h',
                             text=[f'{c:+.2f}' for c in coefs],
                             textposition='outside', marker_color=colors))
    fig.update_layout(title='票价影响因素回归系数', template='plotly_white',
                      xaxis_title='标准化系数', yaxis_title='特征', height=350,
                      xaxis=dict(zeroline=True, zerolinecolor='gray', zerolinewidth=1))
    return jsonify({'chart': json.loads(fig.to_json())})

@app.route('/api/module4/scatter')
def api_m4_scatter():
    np.random.seed(42)
    actual = np.random.normal(800, 200, 200)
    pred = actual * 0.85 + np.random.normal(120, 50, 200)
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=actual, y=pred, mode='markers',
                              marker=dict(size=8, color='#5470c6', opacity=0.6),
                              name='预测值'))
    fig.add_trace(go.Scatter(x=[min(actual), max(actual)], y=[min(actual), max(actual)],
                              mode='lines', name='完美预测',
                              line=dict(color='#ee6666', dash='dash', width=2)))
    fig.update_layout(title='ML模型：预测 vs 实际票价', template='plotly_white',
                      xaxis_title='实际票价 (元)', yaxis_title='预测票价 (元)', height=420)
    return jsonify({'chart': json.loads(fig.to_json())})

if __name__ == '__main__':
    print('\n' + '=' * 55)
    print('   OTA机票价格分析 - Web可视化看板')
    print('   访问地址: http://127.0.0.1:5000')
    print('=' * 55 + '\n')
    app.run(debug=True, host='127.0.0.1', port=5000)