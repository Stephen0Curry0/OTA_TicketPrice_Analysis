"""
OTA机票价格分析 - 数据生成器
模拟多平台（去哪儿/携程/飞猪/美团）机票价格数据
考虑因素：航线距离、平台佣金差异、节假日波动、临近效应、座位余量
"""
import sqlite3
import os
import random
from datetime import date, timedelta

random.seed(42)

DB_PATH = os.path.join(os.path.dirname(__file__), 'data', 'ota_prices.db')

# ========== 基础数据定义 ==========

ROUTES = [
    ('北京', 'PEK', '上海', 'SHA', 1178, 'PEK-SHA'),
    ('北京', 'PEK', '广州', 'CAN', 1967, 'PEK-CAN'),
    ('北京', 'PEK', '成都', 'CTU', 1697, 'PEK-CTU'),
    ('北京', 'PEK', '三亚', 'SYX', 2710, 'PEK-SYX'),
    ('北京', 'PEK', '昆明', 'KMG', 2266, 'PEK-KMG'),
    ('上海', 'SHA', '广州', 'CAN', 1308, 'SHA-CAN'),
    ('上海', 'SHA', '成都', 'CTU', 1782, 'SHA-CTU'),
    ('上海', 'SHA', '三亚', 'SYX', 2050, 'SHA-SYX'),
    ('广州', 'CAN', '成都', 'CTU', 1390, 'CAN-CTU'),
    ('广州', 'CAN', '昆明', 'KMG', 1357, 'CAN-KMG'),
]

AIRLINES = [
    ('CA', '中国国航'),
    ('MU', '东方航空'),
    ('CZ', '南方航空'),
    ('HU', '海南航空'),
    ('3U', '四川航空'),
    ('ZH', '深圳航空'),
]

PLATFORMS = [
    ('去哪儿', 2.5, '价格敏感型用户多，平台佣金较低'),
    ('携程', 3.0, '商务用户为主，品牌溢价明显'),
    ('飞猪', 2.0, '阿里生态，佣金最低'),
    ('美团', 2.8, '本地生活导流，偶尔补贴冲量'),
]

# 节假日定义（2024年）
HOLIDAYS = {
    '春节': (date(2024, 2, 10), date(2024, 2, 17), 1.8),
    '清明': (date(2024, 4, 4), date(2024, 4, 6), 1.3),
    '五一': (date(2024, 5, 1), date(2024, 5, 5), 1.6),
    '端午': (date(2024, 6, 8), date(2024, 6, 10), 1.25),
    '中秋': (date(2024, 9, 15), date(2024, 9, 17), 1.3),
    '国庆': (date(2024, 10, 1), date(2024, 10, 7), 1.7),
}

# ========== 价格生成逻辑 ==========

def base_price(distance_km):
    """根据航线距离生成基准票价"""
    if distance_km < 1000:
        return random.uniform(400, 900)
    elif distance_km < 1500:
        return random.uniform(600, 1500)
    elif distance_km < 2000:
        return random.uniform(900, 2200)
    else:
        return random.uniform(1200, 3500)

def platform_price_adj(platform_name):
    """平台定价调整系数"""
    adj = {
        '去哪儿': random.uniform(0.95, 1.02),
        '携程': random.uniform(0.98, 1.06),
        '飞猪': random.uniform(0.94, 1.01),
        '美团': random.uniform(0.93, 1.03),
    }
    return adj.get(platform_name, 1.0)

def holiday_multiplier(snapshot_date, departure_date):
    """节假日价格乘数"""
    for name, (start, end, peak_mult) in HOLIDAYS.items():
        # 节日期间
        if start <= departure_date <= end:
            return peak_mult * random.uniform(0.95, 1.05)
        # 节前3天
        if start - timedelta(days=3) <= departure_date < start:
            return peak_mult * random.uniform(0.85, 1.0)
    return 1.0

def proximity_multiplier(days_to_departure):
    """临近出发日期效应：越近越贵"""
    if days_to_departure <= 1:
        return random.uniform(1.3, 1.6)
    elif days_to_departure <= 3:
        return random.uniform(1.15, 1.35)
    elif days_to_departure <= 7:
        return random.uniform(1.05, 1.2)
    elif days_to_departure <= 14:
        return random.uniform(0.98, 1.08)
    elif days_to_departure <= 30:
        return random.uniform(0.92, 1.02)
    else:
        return random.uniform(0.85, 0.98)

def weekday_multiplier(d):
    """周末效应"""
    return 1.08 if d.weekday() >= 5 else 1.0

# ========== 主流程 ==========

def generate_data():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    # 清空旧数据
    for t in ['price_snapshots', 'flights', 'airlines', 'routes', 'platforms']:
        cur.execute(f'DELETE FROM {t}')

    # 插入航线
    cur.executemany(
        'INSERT INTO routes (origin_city, origin_airport, dest_city, dest_airport, distance_km, route_code) VALUES (?,?,?,?,?,?)',
        ROUTES
    )

    # 插入航空公司
    cur.executemany(
        'INSERT INTO airlines (airline_code, airline_name) VALUES (?,?)',
        AIRLINES
    )

    # 插入平台
    cur.executemany(
        'INSERT INTO platforms (platform_name, commission_rate, description) VALUES (?,?,?)',
        PLATFORMS
    )

    # 生成航班：每条航线2-3个航班
    cur.execute('SELECT route_id, distance_km, origin_city, dest_city FROM routes')
    routes_data = cur.fetchall()
    cur.execute('SELECT airline_id, airline_code FROM airlines')
    airlines_data = cur.fetchall()
    cur.execute('SELECT platform_id, platform_name FROM platforms')
    platforms_data = cur.fetchall()

    flights = []
    flight_id = 0
    for route_id, distance, orig, dest in routes_data:
        num_flights = random.randint(2, 3)
        assigned_airlines = random.sample(airlines_data, num_flights)
        for airline_id, code in assigned_airlines:
            flight_id += 1
            fn = f"{code}{random.randint(1000, 9999)}"
            hour = random.randint(6, 21)
            minute = random.choice([0, 15, 30, 45])
            dep = f"{hour:02d}:{minute:02d}"
            dur_h = max(1, distance // 800 + random.randint(-1, 1))
            dur_m = random.choice([0, 15, 30, 45])
            arr_hour = (hour + dur_h + (1 if minute + dur_m >= 60 else 0)) % 24
            arr_min = (minute + dur_m) % 60
            arr = f"{arr_hour:02d}:{arr_min:02d}"
            flights.append((flight_id, route_id, airline_id, fn, dep, arr, random.choice(['B737','A320','A330','B787'])))

    cur.executemany(
        'INSERT INTO flights (flight_id, route_id, airline_id, flight_no, departure_time, arrival_time, aircraft_type) VALUES (?,?,?,?,?,?,?)',
        flights
    )

    # 生成价格快照
    start_date = date(2024, 1, 1)
    end_date = date(2024, 12, 31)
    all_dates = []
    d = start_date
    while d <= end_date:
        all_dates.append(d)
        d += timedelta(days=1)

    snapshots = []
    total = len(all_dates) * len(flights) * len(platforms_data)
    count = 0

    for snapshot_date in all_dates:
        for flight in flights:
            fid, route_id, airline_id, fn, dep, arr, ac = flight
            cur.execute('SELECT distance_km FROM routes WHERE route_id=?', (route_id,))
            dist = cur.fetchone()[0]

            # 解析出发时间作为虚拟出发日（用快照日期+1-30天的随机偏移）
            departure_date = snapshot_date + timedelta(days=random.randint(1, 30))
            days_to_dep = (departure_date - snapshot_date).days

            base = base_price(dist)
            holiday_m = holiday_multiplier(snapshot_date, departure_date)
            prox_m = proximity_multiplier(days_to_dep)
            wday_m = weekday_multiplier(departure_date)

            for pid, pname in platforms_data:
                plat_m = platform_price_adj(pname)
                ticket_price = round(base * holiday_m * prox_m * wday_m * plat_m, 2)
                ticket_price = max(200, min(ticket_price, 8000))
                tax = 170.0
                total_price = round(ticket_price + tax, 2)
                seats = max(0, min(300, int(random.gauss(80, 40))))
                markup = round(random.uniform(0, ticket_price * 0.08), 2)

                snapshots.append((fid, pid, str(snapshot_date), ticket_price, tax, total_price, 'Y', seats, markup))
                count += 1

            if count % 20000 == 0:
                print(f'  生成进度: {count}/{total} ({count*100//total}%)')
                cur.executemany(
                    'INSERT INTO price_snapshots (flight_id, platform_id, snapshot_date, ticket_price, tax, total_price, cabin_class, seats_available, policy_markup) VALUES (?,?,?,?,?,?,?,?,?)',
                    snapshots
                )
                conn.commit()
                snapshots = []

    # 插入剩余
    if snapshots:
        cur.executemany(
            'INSERT INTO price_snapshots (flight_id, platform_id, snapshot_date, ticket_price, tax, total_price, cabin_class, seats_available, policy_markup) VALUES (?,?,?,?,?,?,?,?,?)',
            snapshots
        )
        conn.commit()

    # 统计
    cur.execute('SELECT COUNT(*) FROM price_snapshots')
    total_rows = cur.fetchone()[0]
    cur.execute('SELECT COUNT(DISTINCT flight_id) FROM price_snapshots')
    total_flights = cur.fetchone()[0]
    print(f'\n[OK] 数据生成完成！')
    print(f'  航班数: {total_flights}')
    print(f'  价格快照: {total_rows:,} 条')
    print(f'  覆盖日期: {start_date} ~ {end_date}')

    conn.close()

if __name__ == '__main__':
    generate_data()
