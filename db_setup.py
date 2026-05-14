"""
OTA机票价格分析 - 数据库初始化模块
创建SQLite数据库及所有表结构
"""
import sqlite3
import os

DB_PATH = os.path.join(os.path.dirname(__file__), 'data', 'ota_prices.db')

def create_database():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    # 航线表
    cur.execute('''
        CREATE TABLE IF NOT EXISTS routes (
            route_id INTEGER PRIMARY KEY AUTOINCREMENT,
            origin_city TEXT NOT NULL,
            origin_airport TEXT NOT NULL,
            dest_city TEXT NOT NULL,
            dest_airport TEXT NOT NULL,
            distance_km INTEGER,
            route_code TEXT UNIQUE NOT NULL
        )
    ''')

    # 航空公司表
    cur.execute('''
        CREATE TABLE IF NOT EXISTS airlines (
            airline_id INTEGER PRIMARY KEY AUTOINCREMENT,
            airline_code TEXT UNIQUE NOT NULL,
            airline_name TEXT NOT NULL
        )
    ''')

    # 航班表
    cur.execute('''
        CREATE TABLE IF NOT EXISTS flights (
            flight_id INTEGER PRIMARY KEY AUTOINCREMENT,
            route_id INTEGER NOT NULL,
            airline_id INTEGER NOT NULL,
            flight_no TEXT NOT NULL,
            departure_time TEXT NOT NULL,
            arrival_time TEXT NOT NULL,
            aircraft_type TEXT,
            FOREIGN KEY (route_id) REFERENCES routes(route_id),
            FOREIGN KEY (airline_id) REFERENCES airlines(airline_id)
        )
    ''')

    # OTA平台表
    cur.execute('''
        CREATE TABLE IF NOT EXISTS platforms (
            platform_id INTEGER PRIMARY KEY AUTOINCREMENT,
            platform_name TEXT UNIQUE NOT NULL,
            commission_rate REAL NOT NULL,
            description TEXT
        )
    ''')

    # 价格快照表（核心）
    cur.execute('''
        CREATE TABLE IF NOT EXISTS price_snapshots (
            snapshot_id INTEGER PRIMARY KEY AUTOINCREMENT,
            flight_id INTEGER NOT NULL,
            platform_id INTEGER NOT NULL,
            snapshot_date TEXT NOT NULL,
            ticket_price REAL NOT NULL,
            tax REAL DEFAULT 170.0,
            total_price REAL NOT NULL,
            cabin_class TEXT DEFAULT 'Y',
            seats_available INTEGER,
            policy_markup REAL DEFAULT 0,
            FOREIGN KEY (flight_id) REFERENCES flights(flight_id),
            FOREIGN KEY (platform_id) REFERENCES platforms(platform_id)
        )
    ''')

    # 索引
    cur.execute('CREATE INDEX IF NOT EXISTS idx_snapshot_date ON price_snapshots(snapshot_date)')
    cur.execute('CREATE INDEX IF NOT EXISTS idx_snapshot_flight ON price_snapshots(flight_id)')
    cur.execute('CREATE INDEX IF NOT EXISTS idx_snapshot_platform ON price_snapshots(platform_id)')
    cur.execute('CREATE INDEX IF NOT EXISTS idx_snapshot_composite ON price_snapshots(flight_id, platform_id, snapshot_date)')

    conn.commit()
    conn.close()
    print(f'[OK] 数据库创建完成: {DB_PATH}')

if __name__ == '__main__':
    create_database()
