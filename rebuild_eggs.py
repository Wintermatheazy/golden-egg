#!/usr/bin/env python3
"""Clear old eggs/players and rebuild 63 eggs from 2026-12-21 record.
Keeps whitelist and settings untouched."""
import sqlite3
from datetime import datetime

DB = "/opt/golden-egg/golden_egg.db"
POINTS = {"normal": 1, "silver": 3, "gold": 5}

# (count, tier, zone_key, x, y, clue, quota)
GROUPS = [
    (3, "normal", "north_gate", 67, 8, "", 20),
    (3, "normal", "admin_bldg", 51, 16, "", 20),
    (3, "normal", "jingwei", 77, 16, "", 20),
    (1, "silver", "", 39, 21, "商业街", 20),
    (5, "normal", "", 30, 21, "商业街", 20),
    (1, "gold", "library", 60, 62, "", 10),
    (3, "normal", "library", 61, 64, "", 20),
    (8, "normal", "minxue", 48, 44, "", 20),
    (1, "silver", "minxue", 47, 47, "", 15),
    (1, "gold", "minxue", 50, 44, "", 10),
    (3, "normal", "", 36, 29, "风雨篮球场", 20),
    (3, "normal", "basketball", 79, 78, "", 20),
    (10, "silver", "field", 93, 90, "", 10),
    (8, "normal", "", 23, 87, "火车附近广场", 20),
    (10, "normal", "", 46, 87, "沿湖", 20),
]

conn = sqlite3.connect(DB)
cur = conn.cursor()
before_eggs = cur.execute("SELECT COUNT(*) FROM eggs").fetchone()[0]
before_players = cur.execute("SELECT COUNT(*) FROM players").fetchone()[0]
whitelist = cur.execute("SELECT COUNT(*) FROM whitelist").fetchone()[0]
print(f"before: eggs={before_eggs} players={before_players} whitelist={whitelist}")

cur.execute("DELETE FROM claims")
cur.execute("DELETE FROM eggs")
cur.execute("DELETE FROM players")
cur.execute("DELETE FROM sqlite_sequence WHERE name IN ('eggs','players','claims')")

now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
n = 0
for count, tier, zone, x, y, clue, quota in GROUPS:
    for _ in range(count):
        n += 1
        cur.execute(
            "INSERT INTO eggs(code_no,tier,points,quota,claimed,note,zone,clue,x,y,created_at)"
            " VALUES(?,?,?,?,0,'',?,?,?,?,?)",
            (f"EGG-{n:03d}", tier, POINTS[tier], quota, zone, clue, x, y, now),
        )
conn.commit()

after_eggs = cur.execute("SELECT COUNT(*) FROM eggs").fetchone()[0]
total_quota = cur.execute("SELECT SUM(quota) FROM eggs").fetchone()[0]
after_players = cur.execute("SELECT COUNT(*) FROM players").fetchone()[0]
whitelist2 = cur.execute("SELECT COUNT(*) FROM whitelist").fetchone()[0]
print(f"after: eggs={after_eggs} quota={total_quota} players={after_players} whitelist={whitelist2}")
conn.close()
print("REBUILD DONE")
